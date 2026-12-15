"""
SR BackOffice Suite — Acciones sobre el Sistema de Archivos del SO.

Incluye fix Win32 en segundo plano para traer ventanas del Explorador de Windows
(`CabinetWClass`) siempre a primer plano sin parpadeo en la barra de tareas.
"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Any, Callable, Optional, Set

_SW_SHOW = 5
_SW_RESTORE = 9
_HWND_TOPMOST = -1
_HWND_NOTOPMOST = -2
_SWP_NOSIZE = 0x0001
_SWP_NOMOVE = 0x0002
_SWP_SHOWWINDOW = 0x0040


def _habilitar_foreground_windows() -> None:
    """Permite que el proceso hijo del Explorador pase a primer plano en Windows."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        # ASFW_ANY = -1 (permite a cualquier proceso subsecuente tomar foco)
        ctypes.windll.user32.AllowSetForegroundWindow(-1)
    except Exception:
        pass


def _listar_ventanas_explorer_win32() -> Set[int]:
    """Devuelve los HWNDs visibles de clase `CabinetWClass` (Explorador de Windows)."""
    if sys.platform != "win32":
        return set()
    hwnds: Set[int] = set()
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        buf = ctypes.create_unicode_buffer(128)

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def _enum_cb(hwnd: int, _lparam: int) -> bool:
            if user32.IsWindowVisible(hwnd):
                length = user32.GetClassNameW(hwnd, buf, len(buf))
                if length > 0 and buf.value == "CabinetWClass":
                    hwnds.add(int(hwnd))
            return True

        user32.EnumWindows(_enum_cb, 0)
    except Exception:
        return set()
    return hwnds


def _obtener_titulo_ventana_win32(hwnd: int) -> str:
    """Obtiene el título de una ventana Win32 de forma segura."""
    if sys.platform != "win32":
        return ""
    try:
        import ctypes

        user32 = ctypes.windll.user32
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return ""
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, len(buf))
        return buf.value or ""
    except Exception:
        return ""


def _forzar_foreground_hwnd_win32(hwnd: int) -> bool:
    """Trae un HWND específico al primer plano usando AttachThreadInput + pulso TOPMOST."""
    if sys.platform != "win32" or not hwnd:
        return False
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        user32.AllowSetForegroundWindow(-1)

        fg_hwnd = user32.GetForegroundWindow()
        cur_tid = kernel32.GetCurrentThreadId()
        fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None) if fg_hwnd else 0
        target_tid = user32.GetWindowThreadProcessId(hwnd, None)

        attached_fg = False
        attached_target = False
        try:
            if fg_tid and fg_tid != cur_tid:
                attached_fg = bool(user32.AttachThreadInput(cur_tid, fg_tid, True))
            if target_tid and target_tid != cur_tid and target_tid != fg_tid:
                attached_target = bool(user32.AttachThreadInput(cur_tid, target_tid, True))

            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, _SW_RESTORE)
            else:
                user32.ShowWindow(hwnd, _SW_SHOW)

            flags = _SWP_NOMOVE | _SWP_NOSIZE | _SWP_SHOWWINDOW
            user32.SetWindowPos(
                wintypes.HWND(hwnd),
                wintypes.HWND(_HWND_TOPMOST),
                0,
                0,
                0,
                0,
                flags,
            )
            user32.SetWindowPos(
                wintypes.HWND(hwnd),
                wintypes.HWND(_HWND_NOTOPMOST),
                0,
                0,
                0,
                0,
                flags,
            )
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            return True
        finally:
            if attached_target:
                user32.AttachThreadInput(cur_tid, target_tid, False)
            if attached_fg:
                user32.AttachThreadInput(cur_tid, fg_tid, False)
    except Exception:
        return False


def _traer_explorer_al_frente_win32(
    hwnds_previos: Set[int],
    nombre_carpeta: str,
    timeout: float = 1.6,
) -> None:
    """
    Espera en hilo daemon la aparición (o foco) de la ventana del Explorador
    y la fuerza a primer plano en Windows.
    """
    if sys.platform != "win32":
        return

    def _worker() -> None:
        try:
            inicio = time.monotonic()
            limite = inicio + max(0.2, float(timeout))
            carpeta_low = (nombre_carpeta or "").strip().lower()

            while time.monotonic() < limite:
                actuales = _listar_ventanas_explorer_win32()
                nuevas = actuales - hwnds_previos
                if nuevas:
                    objetivo = next(iter(nuevas))
                    if carpeta_low:
                        for h in nuevas:
                            tit = _obtener_titulo_ventana_win32(h).lower()
                            if carpeta_low in tit:
                                objetivo = h
                                break
                    _forzar_foreground_hwnd_win32(objetivo)
                    return

                # Si Explorer reutilizó una ventana ya abierta, matchear por título tras 0.35s
                if carpeta_low and (time.monotonic() - inicio) >= 0.35:
                    for h in actuales:
                        tit = _obtener_titulo_ventana_win32(h).lower()
                        if tit == carpeta_low or carpeta_low in tit:
                            _forzar_foreground_hwnd_win32(h)
                            return

                time.sleep(0.08)
        except Exception:
            return

    hilo = threading.Thread(
        target=_worker,
        name="sr-explorer-foreground",
        daemon=True,
    )
    hilo.start()


def abrir_path_so(
    ruta: Path,
    es_dir: bool = True,
    notify_fn: Optional[Callable[..., Any]] = None,
) -> None:
    """Abre un archivo o carpeta en el Explorador del SO (en primer plano en Windows)."""
    if es_dir:
        ruta.mkdir(parents=True, exist_ok=True)
    elif not ruta.exists():
        if notify_fn:
            notify_fn(f"Aún no existe el archivo: {ruta.name}", type="warning")
        return

    if sys.platform == "win32":
        _habilitar_foreground_windows()
        if es_dir:
            try:
                hwnds_previos = _listar_ventanas_explorer_win32()
                subprocess.Popen(["explorer", str(ruta)])
                _traer_explorer_al_frente_win32(
                    hwnds_previos,
                    ruta.name,
                    timeout=1.6,
                )
                return
            except Exception:
                pass

    if hasattr(os, "startfile"):
        os.startfile(str(ruta))
    elif notify_fn:
        notify_fn(f"Ruta: {ruta}", type="info")
