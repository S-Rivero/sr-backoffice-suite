"""
SR BackOffice Suite — Utilidades Nativas de Ventana Win32 (puro `ctypes`).

Provee:
- Detección de resolución de pantalla primaria (`GetSystemMetrics`) con fallback `(1920, 1080)`.
- Cálculo de geometría inicial adaptativa (`calcular_geometria_inicial`) para notebooks
  `1366x768` / `<= 1440x900` (arranque maximizado) vs monitores grandes (`1440x900`).
- Conversión `#RRGGBB` -> `COLORREF` (`0x00BBGGRR`) para `DWMWA_CAPTION_COLOR`.
- Estilizado no bloqueante de la barra de título nativa Windows (`DWMWA_USE_IMMERSIVE_DARK_MODE`,
  `DWMWA_CAPTION_COLOR`) e ícono de ventana (`WM_SETICON` con `sr_icon.ico`).

Fuera de Windows (`sys.platform != "win32"`), todas las operaciones Win32 actúan como no-op seguro.
"""

from __future__ import annotations

import ctypes
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

DEFAULT_SCREEN_SIZE: Tuple[int, int] = (1920, 1080)
DEFAULT_LARGE_WINDOW_SIZE: Tuple[int, int] = (1440, 900)

# Constantes Win32 DWM y WM_SETICON
DWMWA_USE_IMMERSIVE_DARK_MODE = 20
DWMWA_USE_IMMERSIVE_DARK_MODE_FALLBACK = 19
DWMWA_CAPTION_COLOR = 35

WM_SETICON = 0x0080
ICON_SMALL = 0
ICON_BIG = 1
IMAGE_ICON = 1
LR_LOADFROMFILE = 0x00000010


def obtener_ruta_icono_app() -> Path:
    """Devuelve la ruta al ícono oficial `sr_icon.ico` empaquetado en `gui/assets/`."""
    return Path(__file__).resolve().parents[1] / "assets" / "sr_icon.ico"


def hex_a_colorref(color_hex: str) -> Optional[int]:
    """
    Convierte un color hexadecimal `#RRGGBB` (o `#RGB`) a entero Win32 `COLORREF` (`0x00BBGGRR`).
    Ejemplo: `#0e1618` -> `0x0018160E`.
    Devuelve `None` si el formato es inválido.
    """
    if not isinstance(color_hex, str):
        return None
    limpio = color_hex.strip().lstrip("#")
    if len(limpio) == 3:
        limpio = "".join(ch * 2 for ch in limpio)
    if len(limpio) != 6:
        return None
    try:
        r = int(limpio[0:2], 16)
        g = int(limpio[2:4], 16)
        b = int(limpio[4:6], 16)
    except ValueError:
        return None
    return (b << 16) | (g << 8) | r


def obtener_resolucion_pantalla_win32() -> Tuple[int, int]:
    """
    Consulta la resolución del monitor primario mediante `GetSystemMetrics(0/1)`.
    Devuelve `(1920, 1080)` como fallback seguro fuera de Windows o ante cualquier error.
    """
    if sys.platform != "win32":
        return DEFAULT_SCREEN_SIZE
    try:
        user32 = ctypes.windll.user32
        ancho = int(user32.GetSystemMetrics(0))
        alto = int(user32.GetSystemMetrics(1))
        if ancho > 0 and alto > 0:
            return ancho, alto
    except Exception:
        pass
    return DEFAULT_SCREEN_SIZE


def calcular_geometria_inicial(ancho: int, alto: int) -> Dict[str, Any]:
    """
    Calcula la geometría inicial óptima de la ventana nativa según resolución de pantalla:
    - Si `ancho <= 1440` o `alto <= 900` (ej. `1366x768`): arranca maximizada con
      `window_size` de respaldo acotado dentro del viewport.
    - Si `ancho > 1440` y `alto > 900` (ej. `1920x1080`): arranca normal en `(1440, 900)`.
    """
    w = int(ancho)
    h = int(alto)
    if w <= 1440 or h <= 900:
        win_w = min(1280, max(960, w - 40))
        win_h = min(720, max(600, h - 60))
        return {
            "maximized": True,
            "window_size": (win_w, win_h),
        }
    return {
        "maximized": False,
        "window_size": DEFAULT_LARGE_WINDOW_SIZE,
    }


def _aplicar_atributos_hwnd(
    hwnd: int,
    es_dark: bool,
    caption_hex: str,
    icon_path: Optional[Path] = None,
) -> None:
    """Aplica atributos DWM Dark/Light, color de barra de título e ícono sobre un HWND válido."""
    dwmapi = ctypes.windll.dwmapi
    user32 = ctypes.windll.user32

    # 1. Modo oscuro/claro inmersivo en barra nativa (Win10 20H1+ / Win11)
    valor_dark = ctypes.c_int(1 if es_dark else 0)
    res = dwmapi.DwmSetWindowAttribute(
        ctypes.c_void_p(hwnd),
        ctypes.c_uint(DWMWA_USE_IMMERSIVE_DARK_MODE),
        ctypes.byref(valor_dark),
        ctypes.sizeof(valor_dark),
    )
    if res != 0:
        dwmapi.DwmSetWindowAttribute(
            ctypes.c_void_p(hwnd),
            ctypes.c_uint(DWMWA_USE_IMMERSIVE_DARK_MODE_FALLBACK),
            ctypes.byref(valor_dark),
            ctypes.sizeof(valor_dark),
        )

    # 2. Color de cabecera nativo en Windows 11 (DWMWA_CAPTION_COLOR = 35)
    colorref = hex_a_colorref(caption_hex)
    if colorref is not None:
        valor_color = ctypes.c_uint32(colorref)
        dwmapi.DwmSetWindowAttribute(
            ctypes.c_void_p(hwnd),
            ctypes.c_uint(DWMWA_CAPTION_COLOR),
            ctypes.byref(valor_color),
            ctypes.sizeof(valor_color),
        )

    # 3. Ícono nativo de barra de título y barra de tareas (WM_SETICON)
    if icon_path is not None and icon_path.exists():
        icon_str = str(icon_path)
        hicon_small = user32.LoadImageW(
            None, icon_str, IMAGE_ICON, 16, 16, LR_LOADFROMFILE
        )
        if hicon_small:
            user32.SendMessageW(
                ctypes.c_void_p(hwnd), WM_SETICON, ICON_SMALL, ctypes.c_void_p(hicon_small)
            )
        hicon_big = user32.LoadImageW(
            None, icon_str, IMAGE_ICON, 32, 32, LR_LOADFROMFILE
        )
        if hicon_big:
            user32.SendMessageW(
                ctypes.c_void_p(hwnd), WM_SETICON, ICON_BIG, ctypes.c_void_p(hicon_big)
            )


def aplicar_estilo_ventana_win32(
    titulo_ventana: str,
    es_dark: bool,
    caption_hex: str,
    icon_path: Optional[Path] = None,
    timeout_s: float = 6.0,
) -> None:
    """
    Aplica estilo nativo Win32 (barra Dark/Light + color de caption + ícono `.ico`)
    en un hilo daemon breve no bloqueante. Es no-op fuera de Windows.
    """
    if sys.platform != "win32" or not titulo_ventana:
        return

    ruta_icono = Path(icon_path) if icon_path is not None else None

    def _worker() -> None:
        try:
            user32 = ctypes.windll.user32
            deadline = time.monotonic() + max(0.1, float(timeout_s))
            hwnd = 0
            while time.monotonic() < deadline:
                hwnd = int(user32.FindWindowW(None, str(titulo_ventana)) or 0)
                if hwnd:
                    break
                time.sleep(0.1)
            if not hwnd:
                return
            _aplicar_atributos_hwnd(
                hwnd=hwnd,
                es_dark=bool(es_dark),
                caption_hex=str(caption_hex),
                icon_path=ruta_icono,
            )
        except Exception:
            pass

    threading.Thread(target=_worker, name="sr-win32-style", daemon=True).start()
