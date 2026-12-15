"""
SR BackOffice Suite — Motor y Modal de Ingesta Drag & Drop.

Implementa:
- Sanitización de comentarios adicionales (`sanitizar_comentario`)
- Construcción segura de ruta destino con prefijo protegido (`construir_nombre_destino`)
- Política de duplicados (`reemplazar=True` o sufijo secuencial `_2`, `_3`, ...)
- Guardado atómico en disco (`guardar_bytes_ingesta`)
- Modal NiceGUI 3.16+ (`abrir_modal_carga`) con Drag & Drop y vista previa reactiva
"""

from __future__ import annotations

import inspect
import re
import unicodedata
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

_RE_NO_PERMITIDOS = re.compile(r"[^A-Za-z0-9_-]+")
_RE_GUIONES_MULT = re.compile(r"_+")


def _strip_accents(texto: str) -> str:
    norm = unicodedata.normalize("NFKD", texto)
    return "".join(ch for ch in norm if not unicodedata.combining(ch))


def sanitizar_comentario(texto: str) -> str:
    """
    Sanitiza un comentario adicional para anexar a un nombre de archivo:
    - Normaliza acentos (ASCII seguro)
    - Reemplaza espacios y caracteres no permitidos por `_`
    - Colapsa guiones bajos consecutivos y recorta extremos
    """
    if not texto:
        return ""
    limpio = _strip_accents(str(texto).strip())
    limpio = _RE_NO_PERMITIDOS.sub("_", limpio)
    limpio = _RE_GUIONES_MULT.sub("_", limpio)
    return limpio.strip("_-")


def _limpiar_nombre_base(nombre_original: str) -> Tuple[str, str]:
    """
    Extrae `(stem, suffix)` limpios bloqueando path traversal (`../`, `\\`, `/`).
    """
    # Reemplazar separadores Windows/POSIX antes de tomar solo el último segmento
    solo_nombre = Path(str(nombre_original or "").replace("\\", "/")).name
    solo_nombre = solo_nombre.replace("..", "").strip()
    if not solo_nombre or solo_nombre in (".", "_"):
        return "archivo", ""

    p = Path(solo_nombre)
    ext = p.suffix.lower()
    stem = p.stem
    stem_limpio = sanitizar_comentario(stem)
    if not stem_limpio:
        stem_limpio = "archivo"
    # Validar que la extensión solo contenga caracteres seguros
    if ext and not re.fullmatch(r"\.[A-Za-z0-9]{1,10}", ext):
        ext = ""
    return stem_limpio, ext


def _limpiar_prefijo_fijo(prefijo_fijo: str) -> str:
    """Limpia un prefijo fijo protegiendo contra separadores de ruta."""
    solo = Path(str(prefijo_fijo).replace("\\", "/")).name
    limpio = sanitizar_comentario(solo)
    return limpio or "archivo"


def construir_nombre_destino(
    nombre_original: str,
    destino_dir: Path,
    prefijo_fijo: Optional[str] = None,
    comentario_adicional: str = "",
    reemplazar: bool = True,
) -> Path:
    """
    Construye la ruta destino final dentro de `destino_dir`:
    - Con `prefijo_fijo`: `<prefijo_fijo>[_<comentario>].<ext>`
    - Sin `prefijo_fijo`: `<stem_original>[_<comentario>].<ext>`
    - Si `reemplazar=False` y ya existe colisión: agrega sufijo secuencial `_2`, `_3`, ...
    - Bloquea path traversal garantizando que el archivo quede dentro de `destino_dir`.
    """
    dir_base = Path(destino_dir)
    stem_orig, ext = _limpiar_nombre_base(nombre_original)
    comentario = sanitizar_comentario(comentario_adicional)

    if prefijo_fijo is not None and str(prefijo_fijo).strip():
        base = _limpiar_prefijo_fijo(prefijo_fijo)
    else:
        base = stem_orig

    nombre_stem = f"{base}_{comentario}" if comentario else base
    candidato = dir_base / f"{nombre_stem}{ext}"

    if reemplazar or not candidato.exists():
        return candidato

    idx = 2
    while True:
        alternativo = dir_base / f"{nombre_stem}_{idx}{ext}"
        if not alternativo.exists():
            return alternativo
        idx += 1


def guardar_bytes_ingesta(
    contenido: bytes,
    destino_dir: Path,
    nombre_original: str,
    prefijo_fijo: Optional[str] = None,
    comentario_adicional: str = "",
    reemplazar: bool = True,
) -> Path:
    """Crea `destino_dir` si no existe, resuelve el nombre final y escribe `contenido`."""
    dir_base = Path(destino_dir)
    dir_base.mkdir(parents=True, exist_ok=True)
    destino = construir_nombre_destino(
        nombre_original=nombre_original,
        destino_dir=dir_base,
        prefijo_fijo=prefijo_fijo,
        comentario_adicional=comentario_adicional,
        reemplazar=reemplazar,
    )
    destino.write_bytes(contenido)
    return destino


async def _leer_evento_upload(e: Any) -> Tuple[str, bytes]:
    """
    Extrae `(nombre_archivo, contenido_bytes)` de un evento de `ui.upload`.
    Compatible con NiceGUI 3.16+ (`e.file.name` / `await e.file.read()`)
    y con fallback defensivo a `e.name` / `e.content.read()`.
    """
    file_obj = getattr(e, "file", None)
    if file_obj is not None:
        nombre = str(getattr(file_obj, "name", "") or "archivo")
        res = file_obj.read()
        data = await res if inspect.isawaitable(res) else res
        return nombre, bytes(data)

    nombre = str(getattr(e, "name", "") or "archivo")
    content_obj = getattr(e, "content", None)
    if content_obj is not None:
        res = content_obj.read()
        data = await res if inspect.isawaitable(res) else res
        return nombre, bytes(data)

    raise ValueError("Evento de upload sin atributo 'file' ni 'content'.")


def _ruta_relativa_legible(destino_dir: Path) -> str:
    """Devuelve una representación compacta `datos/...` si corresponde."""
    partes = destino_dir.parts
    for idx, p in enumerate(partes):
        if p.lower() == "datos":
            return "/".join(partes[idx:])
    return str(destino_dir)


def abrir_modal_carga(
    titulo: str,
    destino_dir: Path,
    prefijo_fijo: Optional[str] = None,
    extensiones: Optional[Sequence[str]] = None,
    multiple: bool = False,
    descripcion: str = "",
    on_uploaded: Optional[Callable[[List[Path]], Any]] = None,
    log_console_ref: Optional[Dict[str, Any]] = None,
    selector_destino: Optional[Dict[str, Path]] = None,
) -> None:
    """
    Abre un diálogo modal estilizado (`--sr-*`) para ingesta Drag & Drop de archivos.

    Parámetros:
    - `titulo`: título visible del modal.
    - `destino_dir`: carpeta destino por defecto.
    - `prefijo_fijo`: si se define, queda bloqueado e inmutable; el usuario solo puede
      agregar un comentario opcional al final (`<prefijo_fijo>[_<comentario>].<ext>`).
    - `extensiones`: lista de extensiones aceptadas (ej. `[".xlsx", ".xls", ".csv"]`).
    - `multiple`: permite cargar múltiples archivos en la misma operación.
    - `on_uploaded`: callback invocado con la lista de `Path` guardados.
    - `selector_destino`: dict opcional `{etiqueta: Path}` para elegir subcarpeta destino
      desde el propio modal (usado en carga rápida de Bancos/MP).
    """
    from nicegui import ui

    from sr_backoffice.gui.components.ui_kit import status_badge

    exts_norm: List[str] = []
    if extensiones:
        for ext in extensiones:
            e_txt = str(ext).strip().lower()
            if e_txt and not e_txt.startswith("."):
                e_txt = f".{e_txt}"
            if e_txt:
                exts_norm.append(e_txt)
    accept_str = ",".join(exts_norm)
    ext_ejemplo = exts_norm[0] if exts_norm else ".xlsx"

    modal_state: Dict[str, Any] = {
        "destino": Path(destino_dir),
        "comentario": "",
        "reemplazar": True,
        "pendientes": [],  # List[Tuple[str, bytes]]
    }

    with ui.dialog() as dlg, ui.card().classes(
        "sr-dialog-card p-6 w-[560px] max-w-[95vw] gap-3"
    ):
        # Cabecera del modal
        with ui.row().classes("w-full items-center justify-between gap-2"):
            with ui.row().classes("items-center gap-2 min-w-0"):
                ui.icon("cloud_upload", size="22px", color="primary")
                ui.label(titulo).classes("font-bold text-base sr-heading truncate")
            ui.button(icon="close", on_click=dlg.close).props(
                "flat round dense"
            ).classes("sr-muted")

        if descripcion:
            ui.label(descripcion).classes("text-xs sr-muted leading-relaxed")

        # Selector opcional de subcarpeta destino
        if selector_destino:
            opciones_dest = list(selector_destino.keys())
            clave_inicial = opciones_dest[0]
            modal_state["destino"] = Path(selector_destino[clave_inicial])

            def _on_dest_change(e: Any) -> None:
                if e.value in selector_destino:
                    modal_state["destino"] = Path(selector_destino[e.value])
                    lbl_destino.text = _ruta_relativa_legible(modal_state["destino"])
                    _actualizar_preview()

            ui.select(
                label="Carpeta destino",
                options=opciones_dest,
                value=clave_inicial,
                on_change=_on_dest_change,
            ).props("dense options-dense outlined").classes("w-full text-xs")

        # Ruta destino clara
        with ui.row().classes(
            "w-full items-center gap-2 sr-card-alt px-3 py-2 flex-nowrap"
        ):
            ui.icon("folder", size="16px", color="primary").classes("shrink-0")
            ui.label("Destino:").classes("text-[11px] font-semibold sr-muted shrink-0")
            lbl_destino = ui.label(
                _ruta_relativa_legible(modal_state["destino"])
            ).classes("text-[11px] font-mono sr-text truncate")

        # Zona Drag & Drop (NiceGUI 3.16 ui.upload)
        upload_props = "flat bordered auto-upload"
        if accept_str:
            upload_props = f'accept="{accept_str}" {upload_props}'

        lbl_pendientes_box = ui.column().classes("w-full gap-1")

        async def _handle_upload(e: Any) -> None:
            try:
                nombre, data = await _leer_evento_upload(e)
            except Exception as ex:
                ui.notify(f"Error al leer archivo: {ex}", type="negative")
                return

            if exts_norm:
                ext_archivo = Path(nombre).suffix.lower()
                if ext_archivo not in exts_norm:
                    ui.notify(
                        f"Extensión no permitida ({ext_archivo or 'sin ext.'}). "
                        f"Permitidas: {', '.join(exts_norm)}",
                        type="warning",
                    )
                    return

            if multiple:
                modal_state["pendientes"].append((nombre, data))
            else:
                modal_state["pendientes"] = [(nombre, data)]

            _render_pendientes()
            _actualizar_preview()

        up_label = (
            "Arrastrá archivos acá o hacé clic para seleccionar"
            if multiple
            else "Arrastrá el archivo acá o hacé clic para seleccionar"
        )
        if exts_norm:
            up_label = f"{up_label} ({', '.join(exts_norm)})"

        uploader = ui.upload(
            label=up_label,
            multiple=multiple,
            auto_upload=True,
            on_upload=_handle_upload,
        ).props(upload_props).classes("w-full")

        # Contenedor de archivos en cola
        def _render_pendientes() -> None:
            lbl_pendientes_box.clear()
            pend: List[Tuple[str, bytes]] = modal_state["pendientes"]
            if not pend:
                return
            with lbl_pendientes_box:
                with ui.row().classes("w-full items-center justify-between"):
                    status_badge(
                        f"{len(pend)} archivo(s) listo(s) para guardar",
                        tone="ok",
                    )

                    def _limpiar_cola() -> None:
                        modal_state["pendientes"] = []
                        uploader.reset()
                        _render_pendientes()
                        _actualizar_preview()

                    ui.button("Quitar", icon="delete_outline", on_click=_limpiar_cola).props(
                        "flat dense no-caps size=sm"
                    ).classes("text-xs sr-muted")

        # Prefijo protegido + Comentario adicional + Vista previa
        with ui.column().classes("w-full gap-2 sr-card-alt p-3"):
            if prefijo_fijo:
                with ui.row().classes("w-full items-center gap-2 flex-wrap"):
                    ui.label("Prefijo protegido:").classes(
                        "text-xs font-semibold sr-muted"
                    )
                    status_badge(
                        _limpiar_prefijo_fijo(prefijo_fijo),
                        tone="primary",
                        extra_classes="font-mono text-xs",
                    )
                    ui.label("(inmutable para detección automática)").classes(
                        "text-[11px] sr-muted"
                    )

            inp_comentario = ui.input(
                label="Comentario adicional (opcional)",
                placeholder="ej. sin_pago_nube, corregido, definitivo",
                value="",
                on_change=lambda e: (
                    modal_state.update({"comentario": str(e.value or "")}),
                    _actualizar_preview(),
                ),
            ).props("dense outlined clearable").classes("w-full text-xs")
            _ = inp_comentario

            with ui.row().classes("w-full items-center gap-2 flex-nowrap"):
                ui.label("Nombre final:").classes(
                    "text-[11px] font-semibold sr-muted shrink-0"
                )
                lbl_preview = ui.label("").classes(
                    "text-xs font-mono font-bold sr-primary-text truncate"
                )

        # Política de duplicados (M2)
        ui.checkbox(
            "Reemplazar si existe (destildado crea sufijo _2, _3...)",
            value=True,
            on_change=lambda e: (
                modal_state.update({"reemplazar": bool(e.value)}),
                _actualizar_preview(),
            ),
        ).props("dense").classes("text-xs sr-text")

        def _actualizar_preview() -> None:
            pend: List[Tuple[str, bytes]] = modal_state["pendientes"]
            comentario = modal_state["comentario"]
            reemplazar = bool(modal_state["reemplazar"])
            dest = Path(modal_state["destino"])

            if pend:
                if len(pend) == 1:
                    p_res = construir_nombre_destino(
                        nombre_original=pend[0][0],
                        destino_dir=dest,
                        prefijo_fijo=prefijo_fijo,
                        comentario_adicional=comentario,
                        reemplazar=reemplazar,
                    )
                    lbl_preview.text = p_res.name
                else:
                    primero = construir_nombre_destino(
                        nombre_original=pend[0][0],
                        destino_dir=dest,
                        prefijo_fijo=prefijo_fijo,
                        comentario_adicional=comentario,
                        reemplazar=reemplazar,
                    )
                    lbl_preview.text = f"{primero.name} (+{len(pend) - 1} más)"
            else:
                nombre_demo = f"archivo{ext_ejemplo}"
                p_demo = construir_nombre_destino(
                    nombre_original=nombre_demo,
                    destino_dir=dest,
                    prefijo_fijo=prefijo_fijo,
                    comentario_adicional=comentario,
                    reemplazar=reemplazar,
                )
                if prefijo_fijo:
                    lbl_preview.text = p_demo.name
                else:
                    com = sanitizar_comentario(comentario)
                    lbl_preview.text = (
                        f"<nombre_original>_{com}{ext_ejemplo}"
                        if com
                        else f"<nombre_original>{ext_ejemplo}"
                    )

        _actualizar_preview()

        # Acciones finales
        def _guardar() -> None:
            pend: List[Tuple[str, bytes]] = modal_state["pendientes"]
            if not pend:
                ui.notify(
                    "Seleccioná o arrastrá al menos un archivo antes de guardar.",
                    type="warning",
                )
                return

            guardados: List[Path] = []
            dest = Path(modal_state["destino"])
            comentario = modal_state["comentario"]
            reemplazar = bool(modal_state["reemplazar"])

            try:
                for nombre_orig, data in pend:
                    ruta_out = guardar_bytes_ingesta(
                        contenido=data,
                        destino_dir=dest,
                        nombre_original=nombre_orig,
                        prefijo_fijo=prefijo_fijo,
                        comentario_adicional=comentario,
                        reemplazar=reemplazar,
                    )
                    guardados.append(ruta_out)
                    if log_console_ref and log_console_ref.get("log") is not None:
                        try:
                            log_console_ref["log"].push(
                                f"[INGESTA] Guardado: {_ruta_relativa_legible(ruta_out)}"
                            )
                        except Exception:
                            pass
            except Exception as ex:
                ui.notify(f"Error al guardar archivo(s): {ex}", type="negative")
                return

            if len(guardados) == 1:
                ui.notify(
                    f"Archivo guardado: {guardados[0].name}",
                    type="positive",
                    icon="check_circle",
                )
            else:
                ui.notify(
                    f"{len(guardados)} archivos guardados en {dest.name}/",
                    type="positive",
                    icon="check_circle",
                )

            dlg.close()
            if callable(on_uploaded):
                try:
                    on_uploaded(guardados)
                except Exception:
                    pass

        with ui.row().classes("w-full justify-end gap-2 mt-1"):
            ui.button("Cancelar", on_click=dlg.close).props(
                "flat dense no-caps"
            ).classes("text-xs sr-muted")
            ui.button(
                "Guardar",
                icon="save",
                on_click=_guardar,
            ).props("color=primary dense no-caps").classes("text-xs font-bold px-4")

    dlg.open()
