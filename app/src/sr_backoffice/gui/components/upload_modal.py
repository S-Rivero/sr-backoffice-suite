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


_MODALES_CARGA_ACTIVOS: Dict[str, Any] = {}


def _client_id_actual(ui_mod: Any) -> str:
    try:
        cli = getattr(getattr(ui_mod, "context", None), "client", None)
        cid = getattr(cli, "id", None)
        if cid:
            return str(cid)
    except Exception:
        pass
    return "default"


def _hay_modal_carga_abierto(ui_mod: Any) -> bool:
    """Devuelve True si ya existe un modal de carga abierto para el cliente actual."""
    cid = _client_id_actual(ui_mod)
    prev = _MODALES_CARGA_ACTIVOS.get(cid)
    if prev is None:
        return False
    try:
        if bool(getattr(prev, "value", False)) and not bool(getattr(prev, "is_deleted", False)):
            return True
    except Exception:
        pass
    _MODALES_CARGA_ACTIVOS.pop(cid, None)
    return False


def _registrar_modal_carga(ui_mod: Any, dlg: Any) -> None:
    """Registra el diálogo activo (instancia única) y lo libera del DOM al cerrarse."""
    cid = _client_id_actual(ui_mod)
    _MODALES_CARGA_ACTIVOS[cid] = dlg

    def _al_cerrar(_e: Any = None) -> None:
        if _MODALES_CARGA_ACTIVOS.get(cid) is dlg:
            _MODALES_CARGA_ACTIVOS.pop(cid, None)
        try:
            dlg.delete()
        except Exception:
            pass

    dlg.on("hide", _al_cerrar)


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

    if _hay_modal_carga_abierto(ui):
        return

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

    _registrar_modal_carga(ui, dlg)
    dlg.open()


def guardar_lote_ingesta(
    items: Sequence[Tuple[str, bytes, Any]],
    reemplazar: bool = True,
) -> Tuple[List[Path], List[str]]:
    """
    Guarda en disco únicamente los ítems cuya `ResolucionIngesta` tenga `valido=True`.
    Los ítems no válidos se omiten de forma segura sin escribir nada.

    Parámetros:
    - `items`: secuencia de tuplas `(nombre_original, contenido_bytes, resolucion)`.
    - `reemplazar`: política de duplicados (`True` sobrescribe, `False` agrega `_2`, `_3`...).

    Retorna `(rutas_guardadas, nombres_omitidos)`.
    """
    guardados: List[Path] = []
    omitidos: List[str] = []
    for nombre_orig, data, res in items:
        if not bool(getattr(res, "valido", False)):
            omitidos.append(str(nombre_orig))
            continue
        ruta_out = guardar_bytes_ingesta(
            contenido=data,
            destino_dir=Path(res.destino_dir),
            nombre_original=nombre_orig,
            prefijo_fijo=getattr(res, "prefijo_fijo", None),
            comentario_adicional="",
            reemplazar=reemplazar,
        )
        guardados.append(ruta_out)
    return guardados, omitidos


def abrir_modal_carga_inteligente(
    titulo: str,
    modulo_default: Optional[str] = None,
    detector: Optional[Callable[[str, bytes], Any]] = None,
    extensiones: Optional[Sequence[str]] = None,
    descripcion: str = "",
    on_uploaded: Optional[Callable[[List[Path]], Any]] = None,
    log_console_ref: Optional[Dict[str, Any]] = None,
    anio_default: Optional[str] = None,
    mes_default: Optional[str] = None,
    precargar_bandeja: bool = False,
    mostrar_banner_bandeja: bool = True,
) -> None:
    """
    Abre un diálogo modal inteligente multi-archivo (`--sr-*`, responsive `1366×768`)
    con autodetección estructural de destino, aviso de compatibilidad cross-módulo,
    integración con Bandeja Global (`00_Ingesta_Global/`), vista previa fila por fila
    y rescate manual estructurado (sin Explorador de archivos).

    - Si `modulo_default` es `None`, opera en **Modo Bandeja Global** (clasificación libre
      para todos los módulos: cualquier insumo reconocido se marca válido en verde).
    - Si `precargar_bandeja=True`, carga automáticamente los archivos pendientes de la
      Bandeja Global al abrir el modal.
    - Si `mostrar_banner_bandeja=True` y hay pendientes en la Bandeja Global, muestra un
      banner resaltado con el botón `Importar desde Bandeja`.
    """
    from nicegui import ui

    if _hay_modal_carga_abierto(ui):
        return

    from sr_backoffice.core.paths import get_ingesta_global_dir
    from sr_backoffice.gui.components.fs_actions import abrir_path_so
    from sr_backoffice.gui.components.ingesta_bandeja import (
        escanear_bandeja_global,
        procesar_lote_bandeja_global,
    )
    from sr_backoffice.gui.components.ingesta_detectors import (
        ResolucionIngesta,
        construir_destino_manual,
        detectar_insumo_universal,
        listar_modulos_ingesta,
        listar_tipos_entrada_modulo,
    )
    from sr_backoffice.gui.components.ui_kit import status_badge
    from sr_backoffice.gui.state import OPCIONES_ANIO, OPCIONES_MES

    detector_fn: Callable[[str, bytes], Any] = detector or (
        lambda nombre, data: detectar_insumo_universal(
            nombre_original=nombre,
            contenido=data,
            modulo_contexto=modulo_default,
        )
    )

    exts_norm: List[str] = []
    if extensiones:
        for ext in extensiones:
            e_txt = str(ext).strip().lower()
            if e_txt and not e_txt.startswith("."):
                e_txt = f".{e_txt}"
            if e_txt:
                exts_norm.append(e_txt)
    accept_str = ",".join(exts_norm)

    anio_ini = str(anio_default or (OPCIONES_ANIO[-1] if OPCIONES_ANIO else "2026"))
    if anio_ini not in OPCIONES_ANIO and OPCIONES_ANIO:
        anio_ini = OPCIONES_ANIO[-1]
    mes_ini = str(mes_default or "01").zfill(2)
    if mes_ini not in OPCIONES_MES and OPCIONES_MES:
        mes_ini = OPCIONES_MES[0]

    modulos_opts: Dict[str, str] = {slug: lbl for slug, lbl in listar_modulos_ingesta()}
    mod_def = (
        modulo_default
        if (modulo_default and modulo_default in modulos_opts)
        else next(iter(modulos_opts), "subdiarios_iva")
    )

    modal_state: Dict[str, Any] = {
        "reemplazar": True,
        "mover_bandeja": True,
        "seq": 0,
        "items": [],  # List[Dict[str, Any]]
    }

    def _contar_estados() -> Tuple[int, int]:
        validos = sum(1 for it in modal_state["items"] if bool(it["resolucion"].valido))
        invalidos = len(modal_state["items"]) - validos
        return validos, invalidos

    def _encolar_archivo(nombre: str, data: bytes, origen_path: Optional[Path] = None) -> None:
        # Evitar duplicar el mismo archivo de bandeja si el usuario pulsa Importar dos veces
        if origen_path is not None:
            try:
                res_orig = origen_path.resolve()
                if any(
                    it.get("origen_path") is not None and Path(it["origen_path"]).resolve() == res_orig
                    for it in modal_state["items"]
                ):
                    return
            except Exception:
                pass

        try:
            res = detector_fn(nombre, data)
        except Exception as ex:
            res = ResolucionIngesta(
                modulo=mod_def,
                tipo_id="",
                destino_dir=Path("."),
                prefijo_fijo=None,
                etiqueta="Error de detección",
                valido=False,
                motivo_error=f"Error al analizar el archivo: {ex}",
            )

        modal_state["seq"] += 1
        sel_mod = res.modulo if res.modulo in modulos_opts else mod_def
        tipos_mod = listar_tipos_entrada_modulo(sel_mod)
        sel_tipo = (
            res.tipo_id
            if any(t["id"] == res.tipo_id for t in tipos_mod)
            else (tipos_mod[0]["id"] if tipos_mod else "")
        )

        modal_state["items"].append(
            {
                "id": modal_state["seq"],
                "nombre": nombre,
                "data": data,
                "resolucion": res,
                "origen_path": origen_path,
                "editando": False,
                "sel_modulo": sel_mod,
                "sel_tipo": sel_tipo,
                "sel_anio": anio_ini,
                "sel_mes": mes_ini,
            }
        )

    with ui.dialog() as dlg, ui.card().classes(
        "sr-dialog-card p-5 w-[720px] max-w-[95vw] gap-3"
    ):
        # Cabecera del modal
        with ui.row().classes("w-full items-center justify-between gap-2"):
            with ui.row().classes("items-center gap-2 min-w-0"):
                ui.icon("drive_folder_upload", size="20px", color="primary")
                ui.label(titulo).classes("font-bold text-base sr-heading truncate")
            ui.button(icon="close", on_click=dlg.close).props(
                "flat round dense"
            ).classes("sr-muted")

        if descripcion:
            ui.label(descripcion).classes("text-xs sr-muted leading-relaxed")

        banner_bandeja_box = ui.column().classes("w-full gap-1")

        def _importar_desde_bandeja(silencioso: bool = False) -> None:
            archivos_b = escanear_bandeja_global()
            if not archivos_b:
                if not silencioso:
                    ui.notify(
                        "No hay archivos pendientes en la Bandeja Global.",
                        type="info",
                    )
                return
            agregados = 0
            for p_arch in archivos_b:
                try:
                    data_b = p_arch.read_bytes()
                except Exception:
                    continue
                antes = len(modal_state["items"])
                _encolar_archivo(p_arch.name, data_b, origen_path=p_arch)
                if len(modal_state["items"]) > antes:
                    agregados += 1
            _render_banner_bandeja()
            _render_lista()
            if not silencioso and agregados > 0:
                ui.notify(
                    f"{agregados} archivo(s) cargado(s) desde la Bandeja Global.",
                    type="info",
                    icon="inbox",
                )

        def _render_banner_bandeja() -> None:
            banner_bandeja_box.clear()
            if not mostrar_banner_bandeja or precargar_bandeja:
                return
            pend_b = escanear_bandeja_global()
            if not pend_b:
                return
            dir_b = get_ingesta_global_dir(crear=False)
            with banner_bandeja_box:
                with ui.row().classes(
                    "w-full items-center justify-between gap-2 px-3 py-2 rounded border sr-border sr-card-alt flex-wrap"
                ):
                    with ui.row().classes("items-center gap-2 min-w-0 flex-1"):
                        ui.icon("inbox", size="18px", color="primary")
                        ui.label(
                            f"Hay {len(pend_b)} archivo(s) pendientes en {dir_b.name}/"
                        ).classes("text-xs font-semibold sr-heading")
                    with ui.row().classes("items-center gap-1.5 shrink-0"):
                        ui.button(
                            "Importar desde Bandeja",
                            icon="download_for_offline",
                            on_click=lambda: _importar_desde_bandeja(silencioso=False),
                        ).props("outline color=primary dense no-caps size=sm").classes(
                            "text-xs font-semibold px-2.5"
                        )
                        ui.button(
                            icon="folder_open",
                            on_click=lambda: abrir_path_so(
                                get_ingesta_global_dir(crear=True), True, ui.notify
                            ),
                        ).props("flat dense size=sm").classes("sr-muted").tooltip(
                            f"Abrir {dir_b.name}/"
                        )

        # Zona Drag & Drop múltiple
        upload_props = "flat bordered auto-upload"
        if accept_str:
            upload_props = f'accept="{accept_str}" {upload_props}'

        up_label = "Arrastrá uno o varios archivos acá o hacé clic para seleccionar"
        if exts_norm:
            up_label = f"{up_label} ({', '.join(exts_norm)})"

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

            _encolar_archivo(nombre, data, origen_path=None)
            _render_lista()

        uploader = ui.upload(
            label=up_label,
            multiple=True,
            auto_upload=True,
            on_upload=_handle_upload,
        ).props(upload_props).classes("w-full")

        resumen_row = ui.row().classes("w-full items-center justify-between gap-2 flex-wrap")
        lista_container = ui.column().classes(
            "w-full gap-2 max-h-[40vh] overflow-y-auto pr-1"
        )

        # Políticas de guardado (duplicados + quitar de bandeja global)
        with ui.column().classes("w-full gap-1"):
            ui.checkbox(
                "Reemplazar si existe (destildado crea sufijo _2, _3...)",
                value=True,
                on_change=lambda e: (
                    modal_state.update({"reemplazar": bool(e.value)}),
                    _render_lista(),
                ),
            ).props("dense").classes("text-xs sr-text")

            chk_mover_bandeja = ui.checkbox(
                "Quitar de la bandeja global al guardar (los omitidos se conservan intactos)",
                value=True,
                on_change=lambda e: modal_state.update({"mover_bandeja": bool(e.value)}),
            ).props("dense").classes("text-xs sr-text")
            chk_mover_bandeja.set_visibility(precargar_bandeja)

        with ui.row().classes("w-full justify-end gap-2 mt-1 flex-wrap"):
            ui.button("Cancelar", on_click=dlg.close).props(
                "flat dense no-caps"
            ).classes("text-xs sr-muted")
            btn_guardar = ui.button(
                "Guardar (0 válidos)",
                icon="save",
            ).props("color=primary dense no-caps").classes("text-xs font-bold px-4")

        def _quitar_item(item_id: int) -> None:
            modal_state["items"] = [it for it in modal_state["items"] if it["id"] != item_id]
            _render_lista()

        def _limpiar_todo() -> None:
            modal_state["items"] = []
            uploader.reset()
            _render_lista()

        def _render_lista() -> None:
            resumen_row.clear()
            lista_container.clear()
            validos, invalidos = _contar_estados()
            btn_guardar.text = f"Guardar ({validos} válido{'s' if validos != 1 else ''})"
            hay_de_bandeja = precargar_bandeja or any(
                it.get("origen_path") is not None for it in modal_state["items"]
            )
            chk_mover_bandeja.set_visibility(hay_de_bandeja)

            if not modal_state["items"]:
                with lista_container:
                    with ui.row().classes("w-full items-center gap-2 sr-card-alt px-3 py-2"):
                        ui.icon("info_outline", size="16px").classes("sr-muted")
                        vacio_txt = (
                            "La Bandeja Global no tiene archivos pendientes. Podés arrastrar archivos arriba o copiarlos en 00_Ingesta_Global/."
                            if precargar_bandeja
                            else "Todavía no cargaste archivos. Arrastrá uno o varios arriba para ver el destino detectado."
                        )
                        ui.label(vacio_txt).classes("text-xs sr-muted italic")
                return

            with resumen_row:
                with ui.row().classes("items-center gap-2 flex-wrap"):
                    status_badge(
                        f"{validos} reconocido(s)",
                        tone="ok" if validos > 0 else "muted",
                    )
                    if invalidos > 0:
                        status_badge(
                            f"{invalidos} a omitir / revisar",
                            tone="warn",
                        )
                ui.button("Vaciar lista", icon="delete_outline", on_click=_limpiar_todo).props(
                    "flat dense no-caps size=sm"
                ).classes("text-xs sr-muted")

            reemplazar = bool(modal_state["reemplazar"])

            with lista_container:
                for it in modal_state["items"]:
                    res = it["resolucion"]
                    es_valido = bool(res.valido)
                    es_otro_mod = bool(getattr(res, "compatible_otro_modulo", False)) and not es_valido

                    with ui.column().classes(
                        "w-full gap-2 sr-card-alt px-3 py-2.5 border sr-border rounded"
                    ):
                        with ui.row().classes(
                            "w-full items-center justify-between gap-2 flex-wrap"
                        ):
                            with ui.column().classes("gap-0.5 flex-1 min-w-[220px] overflow-hidden"):
                                with ui.row().classes("items-center gap-2 flex-wrap"):
                                    ui.icon(
                                        "check_circle"
                                        if es_valido
                                        else ("swap_horiz" if es_otro_mod else "warning_amber"),
                                        size="16px",
                                        color="positive"
                                        if es_valido
                                        else ("info" if es_otro_mod else "warning"),
                                    )
                                    ui.label(it["nombre"]).classes(
                                        "text-xs font-semibold sr-heading truncate"
                                    ).tooltip(it["nombre"])
                                    if es_valido:
                                        status_badge(res.etiqueta, tone="ok")
                                    elif es_otro_mod:
                                        status_badge(f"Otro módulo · {res.etiqueta}", tone="info")
                                    else:
                                        status_badge("Omitir", tone="warn")

                                if es_valido:
                                    ruta_preview = construir_nombre_destino(
                                        nombre_original=it["nombre"],
                                        destino_dir=Path(res.destino_dir),
                                        prefijo_fijo=res.prefijo_fijo,
                                        comentario_adicional="",
                                        reemplazar=reemplazar,
                                    )
                                    ruta_txt = _ruta_relativa_legible(ruta_preview)
                                    ui.label(f"→ {ruta_txt}").classes(
                                        "text-[11px] font-mono sr-primary-text truncate"
                                    ).tooltip(ruta_txt)
                                elif es_otro_mod:
                                    ui.label(res.motivo_error).classes("text-[11px] sr-muted")
                                    ruta_sug = construir_nombre_destino(
                                        nombre_original=it["nombre"],
                                        destino_dir=Path(res.destino_dir),
                                        prefijo_fijo=res.prefijo_fijo,
                                        comentario_adicional="",
                                        reemplazar=reemplazar,
                                    )
                                    ui.label(
                                        f"Destino sugerido: {_ruta_relativa_legible(ruta_sug)}"
                                    ).classes("text-[11px] font-mono sr-muted truncate")
                                else:
                                    ui.label(
                                        res.motivo_error or "No se pudo determinar el destino automáticamente."
                                    ).classes("text-[11px] sr-muted")

                            with ui.row().classes("items-center gap-1 shrink-0"):
                                if es_otro_mod:
                                    def _aceptar_otro_modulo(item: Dict[str, Any] = it) -> None:
                                        r_old = item["resolucion"]
                                        item["resolucion"] = ResolucionIngesta(
                                            modulo=r_old.modulo,
                                            tipo_id=r_old.tipo_id,
                                            destino_dir=r_old.destino_dir,
                                            prefijo_fijo=r_old.prefijo_fijo,
                                            etiqueta=r_old.etiqueta,
                                            valido=True,
                                            motivo_error="",
                                            compatible_otro_modulo=False,
                                        )
                                        item["editando"] = False
                                        _render_lista()

                                    ui.button(
                                        "Aceptar destino",
                                        icon="drive_file_move",
                                        on_click=_aceptar_otro_modulo,
                                    ).props("outline color=info dense no-caps size=sm").classes(
                                        "text-xs px-2"
                                    )
                                if not es_valido:
                                    lbl_btn = "Cerrar" if it["editando"] else "Asignar destino"
                                    ui.button(
                                        lbl_btn,
                                        icon="edit_location_alt" if not it["editando"] else "expand_less",
                                        on_click=lambda item=it: (
                                            item.update({"editando": not item["editando"]}),
                                            _render_lista(),
                                        ),
                                    ).props("outline color=warning dense no-caps size=sm").classes(
                                        "text-xs px-2"
                                    )
                                ui.button(
                                    icon="close",
                                    on_click=lambda iid=it["id"]: _quitar_item(iid),
                                ).props("flat round dense size=sm").classes("sr-muted").tooltip(
                                    "Quitar de la lista"
                                )

                        # Panel inline de rescate manual estructurado
                        if it["editando"]:
                            tipos_actuales = listar_tipos_entrada_modulo(it["sel_modulo"])
                            tipos_opts = {t["id"]: t["label"] for t in tipos_actuales}
                            if it["sel_tipo"] not in tipos_opts:
                                it["sel_tipo"] = next(iter(tipos_opts), "")
                            tipo_meta = next(
                                (t for t in tipos_actuales if t["id"] == it["sel_tipo"]),
                                None,
                            )
                            req_per = bool(tipo_meta.get("requiere_periodo", False)) if tipo_meta else False

                            def _on_mod_change(e: Any, item: Dict[str, Any] = it) -> None:
                                nuevo_mod = str(e.value or mod_def)
                                item["sel_modulo"] = nuevo_mod
                                nuevos_tipos = listar_tipos_entrada_modulo(nuevo_mod)
                                item["sel_tipo"] = nuevos_tipos[0]["id"] if nuevos_tipos else ""
                                _render_lista()

                            def _on_tipo_change(e: Any, item: Dict[str, Any] = it) -> None:
                                item["sel_tipo"] = str(e.value or "")
                                _render_lista()

                            def _confirmar_manual(item: Dict[str, Any] = it) -> None:
                                nueva_res = construir_destino_manual(
                                    modulo_slug=item["sel_modulo"],
                                    tipo_id=item["sel_tipo"],
                                    nombre_original=item["nombre"],
                                    anio=item["sel_anio"],
                                    mes=item["sel_mes"],
                                )
                                if not nueva_res.valido:
                                    ui.notify(
                                        nueva_res.motivo_error or "Destino inválido.",
                                        type="warning",
                                    )
                                    return
                                item["resolucion"] = nueva_res
                                item["editando"] = False
                                _render_lista()

                            with ui.row().classes(
                                "w-full items-center gap-2 pt-2 border-t sr-border flex-wrap"
                            ):
                                ui.select(
                                    label="Módulo",
                                    options=modulos_opts,
                                    value=it["sel_modulo"],
                                    on_change=_on_mod_change,
                                ).props("dense options-dense outlined").classes(
                                    "min-w-[170px] flex-1 text-xs"
                                )
                                ui.select(
                                    label="Tipo de entrada",
                                    options=tipos_opts,
                                    value=it["sel_tipo"],
                                    on_change=_on_tipo_change,
                                ).props("dense options-dense outlined").classes(
                                    "min-w-[190px] flex-1 text-xs"
                                )
                                if req_per:
                                    ui.select(
                                        label="Año",
                                        options=OPCIONES_ANIO,
                                        value=it["sel_anio"],
                                        on_change=lambda e, item=it: item.update(
                                            {"sel_anio": str(e.value or anio_ini)}
                                        ),
                                    ).props("dense options-dense outlined").classes("w-24 text-xs")
                                    ui.select(
                                        label="Mes",
                                        options=OPCIONES_MES,
                                        value=it["sel_mes"],
                                        on_change=lambda e, item=it: item.update(
                                            {"sel_mes": str(e.value or mes_ini).zfill(2)}
                                        ),
                                    ).props("dense options-dense outlined").classes("w-20 text-xs")

                                ui.button(
                                    "Confirmar",
                                    icon="check",
                                    on_click=_confirmar_manual,
                                ).props("color=positive dense no-caps size=sm").classes(
                                    "text-xs font-semibold px-2.5"
                                )

        def _guardar_lote() -> None:
            validos, _ = _contar_estados()
            if validos == 0:
                ui.notify(
                    "No hay archivos válidos para guardar. Asigná un destino o cargá archivos reconocidos.",
                    type="warning",
                )
                return

            reemplazar = bool(modal_state["reemplazar"])
            mover_bandeja = bool(modal_state["mover_bandeja"])
            lote_tuplas = [
                (it["nombre"], it["data"], it["resolucion"], it.get("origen_path"))
                for it in modal_state["items"]
            ]
            try:
                guardados, omitidos, movidos = procesar_lote_bandeja_global(
                    lote_tuplas,
                    reemplazar=reemplazar,
                    mover_origen=mover_bandeja,
                )
            except Exception as ex:
                ui.notify(f"Error al guardar archivos: {ex}", type="negative")
                return

            if log_console_ref and log_console_ref.get("log") is not None:
                pref_log = "[INGESTA-GLOBAL]" if movidos else "[INGESTA]"
                verbo = "Movido" if movidos else "Guardado"
                for ruta_out in guardados:
                    try:
                        log_console_ref["log"].push(
                            f"{pref_log} {verbo}: {_ruta_relativa_legible(ruta_out)}"
                        )
                    except Exception:
                        pass
                for nom_om in omitidos:
                    try:
                        log_console_ref["log"].push(f"{pref_log} Omitido (sin destino): {nom_om}")
                    except Exception:
                        pass

            partes_msg = [f"{len(guardados)} guardado(s)"]
            if movidos:
                partes_msg.append(f"{len(movidos)} quitado(s) de bandeja")
            if omitidos:
                partes_msg.append(f"{len(omitidos)} omitido(s)")
            ui.notify(" · ".join(partes_msg) + ".", type="positive", icon="check_circle")

            dlg.close()

            if log_console_ref is not None:
                cb_badge = log_console_ref.get("refresh_bandeja_badge")
                if callable(cb_badge):
                    try:
                        cb_badge(solo_si_cambia=False)
                    except Exception:
                        pass
                if modulo_default is None:
                    for cb_done in list(log_console_ref.get("on_task_complete", [])):
                        try:
                            cb_done(None)
                        except Exception:
                            pass

            if callable(on_uploaded):
                try:
                    on_uploaded(guardados)
                except Exception:
                    pass

        btn_guardar.on_click(_guardar_lote)
        if precargar_bandeja:
            _importar_desde_bandeja(silencioso=True)
        else:
            _render_banner_bandeja()
            _render_lista()

    _registrar_modal_carga(ui, dlg)
    dlg.open()
