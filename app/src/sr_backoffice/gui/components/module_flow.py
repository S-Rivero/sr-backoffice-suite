"""
SR BackOffice Suite — Componentes de Flujo Estándar 3 Bloques (`module_flow.py`).

Estandariza la experiencia de los módulos:
- Bloque 1 (`render_bloque_entradas`): Checklist vivo de insumos con `+ Cargar` / `↻ Reemplazar`
- Bloque 3 (`render_bloque_resultados`): Últimos N resultados recientes con botones `Abrir` + `📁`
- Escáner puro testeable (`escanear_resultados_recientes`)
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple, Union

from sr_backoffice.gui.components.fs_actions import abrir_path_so
from sr_backoffice.gui.components.ui_kit import section_card, status_badge
from sr_backoffice.gui.components.upload_modal import abrir_modal_carga


def formatear_tamano(n_bytes: int) -> str:
    """Formatea un tamaño en bytes a texto legible (`B`, `KB`, `MB`, `GB`)."""
    valor = float(max(0, int(n_bytes)))
    for unidad in ("B", "KB", "MB", "GB"):
        if valor < 1024.0 or unidad == "GB":
            if unidad == "B":
                return f"{int(valor)} B"
            return f"{valor:.1f} {unidad}"
        valor /= 1024.0
    return f"{int(n_bytes)} B"


def _es_archivo_valido_resultado(p: Path) -> bool:
    """Ignora carpetas, archivos temporales de Office (`~$*`), `.gitkeep` y ocultos."""
    if not p.is_file():
        return False
    nom = p.name
    if nom.startswith("~$") or nom.startswith(".") or nom.lower() == "thumbs.db":
        return False
    return True


def escanear_resultados_recientes(
    carpetas: Union[Path, Sequence[Path]],
    limite: int = 5,
) -> List[Dict[str, Any]]:
    """
    Escanea una o más carpetas de resultados (recursivamente) y devuelve los
    `limite` archivos más recientes ordenados por `mtime` descendente.

    Cada ítem contiene:
      `{path, nombre, carpeta_rel, fecha_str, tamano_str, mtime}`
    """
    lista_carpetas: List[Path] = (
        [Path(carpetas)]
        if isinstance(carpetas, (str, Path))
        else [Path(c) for c in carpetas]
    )

    vistos: set[Path] = set()
    encontrados: List[Dict[str, Any]] = []

    for base in lista_carpetas:
        if not base.exists() or not base.is_dir():
            continue
        try:
            iterador = base.rglob("*")
        except Exception:
            continue
        for item in iterador:
            if not _es_archivo_valido_resultado(item):
                continue
            try:
                resuelto = item.resolve()
            except Exception:
                resuelto = item
            if resuelto in vistos:
                continue
            vistos.add(resuelto)
            try:
                st = item.stat()
                mtime = float(st.st_mtime)
                size = int(st.st_size)
            except Exception:
                continue

            try:
                rel_parent = item.parent.relative_to(base)
                carpeta_rel = (
                    base.name
                    if str(rel_parent) in ("", ".")
                    else f"{base.name}/{rel_parent.as_posix()}"
                )
            except Exception:
                carpeta_rel = item.parent.name

            encontrados.append(
                {
                    "path": item,
                    "nombre": item.name,
                    "carpeta_rel": carpeta_rel,
                    "fecha_str": datetime.fromtimestamp(mtime).strftime("%d/%m/%Y %H:%M"),
                    "tamano_str": formatear_tamano(size),
                    "mtime": mtime,
                }
            )

    encontrados.sort(key=lambda r: r["mtime"], reverse=True)
    return encontrados[: max(1, int(limite))]


def render_bloque_entradas(
    titulo: str,
    slots: List[Dict[str, Any]],
    on_refresh: Optional[Callable[[], Any]] = None,
    badge_contexto: Optional[str] = None,
    log_console_ref: Optional[Dict[str, Any]] = None,
    subtitulo: Optional[str] = None,
    accion_extra: Optional[Tuple[str, str, Callable[[], Any]]] = None,
) -> None:
    """
    Renderiza la tarjeta estándar **Bloque 1 — Archivos de Entrada (Checklist vivo)**.

    Cada dict de `slots` admite:
      - `label` (str): nombre legible del insumo
      - `destino_dir` (Path): carpeta destino donde se guarda
      - `detectado` (Optional[Path | str]): archivo detectado o texto de resumen (ej. "3 PDFs")
      - `cargado` (bool, opcional): override explícito de estado cargado
      - `requerido` (bool, default True): si es requerido u opcional
      - `prefijo_fijo` (Optional[str]): prefijo protegido para el modal
      - `extensiones` (Optional[Sequence[str]]): filtro de extensiones (ej. `[".xlsx", ".xls"]`)
      - `multiple` (bool, default False): carga múltiple
      - `descripcion` (str, opcional): ayuda corta en el modal
      - `btn_label` (str, opcional): etiqueta personalizada para el botón de carga
    """
    from nicegui import ui

    requeridos = [s for s in slots if s.get("requerido", True)]
    cargados_req = sum(
        1
        for s in requeridos
        if (s["cargado"] if "cargado" in s else bool(s.get("detectado")))
    )
    total_req = len(requeridos)

    if total_req == 0:
        cont_txt = f"{len(slots)} bandejas"
        cont_tone = "info"
    elif cargados_req == total_req:
        cont_txt = f"{cargados_req}/{total_req} requeridos cargados"
        cont_tone = "ok"
    else:
        cont_txt = f"{cargados_req}/{total_req} requeridos cargados"
        cont_tone = "warn"

    with section_card("p-4 gap-2.5"):
        with ui.row().classes("w-full items-center justify-between gap-2 flex-wrap"):
            with ui.column().classes("gap-0.5"):
                with ui.row().classes("items-center gap-2 flex-wrap"):
                    ui.label(f"1. {titulo}").classes("font-bold sr-heading text-sm")
                    if badge_contexto:
                        status_badge(badge_contexto, tone="info")
                if subtitulo:
                    ui.label(subtitulo).classes("text-xs sr-muted")

            with ui.row().classes("items-center gap-2 flex-wrap"):
                if accion_extra is not None:
                    lbl_extra, ico_extra, cb_extra = accion_extra
                    ui.button(
                        lbl_extra,
                        icon=ico_extra,
                        on_click=cb_extra,
                    ).props("outline color=primary dense no-caps").classes(
                        "text-xs font-semibold px-3.5 py-1 sr-border"
                    )
                status_badge(cont_txt, tone=cont_tone)
                if callable(on_refresh):
                    ui.button(
                        icon="refresh",
                        on_click=on_refresh,
                    ).props("outline dense size=sm").classes(
                        "sr-border sr-text"
                    ).tooltip("Refrescar checklist de entradas")

        with ui.column().classes("w-full gap-1.5"):
            for slot in slots:
                lbl_slot = str(slot.get("label", "Insumo"))
                dest_dir = Path(slot["destino_dir"])
                detectado = slot.get("detectado")
                requerido = bool(slot.get("requerido", True))
                cargado = bool(
                    slot["cargado"] if "cargado" in slot else bool(detectado)
                )
                prefijo = slot.get("prefijo_fijo")
                extensiones = slot.get("extensiones")
                multiple = bool(slot.get("multiple", False))
                desc_modal = str(slot.get("descripcion") or "")

                if isinstance(detectado, Path):
                    detalle_txt = detectado.name
                elif isinstance(detectado, str) and detectado.strip():
                    detalle_txt = detectado.strip()
                elif cargado:
                    detalle_txt = "Cargado"
                else:
                    detalle_txt = "Pendiente de carga" if requerido else "Opcional (sin archivo)"

                if cargado:
                    estado_txt, estado_tone = "✅ Cargado", "ok"
                elif requerido:
                    estado_txt, estado_tone = "⚠️ Falta", "warn"
                else:
                    estado_txt, estado_tone = "⚪ Opcional", "muted"

                btn_txt = slot.get("btn_label") or (
                    "↻ Reemplazar" if (cargado and not multiple) else "+ Cargar"
                )
                btn_ico = "sync" if (cargado and not multiple) else "upload_file"

                def _abrir_slot(
                    t: str = lbl_slot,
                    d: Path = dest_dir,
                    pf: Optional[str] = prefijo,
                    exts: Optional[Sequence[str]] = extensiones,
                    mult: bool = multiple,
                    desc: str = desc_modal,
                ) -> None:
                    def _despues(_rutas: List[Path]) -> None:
                        if callable(on_refresh):
                            on_refresh()

                    abrir_modal_carga(
                        titulo=f"Cargar — {t}",
                        destino_dir=d,
                        prefijo_fijo=pf,
                        extensiones=exts,
                        multiple=mult,
                        descripcion=desc,
                        on_uploaded=_despues,
                        log_console_ref=log_console_ref,
                    )

                with ui.row().classes(
                    "w-full items-center justify-between gap-2 px-3 py-2 sr-card-alt flex-wrap"
                ):
                    with ui.column().classes("gap-0.5 flex-1 min-w-[200px] overflow-hidden"):
                        ui.label(lbl_slot).classes(
                            "text-xs font-semibold sr-heading truncate"
                        )
                        ui.label(detalle_txt).classes(
                            "text-[11px] font-mono sr-muted truncate"
                        ).tooltip(detalle_txt)

                    with ui.row().classes("items-center gap-2 shrink-0"):
                        status_badge(estado_txt, tone=estado_tone)
                        ui.button(
                            btn_txt,
                            icon=btn_ico,
                            on_click=_abrir_slot,
                        ).props(
                            "outline color=primary dense no-caps"
                            if not cargado or multiple
                            else "outline dense no-caps"
                        ).classes("text-xs px-2.5 sr-border")
                        ui.button(
                            icon="folder_open",
                            on_click=lambda d=dest_dir: abrir_path_so(d, True, ui.notify),
                        ).props("flat dense size=sm").classes("sr-muted").tooltip(
                            f"Abrir carpeta ({dest_dir.name})"
                        )


def render_bloque_resultados(
    carpetas: Union[Path, Sequence[Path]],
    limite: int = 5,
    titulo: str = "Resultados Recientes",
    subtitulo: Optional[str] = None,
    log_console_ref: Optional[Dict[str, Any]] = None,
) -> Callable[[], Any]:
    """
    Renderiza la tarjeta estándar **Bloque 3 — Resultados Recientes** (`@ui.refreshable`).

    Si se provee `log_console_ref`, registra automáticamente su `.refresh()` en
    `log_console_ref["on_task_complete"]` para actualizarse al finalizar cualquier tarea.
    Retorna la función `refreshable` (con `.refresh()`).
    """
    from nicegui import ui

    @ui.refreshable
    def _bloque_resultados() -> None:
        items = escanear_resultados_recientes(carpetas, limite=limite)

        with section_card("p-4 gap-2.5"):
            with ui.row().classes("w-full items-center justify-between gap-2 flex-wrap"):
                with ui.column().classes("gap-0.5"):
                    with ui.row().classes("items-center gap-2"):
                        ui.label(f"3. {titulo}").classes("font-bold sr-heading text-sm")
                        status_badge(
                            f"{len(items)} archivo(s)",
                            tone="info" if items else "muted",
                        )
                    if subtitulo:
                        ui.label(subtitulo).classes("text-xs sr-muted")

                ui.button(
                    icon="refresh",
                    on_click=_bloque_resultados.refresh,
                ).props("outline dense size=sm").classes(
                    "sr-border sr-text"
                ).tooltip("Refrescar resultados recientes")

            if not items:
                with ui.row().classes("w-full items-center gap-2 px-3 py-2 sr-card-alt"):
                    ui.icon("history", size="18px").classes("sr-muted")
                    ui.label(
                        "Aún no se generaron resultados en esta carpeta. "
                        "Ejecutá el proceso arriba para verlos aquí."
                    ).classes("text-xs sr-muted italic")
                return

            with ui.column().classes("w-full gap-1.5"):
                for item in items:
                    ruta_archivo: Path = item["path"]
                    carpeta_padre: Path = ruta_archivo.parent
                    with ui.row().classes(
                        "w-full items-center justify-between gap-2 px-3 py-2 sr-card-alt flex-wrap"
                    ):
                        with ui.column().classes(
                            "gap-0.5 flex-1 min-w-[200px] overflow-hidden"
                        ):
                            ui.label(item["nombre"]).classes(
                                "text-xs font-semibold sr-heading font-mono truncate"
                            ).tooltip(str(ruta_archivo))
                            ui.label(
                                f"{item['carpeta_rel']}  ·  {item['fecha_str']}  ·  {item['tamano_str']}"
                            ).classes("text-[11px] sr-muted truncate")

                        with ui.row().classes("items-center gap-1.5 shrink-0"):
                            ui.button(
                                "Abrir",
                                icon="open_in_new",
                                on_click=lambda p=ruta_archivo: abrir_path_so(
                                    p, False, ui.notify
                                ),
                            ).props("outline color=secondary dense no-caps").classes(
                                "text-xs px-2.5 font-semibold"
                            )
                            ui.button(
                                "📁",
                                on_click=lambda d=carpeta_padre: abrir_path_so(
                                    d, True, ui.notify
                                ),
                            ).props("outline dense no-caps").classes(
                                "text-xs px-2 sr-border sr-text"
                            ).tooltip("Abrir carpeta contenedora")

    _bloque_resultados()

    if log_console_ref is not None:
        log_console_ref.setdefault("on_task_complete", []).append(
            lambda _res=None, fn=_bloque_resultados: fn.refresh()
        )

    return _bloque_resultados
