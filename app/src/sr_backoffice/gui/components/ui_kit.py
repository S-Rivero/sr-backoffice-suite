"""
SR BackOffice Suite — UI Kit Reutilizable (Design System `--sr-*`).

Provee componentes visuales estandarizados compatibles con Dark y Light Mode:
- `page_header(...)`
- `section_card(...)`
- `status_badge(...)`
- `empty_state(...)`
"""

from __future__ import annotations

from typing import Any, Callable, Dict, Iterable, Optional, Tuple


_TONE_CLASS_MAP: Dict[str, str] = {
    "primary": "sr-badge sr-badge-primary",
    "info": "sr-badge sr-badge-info",
    "ok": "sr-badge sr-badge-ok",
    "warn": "sr-badge sr-badge-warn",
    "error": "sr-badge sr-badge-error",
    "muted": "sr-badge sr-badge-muted",
}


def status_badge(texto: str, tone: str = "info", extra_classes: str = "") -> Any:
    """Crea una pill/badge semántica estilizada con variables `--sr-*`."""
    from nicegui import ui

    cls = _TONE_CLASS_MAP.get(tone, _TONE_CLASS_MAP["info"])
    if extra_classes:
        cls = f"{cls} {extra_classes}"
    return ui.label(texto).classes(cls)


def actualizar_status_badge(badge: Any, texto: str, tone: str = "info") -> None:
    """Actualiza el texto y el tono semántico de un badge existente."""
    if badge is None:
        return
    badge.text = texto
    clases_tono = " ".join(
        f"sr-badge-{t}" for t in ("primary", "info", "ok", "warn", "error", "muted")
    )
    tone_eff = tone if tone in _TONE_CLASS_MAP else "info"
    badge.classes(remove=clases_tono, add=f"sr-badge sr-badge-{tone_eff}")


def section_card(extra_classes: str = "") -> Any:
    """Retorna un `ui.card` homologado con bordes, fondo y sombras `--sr-*`."""
    from nicegui import ui

    base = "w-full sr-card p-5 gap-3"
    cls = f"{base} {extra_classes}".strip() if extra_classes else base
    return ui.card().classes(cls)


def empty_state(icono: str, titulo: str, descripcion: str = "") -> Any:
    """Renderiza un bloque de estado vacío limpio y legible en Dark y Light Mode."""
    from nicegui import ui

    with ui.column().classes(
        "w-full items-center justify-center text-center py-8 px-4 sr-card-alt gap-2"
    ) as cont:
        ui.icon(icono, size="36px").classes("sr-muted opacity-80")
        ui.label(titulo).classes("text-sm font-semibold sr-heading")
        if descripcion:
            ui.label(descripcion).classes("text-xs sr-muted max-w-md")
    return cont


def page_header(
    emoji: str,
    titulo: str,
    subtitulo: str,
    periodo_badge: Optional[Tuple[str, str]] = None,
    folder_buttons: Optional[Iterable[Tuple[str, str, Callable[[], Any]]]] = None,
) -> Dict[str, Any]:
    """
    Construye una cabecera de módulo estandarizada con:
    - Emoji + Título + Subtítulo
    - Badge contextual de período opcional: `(texto, tone)`
    - Botones contextuales de acceso a carpetas: iterable de `(label, icon, on_click)`

    Retorna dict con referencias útiles (`{"periodo_badge": widget | None}`).
    """
    from nicegui import ui

    refs: Dict[str, Any] = {"periodo_badge": None}

    with ui.row().classes(
        "w-full items-start justify-between gap-3 flex-wrap pb-2 border-b sr-border"
    ):
        with ui.column().classes("gap-1 min-w-[260px] flex-1"):
            with ui.row().classes("items-center gap-2 flex-wrap"):
                ui.label(f"{emoji} {titulo}").classes(
                    "text-xl font-bold sr-heading tracking-tight"
                )
                if periodo_badge is not None:
                    b_txt, b_tone = periodo_badge
                    refs["periodo_badge"] = status_badge(b_txt, tone=b_tone)
            if subtitulo:
                ui.label(subtitulo).classes("text-xs sr-muted leading-relaxed")

        if folder_buttons:
            with ui.row().classes("items-center gap-2 flex-wrap"):
                for label, icon, handler in folder_buttons:
                    ui.button(
                        label,
                        icon=icon,
                        on_click=handler,
                    ).props("outline dense no-caps").classes(
                        "text-xs px-2.5 py-1 sr-border"
                    )

    return refs
