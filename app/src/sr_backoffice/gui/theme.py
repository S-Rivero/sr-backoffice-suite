"""
SR BackOffice Suite — Sistema de Diseño, Paletas Cromáticas y Temas en Vivo.

Provee 4 paletas oficiales (3 Dark + 1 Light) con cambio dinámico en vivo
mediante CSS Custom Properties (`--sr-*`), clases en `body` y `ui.dark_mode()`.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List, Optional

from sr_backoffice.core.paths import DIR_CONFIG

DEFAULT_THEME_KEY = "carbon_emerald"
DEFAULT_THEME = DEFAULT_THEME_KEY

THEMES: Dict[str, Dict[str, Any]] = {
    "carbon_emerald": {
        "key": "carbon_emerald",
        "label": "Carbon Emerald",
        "mode_label": "Dark",
        "is_dark": True,
        "swatch": "#10b981",
        "bg_swatch": "#0b0f14",
        "tokens": {
            "--sr-bg": "#0b0f14",
            "--sr-surface": "#111720",
            "--sr-card": "#151c27",
            "--sr-card-alt": "#1b2432",
            "--sr-border": "#243042",
            "--sr-primary": "#10b981",
            "--sr-primary-soft": "rgba(16, 185, 129, 0.15)",
            "--sr-accent": "#14b8a6",
            "--sr-text": "#e2e8f0",
            "--sr-heading": "#f8fafc",
            "--sr-muted": "#94a3b8",
            "--sr-log-bg": "#070a0e",
            "--sr-log-text": "#34d399",
            "--sr-hover": "rgba(255, 255, 255, 0.05)",
            "--sr-shadow": "0 8px 24px rgba(0, 0, 0, 0.35)",
        },
        "quasar": {
            "primary": "#10b981",
            "secondary": "#14b8a6",
            "accent": "#f59e0b",
            "dark": "#0b0f14",
            "positive": "#10b981",
            "negative": "#ef4444",
            "warning": "#f59e0b",
            "info": "#38bdf8",
        },
    },
    "obsidian_indigo": {
        "key": "obsidian_indigo",
        "label": "Obsidian Indigo",
        "mode_label": "Dark",
        "is_dark": True,
        "swatch": "#6366f1",
        "bg_swatch": "#090b12",
        "tokens": {
            "--sr-bg": "#090b12",
            "--sr-surface": "#101422",
            "--sr-card": "#151a2e",
            "--sr-card-alt": "#1c233d",
            "--sr-border": "#263052",
            "--sr-primary": "#6366f1",
            "--sr-primary-soft": "rgba(99, 102, 241, 0.18)",
            "--sr-accent": "#38bdf8",
            "--sr-text": "#e2e8f0",
            "--sr-heading": "#f8fafc",
            "--sr-muted": "#94a3b8",
            "--sr-log-bg": "#060810",
            "--sr-log-text": "#818cf8",
            "--sr-hover": "rgba(255, 255, 255, 0.05)",
            "--sr-shadow": "0 8px 24px rgba(0, 0, 0, 0.38)",
        },
        "quasar": {
            "primary": "#6366f1",
            "secondary": "#38bdf8",
            "accent": "#f59e0b",
            "dark": "#090b12",
            "positive": "#10b981",
            "negative": "#ef4444",
            "warning": "#f59e0b",
            "info": "#38bdf8",
        },
    },
    "slate_violet": {
        "key": "slate_violet",
        "label": "Slate Violet",
        "mode_label": "Dark",
        "is_dark": True,
        "swatch": "#8b5cf6",
        "bg_swatch": "#0f172a",
        "tokens": {
            "--sr-bg": "#0f172a",
            "--sr-surface": "#141e33",
            "--sr-card": "#1a263e",
            "--sr-card-alt": "#22304d",
            "--sr-border": "#2e3f5f",
            "--sr-primary": "#8b5cf6",
            "--sr-primary-soft": "rgba(139, 92, 246, 0.18)",
            "--sr-accent": "#2dd4bf",
            "--sr-text": "#e2e8f0",
            "--sr-heading": "#f8fafc",
            "--sr-muted": "#94a3b8",
            "--sr-log-bg": "#090f1d",
            "--sr-log-text": "#a78bfa",
            "--sr-hover": "rgba(255, 255, 255, 0.05)",
            "--sr-shadow": "0 8px 24px rgba(0, 0, 0, 0.35)",
        },
        "quasar": {
            "primary": "#8b5cf6",
            "secondary": "#14b8a6",
            "accent": "#f59e0b",
            "dark": "#0f172a",
            "positive": "#10b981",
            "negative": "#ef4444",
            "warning": "#f59e0b",
            "info": "#38bdf8",
        },
    },
    "daylight_slate": {
        "key": "daylight_slate",
        "label": "Daylight Slate",
        "mode_label": "Light",
        "is_dark": False,
        "swatch": "#0f766e",
        "bg_swatch": "#f1f5f9",
        "tokens": {
            "--sr-bg": "#f1f5f9",
            "--sr-surface": "#ffffff",
            "--sr-card": "#ffffff",
            "--sr-card-alt": "#f8fafc",
            "--sr-border": "#cbd5e1",
            "--sr-primary": "#0f766e",
            "--sr-primary-soft": "rgba(15, 118, 110, 0.11)",
            "--sr-accent": "#2563eb",
            "--sr-text": "#1e293b",
            "--sr-heading": "#0f172a",
            "--sr-muted": "#475569",
            "--sr-log-bg": "#0f172a",
            "--sr-log-text": "#34d399",
            "--sr-hover": "rgba(15, 23, 42, 0.05)",
            "--sr-shadow": "0 4px 16px rgba(15, 23, 42, 0.08)",
        },
        "quasar": {
            "primary": "#0f766e",
            "secondary": "#2563eb",
            "accent": "#d97706",
            "dark": "#0f172a",
            "positive": "#059669",
            "negative": "#dc2626",
            "warning": "#d97706",
            "info": "#0284c7",
        },
    },
}

THEME_ORDER: List[str] = [
    "carbon_emerald",
    "obsidian_indigo",
    "slate_violet",
    "daylight_slate",
]


def _generar_css_temas() -> str:
    """Genera las reglas CSS para todos los temas y utilidades `--sr-*`."""
    bloques: List[str] = []

    default_tokens = THEMES[DEFAULT_THEME_KEY]["tokens"]
    root_vars = "\n".join(f"  {k}: {v};" for k, v in default_tokens.items())
    bloques.append(f":root {{\n{root_vars}\n}}")

    for key, spec in THEMES.items():
        vars_css = "\n".join(f"  {k}: {v};" for k, v in spec["tokens"].items())
        bloques.append(f"body.theme-{key} {{\n{vars_css}\n}}")

    bloques.append(
        """
body {
  background-color: var(--sr-bg) !important;
  color: var(--sr-text) !important;
  font-family: 'Inter', 'Segoe UI', Roboto, system-ui, sans-serif;
  transition: background-color 0.2s ease, color 0.2s ease;
}
.sr-header {
  background-color: var(--sr-surface) !important;
  border-bottom: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
}
.sr-drawer {
  background-color: var(--sr-surface) !important;
  border-right: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
}
.sr-footer {
  background-color: var(--sr-surface) !important;
  border-top: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
}
.sr-card {
  background-color: var(--sr-card) !important;
  border: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
  border-radius: 14px !important;
  box-shadow: var(--sr-shadow);
}
.sr-card-alt {
  background-color: var(--sr-card-alt) !important;
  border: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
  border-radius: 12px !important;
}
.sr-surface {
  background-color: var(--sr-surface) !important;
  border: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
}
.sr-heading {
  color: var(--sr-heading) !important;
}
.sr-text {
  color: var(--sr-text) !important;
}
.sr-muted {
  color: var(--sr-muted) !important;
}
.sr-primary-text {
  color: var(--sr-primary) !important;
}
.sr-accent-text {
  color: var(--sr-accent) !important;
}
.sr-border {
  border-color: var(--sr-border) !important;
}
.sr-divider {
  background-color: var(--sr-border) !important;
}
.sr-log {
  background-color: var(--sr-log-bg) !important;
  color: var(--sr-log-text) !important;
  border: 1px solid var(--sr-border) !important;
  border-radius: 10px !important;
  font-family: 'JetBrains Mono', 'Cascadia Code', Consolas, monospace !important;
}
.sr-nav-group-label {
  color: var(--sr-muted);
  font-size: 0.68rem;
  font-weight: 700;
  letter-spacing: 0.08em;
  text-transform: uppercase;
  padding: 0.35rem 0.75rem 0.15rem 0.75rem;
}
.sr-nav-item {
  width: 100%;
  border-radius: 10px !important;
  padding: 0.45rem 0.65rem !important;
  color: var(--sr-text) !important;
  border: 1px solid transparent !important;
  transition: background-color 0.15s ease, border-color 0.15s ease, color 0.15s ease;
  cursor: pointer;
}
.sr-nav-item:hover {
  background-color: var(--sr-hover) !important;
}
.sr-nav-item-active {
  background-color: var(--sr-primary-soft) !important;
  border-color: var(--sr-primary) !important;
  color: var(--sr-heading) !important;
  font-weight: 700 !important;
}
.sr-nav-id {
  font-size: 0.68rem;
  font-weight: 700;
  padding: 0.1rem 0.35rem;
  border-radius: 6px;
  background-color: var(--sr-card-alt);
  color: var(--sr-muted);
  border: 1px solid var(--sr-border);
}
.sr-nav-item-active .sr-nav-id {
  background-color: var(--sr-primary);
  color: #ffffff;
  border-color: var(--sr-primary);
}
.sr-badge {
  display: inline-flex;
  align-items: center;
  gap: 0.35rem;
  font-size: 0.74rem;
  font-weight: 600;
  line-height: 1.1;
  padding: 0.28rem 0.65rem;
  border-radius: 9999px;
  border: 1px solid var(--sr-border);
  white-space: nowrap;
}
.sr-badge-primary {
  background-color: var(--sr-primary-soft);
  color: var(--sr-primary);
  border-color: var(--sr-primary);
}
.sr-badge-info {
  background-color: rgba(56, 189, 248, 0.14);
  color: #38bdf8;
  border-color: rgba(56, 189, 248, 0.45);
}
body.theme-daylight_slate .sr-badge-info {
  background-color: rgba(2, 132, 199, 0.10);
  color: #0369a1;
  border-color: rgba(2, 132, 199, 0.35);
}
.sr-badge-ok {
  background-color: rgba(16, 185, 129, 0.15);
  color: #34d399;
  border-color: rgba(16, 185, 129, 0.45);
}
body.theme-daylight_slate .sr-badge-ok {
  background-color: rgba(5, 150, 105, 0.10);
  color: #047857;
  border-color: rgba(5, 150, 105, 0.35);
}
.sr-badge-warn {
  background-color: rgba(245, 158, 11, 0.15);
  color: #fbbf24;
  border-color: rgba(245, 158, 11, 0.45);
}
body.theme-daylight_slate .sr-badge-warn {
  background-color: rgba(217, 119, 6, 0.11);
  color: #b45309;
  border-color: rgba(217, 119, 6, 0.38);
}
.sr-badge-error {
  background-color: rgba(239, 68, 68, 0.15);
  color: #f87171;
  border-color: rgba(239, 68, 68, 0.45);
}
body.theme-daylight_slate .sr-badge-error {
  background-color: rgba(220, 38, 38, 0.10);
  color: #b91c1c;
  border-color: rgba(220, 38, 38, 0.35);
}
.sr-badge-muted {
  background-color: var(--sr-card-alt);
  color: var(--sr-muted);
  border-color: var(--sr-border);
}
.sr-dialog-card {
  background-color: var(--sr-card) !important;
  border: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
  border-radius: 14px !important;
}
.sr-table .q-table__card,
.sr-table.q-table__card {
  background-color: var(--sr-card-alt) !important;
  color: var(--sr-text) !important;
  border: 1px solid var(--sr-border) !important;
  box-shadow: none !important;
  border-radius: 10px !important;
}
.sr-table thead th {
  color: var(--sr-muted) !important;
  border-bottom-color: var(--sr-border) !important;
  font-weight: 700 !important;
}
.sr-table tbody td {
  color: var(--sr-text) !important;
  border-bottom-color: var(--sr-border) !important;
}
.q-menu {
  background-color: var(--sr-card) !important;
  color: var(--sr-text) !important;
  border: 1px solid var(--sr-border) !important;
}
.q-page {
  display: flex !important;
  flex-direction: column !important;
}
.nicegui-content {
  padding: 0 !important;
  gap: 0 !important;
  flex: 1 1 auto;
  display: flex;
  flex-direction: column;
  min-height: 0;
}
.sr-toggle-wrap {
  background-color: var(--sr-card-alt) !important;
  border: 1px solid var(--sr-border) !important;
  border-radius: 10px !important;
  padding: 4px !important;
}
.sr-toggle-wrap .q-btn-toggle .q-btn {
  color: var(--sr-text) !important;
  border-radius: 7px !important;
}
.sr-toggle-wrap .q-btn-toggle .q-btn[aria-pressed="true"] {
  color: #ffffff !important;
}
"""
    )
    return "\n".join(bloques)


def inyectar_estilos_base() -> None:
    """Inyecta en el `<head>` los tokens CSS `--sr-*` y estilos base de las 4 paletas."""
    from nicegui import ui

    ui.add_head_html(f"<style id='sr-theme-styles'>\n{_generar_css_temas()}\n</style>")


def _ruta_entorno_local(config_dir: Optional[Path] = None) -> Path:
    base = Path(config_dir) if config_dir is not None else DIR_CONFIG
    return base / "entorno.local.json"


def cargar_preferencia_local(
    clave: str,
    default: Any = None,
    config_dir: Optional[Path] = None,
) -> Any:
    """
    Lee una preferencia local desde `app/config/entorno.local.json`.
    Tolera archivo inexistente, JSON inválido o errores de I/O retornando `default`.
    """
    ruta = _ruta_entorno_local(config_dir)
    if not ruta.exists():
        return default
    try:
        data = json.loads(ruta.read_text(encoding="utf-8"))
        if isinstance(data, dict) and clave in data:
            return data[clave]
    except Exception:
        return default
    return default


def guardar_preferencia_local(
    clave: str,
    valor: Any,
    config_dir: Optional[Path] = None,
) -> bool:
    """
    Persiste `clave: valor` en `app/config/entorno.local.json` preservando el resto
    de las claves existentes. Tolera errores de I/O sin romper la GUI.
    """
    ruta = _ruta_entorno_local(config_dir)
    try:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        data: Dict[str, Any] = {}
        if ruta.exists():
            try:
                raw = json.loads(ruta.read_text(encoding="utf-8"))
                if isinstance(raw, dict):
                    data = raw
            except Exception:
                data = {}
        data[clave] = valor
        ruta.write_text(
            json.dumps(data, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
        return True
    except Exception:
        return False


def obtener_tema_inicial(config_dir: Optional[Path] = None) -> str:
    """Obtiene el tema persistido en `entorno.local.json` con fallback a `carbon_emerald`."""
    valor = cargar_preferencia_local("GUI_THEME", DEFAULT_THEME_KEY, config_dir=config_dir)
    if isinstance(valor, str) and valor in THEMES:
        return valor
    return DEFAULT_THEME_KEY


def obtener_tema(theme_key: str) -> Dict[str, Any]:
    """Devuelve la especificación de un tema (con fallback al tema default)."""
    return THEMES.get(theme_key, THEMES[DEFAULT_THEME_KEY])


def aplicar_tema(theme_key: str, dark_mode_ctrl: Any = None) -> Dict[str, Any]:
    """
    Aplica en vivo el tema indicado:
    1. Actualiza la clase `theme-<key>` en `<body>`.
    2. Actualiza la paleta Quasar (`ui.colors(...)`).
    3. Sincroniza `ui.dark_mode()` (`enable()` / `disable()`).
    """
    from nicegui import ui

    spec = obtener_tema(theme_key)
    key_eff = spec["key"]

    todas_clases = " ".join(f"theme-{k}" for k in THEMES)
    ui.query("body").classes(remove=todas_clases, add=f"theme-{key_eff}")
    ui.colors(**spec["quasar"])

    if dark_mode_ctrl is not None:
        if spec["is_dark"]:
            dark_mode_ctrl.enable()
        else:
            dark_mode_ctrl.disable()

    return spec
