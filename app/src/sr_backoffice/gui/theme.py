"""
SR BackOffice Suite — Sistema de Diseño, Paletas Cromáticas y Temas en Vivo.

Provee 4 paletas oficiales (3 Dark + 1 Light) con cambio dinámico en vivo
mediante CSS Custom Properties (`--sr-*`), clases en `body` y `ui.dark_mode()`.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Dict, List, Optional

from sr_backoffice.core.paths import DIR_CONFIG

DEFAULT_THEME_KEY = "carbon_emerald"
DEFAULT_THEME = DEFAULT_THEME_KEY

DEFAULT_DENSITY = "normal"
VALID_DENSITIES = ("normal", "compact")

DEFAULT_SIDEBAR_MODE = "categorias"
VALID_SIDEBAR_MODES = ("categorias", "personalizado")

DEFAULT_SIDEBAR_CATEGORIAS_ORDEN: List[str] = [
    "Finanzas & Fiscal",
    "E-Commerce",
    "Operaciones",
]

DEFAULT_SIDEBAR_ASIGNACION: Dict[str, str] = {
    "conciliacion_bancaria": "Finanzas & Fiscal",
    "subdiarios_iva": "Finanzas & Fiscal",
    "facturas_proveedores": "Finanzas & Fiscal",
    "analytics_ecommerce": "E-Commerce",
    "conciliaciones_mp": "E-Commerce",
    "nivelacion_precios": "E-Commerce",
    "etiquetas_zpl": "Operaciones",
}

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
html {
  scrollbar-gutter: stable;
}
body {
  background-color: var(--sr-bg) !important;
  color: var(--sr-text) !important;
  font-family: 'Inter', 'Segoe UI', Roboto, system-ui, sans-serif;
  transition: background-color 0.2s ease, color 0.2s ease;
  scrollbar-gutter: stable;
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
.sr-config-row {
  width: 100%;
  border-radius: 12px !important;
  background-color: var(--sr-card) !important;
  border: 1px solid var(--sr-border) !important;
  color: var(--sr-text) !important;
  transition: background-color 0.15s ease, border-color 0.15s ease, box-shadow 0.15s ease;
  cursor: pointer;
}
.sr-config-row:hover {
  background-color: var(--sr-card-alt) !important;
  border-color: var(--sr-primary) !important;
}
.sr-config-row-active {
  background-color: var(--sr-primary-soft) !important;
  border-color: var(--sr-primary) !important;
  box-shadow: 0 0 0 1px var(--sr-primary);
}
.sr-config-master {
  transition: width 0.28s cubic-bezier(0.22, 1, 0.36, 1), min-width 0.28s cubic-bezier(0.22, 1, 0.36, 1);
}
.sr-config-inspector {
  transition:
    width 0.28s cubic-bezier(0.22, 1, 0.36, 1),
    opacity 0.24s ease,
    transform 0.28s cubic-bezier(0.22, 1, 0.36, 1),
    margin-left 0.28s cubic-bezier(0.22, 1, 0.36, 1);
}
.sr-inspector-scroll {
  scrollbar-gutter: stable;
}
.sr-splitter .q-splitter__separator {
  background-color: var(--sr-border) !important;
  width: 4px !important;
  border-radius: 9999px;
  cursor: col-resize;
  transition: background-color 0.15s ease;
}
.sr-splitter .q-splitter__separator:hover {
  background-color: var(--sr-primary) !important;
}
/* Adaptación responsiva automática para notebooks 1366x768 (<= 1400px o <= 820px) */
@media (max-width: 1400px), (max-height: 820px) {
  html {
    font-size: 14.5px;
  }
  .sr-header {
    padding-top: 0.35rem !important;
    padding-bottom: 0.35rem !important;
  }
  .sr-drawer {
    width: 235px !important;
    padding: 0.55rem !important;
  }
  .sr-nav-item {
    padding: 0.35rem 0.55rem !important;
  }
  .sr-nav-group-label {
    padding: 0.2rem 0.55rem 0.1rem 0.55rem;
  }
  .sr-workspace {
    padding: 0.85rem !important;
    gap: 0.75rem !important;
  }
  .sr-card {
    border-radius: 12px !important;
  }
  .sr-card-alt {
    border-radius: 10px !important;
  }
}
/* Modo Densidad Compacta manual (GUI_DENSITY = "compact") */
body.sr-density-compact {
  font-size: 13px !important;
}
body.sr-density-compact .sr-header {
  padding-top: 0.25rem !important;
  padding-bottom: 0.25rem !important;
}
body.sr-density-compact .sr-drawer {
  width: 225px !important;
  padding: 0.5rem !important;
}
body.sr-density-compact .sr-nav-item {
  padding: 0.28rem 0.5rem !important;
  border-radius: 8px !important;
}
body.sr-density-compact .sr-nav-group-label {
  font-size: 0.63rem;
  padding: 0.18rem 0.5rem 0.08rem 0.5rem;
}
body.sr-density-compact .sr-workspace {
  padding: 0.7rem !important;
  gap: 0.65rem !important;
}
body.sr-density-compact .sr-card {
  padding: 0.75rem !important;
  border-radius: 10px !important;
}
body.sr-density-compact .sr-card-alt {
  padding: 0.6rem 0.75rem !important;
  border-radius: 9px !important;
}
body.sr-density-compact .sr-badge {
  font-size: 0.68rem;
  padding: 0.18rem 0.5rem;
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


def get_user_prefs_path(config_dir: Optional[Path] = None) -> Path:
    """
    Resuelve la ruta del archivo de preferencias de usuario (`user_prefs.json`):
    1. Si `config_dir` se pasa explícitamente (tests): `config_dir / "user_prefs.json"`.
    2. Si `SR_USER_PREFS_FILE` está definido: `Path(os.environ["SR_USER_PREFS_FILE"])`.
    3. Si `LOCALAPPDATA` está definido: `%LOCALAPPDATA%/sr-backoffice-suite/user_prefs.json`.
    4. Fallback multiplataforma: `DIR_CONFIG / "user_prefs.local.json"`.
    """
    if config_dir is not None:
        return Path(config_dir) / "user_prefs.json"

    env_override = os.environ.get("SR_USER_PREFS_FILE", "").strip()
    if env_override:
        return Path(env_override)

    local_appdata = os.environ.get("LOCALAPPDATA", "").strip()
    if local_appdata:
        return Path(local_appdata) / "sr-backoffice-suite" / "user_prefs.json"

    return DIR_CONFIG / "user_prefs.local.json"


def _migrar_gui_prefs_desde_entorno_local(config_dir: Optional[Path] = None) -> bool:
    """
    Migración automática one-shot: si `user_prefs.json` aún no existe pero hay claves
    `GUI_*` en `entorno.local.json`, las copia a `user_prefs.json` y las limpia de
    `entorno.local.json` preservando el resto de las claves de proyecto.
    """
    ruta_prefs = get_user_prefs_path(config_dir)
    if ruta_prefs.exists():
        return False

    ruta_entorno = _ruta_entorno_local(config_dir)
    if not ruta_entorno.exists():
        return False

    try:
        raw = json.loads(ruta_entorno.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            return False

        gui_prefs = {
            k: v for k, v in raw.items() if isinstance(k, str) and k.startswith("GUI_")
        }
        if not gui_prefs:
            return False

        ruta_prefs.parent.mkdir(parents=True, exist_ok=True)
        ruta_prefs.write_text(
            json.dumps(gui_prefs, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )

        entorno_limpio = {
            k: v for k, v in raw.items() if not (isinstance(k, str) and k.startswith("GUI_"))
        }
        ruta_entorno.write_text(
            json.dumps(entorno_limpio, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
        return True
    except Exception:
        return False


def _leer_user_prefs(config_dir: Optional[Path] = None) -> Dict[str, Any]:
    _migrar_gui_prefs_desde_entorno_local(config_dir=config_dir)
    ruta = get_user_prefs_path(config_dir)
    if not ruta.exists():
        return {}
    try:
        raw = json.loads(ruta.read_text(encoding="utf-8"))
        return raw if isinstance(raw, dict) else {}
    except Exception:
        return {}


def cargar_preferencia_local(
    clave: str,
    default: Any = None,
    config_dir: Optional[Path] = None,
) -> Any:
    """
    Lee una preferencia de usuario desde `user_prefs.json` (con migración one-shot
    desde `entorno.local.json` si aplica). Tolera errores de I/O retornando `default`.
    """
    data = _leer_user_prefs(config_dir=config_dir)
    if clave in data:
        return data[clave]
    return default


def guardar_preferencia_local(
    clave: str,
    valor: Any,
    config_dir: Optional[Path] = None,
) -> bool:
    """
    Persiste `clave: valor` en `user_prefs.json` preservando el resto de las
    preferencias del usuario. Tolera errores de I/O sin romper la GUI.
    """
    _migrar_gui_prefs_desde_entorno_local(config_dir=config_dir)
    ruta = get_user_prefs_path(config_dir)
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


def _normalizar_bool_pref(valor: Any, default: bool = False) -> bool:
    if isinstance(valor, bool):
        return valor
    if isinstance(valor, (int, float)):
        return bool(valor)
    if isinstance(valor, str):
        v = valor.strip().lower()
        if v in ("1", "true", "yes", "si", "sí", "on"):
            return True
        if v in ("0", "false", "no", "off", ""):
            return False
    return default


def _sanear_orden_categorias(orden_raw: Any) -> List[str]:
    if not isinstance(orden_raw, list):
        return list(DEFAULT_SIDEBAR_CATEGORIAS_ORDEN)
    vistos: set[str] = set()
    limpio: List[str] = []
    for item in orden_raw:
        if not isinstance(item, str):
            continue
        nombre = item.strip()
        if not nombre:
            continue
        clave = nombre.casefold()
        if clave in vistos:
            continue
        vistos.add(clave)
        limpio.append(nombre)
    return limpio or list(DEFAULT_SIDEBAR_CATEGORIAS_ORDEN)


def _sanear_asignacion_categorias(asig_raw: Any) -> Dict[str, str]:
    if not isinstance(asig_raw, dict):
        return dict(DEFAULT_SIDEBAR_ASIGNACION)
    limpio: Dict[str, str] = {}
    for k, v in asig_raw.items():
        if not isinstance(k, str) or not isinstance(v, str):
            continue
        slug = k.strip()
        cat = v.strip()
        if slug and cat:
            limpio[slug] = cat
    return limpio


def _sanear_orden_modulos(orden_raw: Any) -> Dict[str, int]:
    if not isinstance(orden_raw, dict):
        return {}
    limpio: Dict[str, int] = {}
    for k, v in orden_raw.items():
        if not isinstance(k, str) or isinstance(v, bool):
            continue
        slug = k.strip()
        if not slug:
            continue
        try:
            pos = int(v)
        except (TypeError, ValueError):
            continue
        if pos >= 1:
            limpio[slug] = pos
    return limpio


def calcular_nuevo_orden_modulos_usuario(
    modulos_base: List[Dict[str, Any]],
    slug_mover: str,
    nuevo_orden: int,
    orden_actual: Optional[Dict[str, int]] = None,
) -> Dict[str, int]:
    """
    Reordena `slug_mover` a la posición visual `1..N` (insert & shift) devolviendo
    un mapa `{slug: orden_int}` listo para persistir en `GUI_MODULOS_ORDEN` sin tocar `modulos.json`.
    """
    mapa_actual = _sanear_orden_modulos(orden_actual) if orden_actual else {}
    ordenados = sorted(
        modulos_base,
        key=lambda m: (
            mapa_actual.get(m["slug"], int(m.get("orden_gui", 999))),
            int(m.get("orden_gui", 999)),
            int(m.get("id_num", 999)),
        ),
    )
    slugs = [m["slug"] for m in ordenados]
    if slug_mover not in slugs:
        return {s: idx for idx, s in enumerate(slugs, start=1)}

    slugs.remove(slug_mover)
    idx_dest = max(0, min(int(nuevo_orden) - 1, len(slugs)))
    slugs.insert(idx_dest, slug_mover)
    return {s: idx for idx, s in enumerate(slugs, start=1)}


def cargar_config_sidebar(config_dir: Optional[Path] = None) -> Dict[str, Any]:
    """
    Carga y sanea la configuración de la sidebar desde `user_prefs.json`:
    - `mode`: `"categorias"` | `"personalizado"` (default: `"categorias"`)
    - `show_ids`: bool (default: `False`)
    - `orden`: lista ordenada de categorías visibles
    - `asignacion`: mapa `{slug: categoria}`
    - `modulos_orden`: mapa opcional `{slug: orden_int}` personal del usuario
    """
    mode_raw = cargar_preferencia_local(
        "GUI_SIDEBAR_MODE", DEFAULT_SIDEBAR_MODE, config_dir=config_dir
    )
    mode_eff = (
        mode_raw.strip().lower()
        if isinstance(mode_raw, str) and mode_raw.strip().lower() in VALID_SIDEBAR_MODES
        else DEFAULT_SIDEBAR_MODE
    )

    show_ids = _normalizar_bool_pref(
        cargar_preferencia_local("GUI_SIDEBAR_SHOW_IDS", False, config_dir=config_dir),
        default=False,
    )

    cats_raw = cargar_preferencia_local(
        "GUI_SIDEBAR_CATEGORIAS", None, config_dir=config_dir
    )
    if isinstance(cats_raw, dict):
        orden_eff = _sanear_orden_categorias(cats_raw.get("orden"))
        asig_eff = _sanear_asignacion_categorias(cats_raw.get("asignacion"))
    else:
        orden_eff = list(DEFAULT_SIDEBAR_CATEGORIAS_ORDEN)
        asig_eff = dict(DEFAULT_SIDEBAR_ASIGNACION)

    modulos_orden_eff = _sanear_orden_modulos(
        cargar_preferencia_local("GUI_MODULOS_ORDEN", None, config_dir=config_dir)
    )

    return {
        "mode": mode_eff,
        "show_ids": show_ids,
        "orden": orden_eff,
        "asignacion": asig_eff,
        "modulos_orden": modulos_orden_eff,
    }


def guardar_config_sidebar(
    mode: Optional[str] = None,
    show_ids: Optional[bool] = None,
    orden: Optional[List[str]] = None,
    asignacion: Optional[Dict[str, str]] = None,
    modulos_orden: Optional[Dict[str, int]] = None,
    config_dir: Optional[Path] = None,
) -> bool:
    """
    Persiste la configuración de la sidebar en `user_prefs.json` preservando el
    resto de las preferencias del usuario (como `GUI_THEME`).
    """
    _migrar_gui_prefs_desde_entorno_local(config_dir=config_dir)
    ruta = get_user_prefs_path(config_dir)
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

        if mode is not None:
            m = str(mode).strip().lower()
            data["GUI_SIDEBAR_MODE"] = (
                m if m in VALID_SIDEBAR_MODES else DEFAULT_SIDEBAR_MODE
            )

        if show_ids is not None:
            data["GUI_SIDEBAR_SHOW_IDS"] = bool(show_ids)

        if orden is not None or asignacion is not None:
            actual = cargar_config_sidebar(config_dir=config_dir)
            orden_eff = (
                _sanear_orden_categorias(orden)
                if orden is not None
                else list(actual["orden"])
            )
            asig_eff = (
                _sanear_asignacion_categorias(asignacion)
                if asignacion is not None
                else dict(actual["asignacion"])
            )
            data["GUI_SIDEBAR_CATEGORIAS"] = {
                "orden": orden_eff,
                "asignacion": asig_eff,
            }

        if modulos_orden is not None:
            saneado = _sanear_orden_modulos(modulos_orden)
            if saneado:
                data["GUI_MODULOS_ORDEN"] = saneado
            else:
                data.pop("GUI_MODULOS_ORDEN", None)

        ruta.write_text(
            json.dumps(data, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
        return True
    except Exception:
        return False


def restaurar_categorias_sidebar(config_dir: Optional[Path] = None) -> bool:
    """
    Elimina `GUI_SIDEBAR_CATEGORIAS` de `user_prefs.json` para restaurar las
    categorías por defecto sin alterar `GUI_THEME` ni otras preferencias del usuario.
    """
    _migrar_gui_prefs_desde_entorno_local(config_dir=config_dir)
    ruta = get_user_prefs_path(config_dir)
    if not ruta.exists():
        return False
    try:
        raw = json.loads(ruta.read_text(encoding="utf-8"))
        if not isinstance(raw, dict) or "GUI_SIDEBAR_CATEGORIAS" not in raw:
            return False
        raw.pop("GUI_SIDEBAR_CATEGORIAS", None)
        ruta.write_text(
            json.dumps(raw, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
        return True
    except Exception:
        return False


def restaurar_orden_modulos_usuario(config_dir: Optional[Path] = None) -> bool:
    """
    Elimina `GUI_MODULOS_ORDEN` de `user_prefs.json` para restaurar el orden visual
    por defecto definido en `modulos.json` sin alterar otras preferencias del usuario.
    """
    _migrar_gui_prefs_desde_entorno_local(config_dir=config_dir)
    ruta = get_user_prefs_path(config_dir)
    if not ruta.exists():
        return False
    try:
        raw = json.loads(ruta.read_text(encoding="utf-8"))
        if not isinstance(raw, dict) or "GUI_MODULOS_ORDEN" not in raw:
            return False
        raw.pop("GUI_MODULOS_ORDEN", None)
        ruta.write_text(
            json.dumps(raw, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )
        return True
    except Exception:
        return False


def cargar_densidad_usuario(config_dir: Optional[Path] = None) -> str:
    """Carga `GUI_DENSITY` (`normal` | `compact`) desde `user_prefs.json` con fallback seguro a `normal`."""
    valor = cargar_preferencia_local("GUI_DENSITY", DEFAULT_DENSITY, config_dir=config_dir)
    if isinstance(valor, str):
        norm = valor.strip().lower()
        if norm in VALID_DENSITIES:
            return norm
    return DEFAULT_DENSITY


def guardar_densidad_usuario(densidad: str, config_dir: Optional[Path] = None) -> bool:
    """Persiste `GUI_DENSITY` (`normal` | `compact`) en `user_prefs.json`."""
    norm = str(densidad or "").strip().lower()
    valor_eff = norm if norm in VALID_DENSITIES else DEFAULT_DENSITY
    return guardar_preferencia_local("GUI_DENSITY", valor_eff, config_dir=config_dir)


def aplicar_densidad(densidad: str) -> str:
    """Aplica en vivo la clase `.sr-density-compact` en `<body>` según la densidad indicada."""
    from nicegui import ui

    norm = str(densidad or "").strip().lower()
    densidad_eff = norm if norm in VALID_DENSITIES else DEFAULT_DENSITY
    if densidad_eff == "compact":
        ui.query("body").classes(add="sr-density-compact")
    else:
        ui.query("body").classes(remove="sr-density-compact")
    return densidad_eff


def obtener_tema_inicial(config_dir: Optional[Path] = None) -> str:
    """Obtiene el tema persistido en `user_prefs.json` con fallback a `carbon_emerald`."""
    valor = cargar_preferencia_local("GUI_THEME", DEFAULT_THEME_KEY, config_dir=config_dir)
    if isinstance(valor, str) and valor in THEMES:
        return valor
    return DEFAULT_THEME_KEY


def obtener_tema(theme_key: str) -> Dict[str, Any]:
    """Devuelve la especificación de un tema (con fallback al tema default)."""
    return THEMES.get(theme_key, THEMES[DEFAULT_THEME_KEY])


def aplicar_tema(
    theme_key: str,
    dark_mode_ctrl: Any = None,
    sync_win32: bool = True,
) -> Dict[str, Any]:
    """
    Aplica en vivo el tema indicado:
    1. Actualiza la clase `theme-<key>` en `<body>`.
    2. Actualiza la paleta Quasar (`ui.colors(...)`).
    3. Sincroniza `ui.dark_mode()` (`enable()` / `disable()`).
    4. Sincroniza la barra de título nativa Win32 (Dark/Light + color de cabecera) cuando aplica.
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

    if sync_win32:
        try:
            from sr_backoffice.gui.components.window_win32 import (
                aplicar_estilo_ventana_win32,
            )

            caption_hex = str(spec["tokens"].get("--sr-surface", spec["bg_swatch"]))
            aplicar_estilo_ventana_win32(
                titulo_ventana="SR BackOffice Suite",
                es_dark=bool(spec["is_dark"]),
                caption_hex=caption_hex,
                timeout_s=0.4,
            )
        except Exception:
            pass

    return spec
