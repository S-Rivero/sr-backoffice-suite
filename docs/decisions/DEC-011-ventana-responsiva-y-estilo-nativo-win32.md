# DEC-011 — Ventana Responsiva `1366×768`, Densidad UI y Estilo Nativo Win32 + Ícono `SR`

- **Estado:** Aceptada
- **Fecha:** 2026-12-16
- **Alcance:** `app/src/sr_backoffice/gui/` (`assets/sr_icon.ico`, `components/window_win32.py`, `app.py`, `theme.py`, `state.py`, `tabs/tab_config.py`), `app/pyproject.toml`, `app/tests/test_gui_check.py`

## 1. Contexto

Hasta `v0.2.3`, la ventana nativa de **SR BackOffice Suite** (PyWebView vía NiceGUI) arrancaba con tamaño fijo `(1440, 900)`, sin adaptación a notebooks corporativos con resolución `1366×768`, manteniendo la barra de título nativa de Windows en estilo claro por defecto y mostrando el ícono genérico de Python/PyWebView.

En pantallas de `1366×768`, una ventana fija de `1440×900` excede el viewport físico, obliga a maximizar manualmente en cada inicio y comprime excesivamente el área útil cuando los paddings y tipografía están pensados únicamente para `1920×1080`.

## 2. Decisión

Se implementa soporte responsivo integral y estilizado nativo Win32 (`v0.2.4` / `F0.3`):

1. **Ícono oficial empaquetado (`gui/assets/sr_icon.ico`):**
   - Ícono multi-resolución (`16, 32, 48, 64, 256 px`) con diseño esmeralda redondeado y siglas `SR`, empaquetado mediante `[tool.setuptools.package-data]` (`"sr_backoffice.gui" = ["assets/*.ico"]`) en `app/pyproject.toml`.
   - Pasado como `favicon` en `ui.run(...)` y aplicado a la ventana nativa mediante `WM_SETICON` (`ICON_SMALL` + `ICON_BIG`).
2. **Helper Win32 puro `ctypes` (`gui/components/window_win32.py`, no-op fuera de Windows):**
   - `obtener_resolucion_pantalla_win32()` consulta `GetSystemMetrics(0/1)` con fallback seguro `(1920, 1080)`.
   - `calcular_geometria_inicial(ancho, alto)` activa arranque maximizado (`app.native.window_args["maximized"] = True`) cuando `ancho <= 1440` o `alto <= 900` (ej. `1366×768`), y conserva arranque normal en `(1440, 900)` para monitores grandes (`> 1440×900`).
   - `hex_a_colorref()` convierte `#RRGGBB` a `COLORREF` Win32 (`0x00BBGGRR`).
   - `aplicar_estilo_ventana_win32()` ejecuta en un hilo daemon breve no bloqueante:
     - `DWMWA_USE_IMMERSIVE_DARK_MODE` (`20`, fallback `19`) sincronizado con `is_dark` del tema activo.
     - `DWMWA_CAPTION_COLOR` (`35`, Windows 11) con el color de cabecera `--sr-surface` del tema activo.
     - `WM_SETICON` con `sr_icon.ico`.
3. **CSS Responsivo y Densidad de Interfaz (`gui/theme.py`, `gui/state.py`, `gui/tabs/tab_config.py`):**
   - Media queries `@media (max-width: 1400px), (max-height: 820px)` que ajustan automáticamente tipografía base, paddings de tarjetas/workspace y ancho de sidebar en notebooks `1366×768`.
   - Nueva preferencia de usuario `GUI_DENSITY` (`"normal"` | `"compact"`, default `"normal"`) persistida en `user_prefs.json` (respetando `DEC-010`), clase CSS `body.sr-density-compact`, helpers `cargar_densidad_usuario()`, `guardar_densidad_usuario()`, `aplicar_densidad()`, y selector **Densidad de Interfaz** (`Normal` / `Compacta`) en `1. 🎨 Preferencias de Interfaz` de `Configuración & Rutas`.
   - Sincronización en vivo de la barra nativa Win32 al cambiar de tema en `aplicar_tema()`.

## 3. Alternativas Consideradas

- **Dependencia externa `pywin32` / `pywinstyles`:** descartada para evitar sumar dependencias nativas binarias pesadas; el subconjunto requerido (`GetSystemMetrics`, `FindWindowW`, `DwmSetWindowAttribute`, `LoadImageW`, `SendMessageW`) se cubre limpiamente con `ctypes` de la librería estándar y degradación silenciosa fuera de Windows.
- **Frameless window (`frameless=True`) con barra de título HTML custom:** descartada por pérdida de comportamientos nativos de Windows (Aero Snap, arrastrar entre monitores, menú de sistema y accesibilidad estándar).

## 4. Consecuencias

- **Beneficios:** experiencia inmediata a pantalla completa en notebooks `1366×768` sin desbordes, coherencia visual Dark/Light entre la barra nativa de Windows y las 4 paletas de la app, identidad visual propia (`sr_icon.ico`) y control manual de densidad persistido por usuario sin dependencias nuevas.
- **Trade-offs:** `DWMWA_CAPTION_COLOR` (`35`) requiere Windows 11; en Windows 10 aplica automáticamente `DWMWA_USE_IMMERSIVE_DARK_MODE` (`20`/`19`) y el ícono `WM_SETICON` sin error.
- **Reglas a futuro:** toda lógica Win32 de ventana debe permanecer encapsulada en `gui/components/window_win32.py` con no-op fuera de `win32` y funciones puras testeables (`calcular_geometria_inicial`, `hex_a_colorref`).

## 5. Evidencia en Código

- `app/src/sr_backoffice/gui/assets/sr_icon.ico`
- `app/src/sr_backoffice/gui/components/window_win32.py`
- `app/src/sr_backoffice/gui/app.py`
- `app/src/sr_backoffice/gui/theme.py`
- `app/src/sr_backoffice/gui/state.py`
- `app/src/sr_backoffice/gui/tabs/tab_config.py`
- `app/pyproject.toml`
- `app/tests/test_gui_check.py`
