# DEC-008 — Rediseño Visual NiceGUI, Sistema de Temas y Ergonomía Operativa (`v0.2.0`)

- **Estado:** Aceptada
- **Fecha:** 2026-12-14
- **Alcance:** Capa `app/src/sr_backoffice/gui/` (`theme.py`, `state.py`, `app.py`, `components/`, `tabs/`) y assets públicos (`docs/assets/`)

## 1. Contexto

Tras consolidar la modularización funcional en `v0.1.0` (`DEC-003` a `DEC-007`), la interfaz gráfica NiceGUI presentaba cuatro fricciones ergonómicas recurrentes:
1. La barra horizontal superior con 8 pestañas competía visualmente con los sub-tabs internos (`Subdiarios IVA`, `Analytics E-Com`) y comprimía el espacio útil al convivir con una consola lateral fija del 42% del ancho.
2. Los 7 accesos directos a carpetas al pie de la consola estaban hardcodeados en `console.py` (incluyendo carpetas no relevantes al módulo activo) en lugar de responder al contexto de cada vista.
3. Los estilos dependían de clases Tailwind oscuras fijas (`bg-slate-900`, `text-slate-100`, `props("dark")`), impidiendo alternar paletas o soportar un modo claro legible.
4. El período global inicializaba en el mes en curso, aunque la operación administrativa habitual trabaja principalmente sobre el cierre del **mes anterior**, y no existía una señal inequívoca del estado de `TaskRunner` en la cabecera.

## 2. Decisión

Se adopta un rediseño visual integral (`U1` + `U1.1` + `U1.2` → `v0.2.0`) sin alterar los contratos públicos de `gui/app.py`, `gui/gui_app.py`, `TAB_BUILDERS`, `TaskRunner` ni `services/registry.py`:

1. **Sidebar Izquierda Customizable y Refreshable en Vivo (`D1`, `U1.2`):** `ui.left_drawer` ocupando el **100% del alto hasta el borde inferior** de la ventana, renderizada con `@ui.refreshable` y configurable en vivo entre **Por categorías** (default genérico editable: *Finanzas & Fiscal*, *E-Commerce*, *Operaciones*) u **Orden personalizado** (`orden_gui`), más visibilidad toggleable de IDs `01..07` (ocultos por defecto) y acceso global `📂 Abrir datos/` al pie. Respeta `listar_modulos(orden="gui", solo_habilitados=True)` y la carga dinámica tolerante a clones parciales.
2. **Consola de Ejecución Plegable dentro del Workspace (`D2`, `U1.1`):** anclada al pie del área principal (`sticky bottom-0`, sin `ui.footer` global para no cortar la sidebar), **colapsada por defecto** al abrir la app, con barra `ui.linear_progress` indeterminada, resumen de última línea (`mini_status`), botones `Limpiar` y `Colapsar / Expandir`, y **auto-expansión** al iniciar cualquier tarea vía `TaskRunner`.
3. **Design System, 4 Paletas y Persistencia Local (`D3`, `U1.1`, `U1.2`):** Centralización en `gui/theme.py` (CSS Custom Properties `--sr-*`, clases `theme-<key>` y `ui.dark_mode()`) y `gui/components/ui_kit.py` (`page_header`, `section_card`, `status_badge`, `empty_state`). Preferencias UI persistidas localmente en `app/config/entorno.local.json` (`GUI_THEME`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS`, `GUI_SIDEBAR_CATEGORIAS`, ignorado por Git) con fallback seguro:
   - `carbon_emerald` (Dark — Default)
   - `obsidian_indigo` (Dark)
   - `slate_violet` (Dark)
   - `daylight_slate` (Light)
4. **Cabecera de 3 Zonas, Período Mes Anterior y Contexto por Módulo (`D4`–`D5`, `U1.1`):**
   - Layout en 3 zonas balanceadas: izquierda (branding + 2 badges separados `v0.2.0` y `ERP: <nombre>`), **centro** (selector compacto de Período `◀ MM | AAAA ▶` inicializado en el **mes anterior al actual** vía `calcular_periodo_mes_anterior()`), derecha (pill inequívoca `Sin tareas en curso` → `Ejecutando: <tarea>` → `Última: <tarea> · OK/AVISO/ERROR · X.Xs` sin doble fecha + menú `🎨 Tema`).
   - Accesos genéricos a carpetas en `page_header()` de las 8 vistas + subcarpetas específicas dentro de cada módulo, abriendo el Explorador de Windows en **primer plano** (`AllowSetForegroundWindow` en `fs_actions.py`).
5. **Configuración Compacta Master–Detail (`U1.1`, `U1.2`):** `tab_config.py` reestructurada en 4 secciones ordenadas (*1. Preferencias de Interfaz*, *2. Menú Lateral y Categorías*, *3. Módulos y Carpetas*, *4. Rutas y Entorno Local*) con **panel inspector derecho cerrado por defecto** y `ui.splitter` redimensionable al abrir una sección, incluyendo edición segura de overrides locales en `entorno.local.json` (bloqueada si `TaskRunner.is_running`).
6. **Assets Públicos Sanitizados (`D6`):** Capturas HD Dark Mode (`Carbon Emerald`) y GIF de ejecución en vivo en `docs/assets/` generados en modo DEMO limpio (`SR_NEGOCIO_FILE=app/config/negocio.json`, `SR_DATA_DIR` temporal, `0` leaks).

## 3. Alternativas Consideradas

- **Mantener barra horizontal superior + consola lateral:** descartado porque restringe el ancho útil en pantallas 1366×768/1440×900 y duplica niveles de pestañas en módulos con sub-tabs.
- **Usar únicamente temas Quasar sin variables CSS `--sr-*`:** descartado porque dificultaba mantener jerarquía consistente entre fondo base, superficie, tarjetas, bordes, badges semánticos y consola en las 4 paletas (especialmente en `Daylight Slate`).

## 4. Consecuencias

- **Beneficios:** 100% del ancho central para las vistas operativas, contraste verificado en Dark y Light Mode, eliminación de `props("dark")` hardcodeados en inputs/tablas/diálogos, y trazabilidad visual inmediata del estado de `TaskRunner`.
- **Reglas a futuro:** toda nueva pestaña o diálogo en `gui/` debe construirse sobre `gui/components/ui_kit.py` y las clases `--sr-*` de `gui/theme.py`, sin hardcodear `bg-slate-900` ni `props("dark")` en controles interactivos.

## 5. Evidencia en Código

- `app/src/sr_backoffice/gui/theme.py`
- `app/src/sr_backoffice/gui/components/ui_kit.py`
- `app/src/sr_backoffice/gui/state.py`
- `app/src/sr_backoffice/gui/app.py`
- `app/src/sr_backoffice/gui/components/header.py`
- `app/src/sr_backoffice/gui/components/console.py`
- `app/src/sr_backoffice/gui/components/config_dialogs.py`
- `app/src/sr_backoffice/gui/tabs/tab_*.py`
- `app/tests/test_gui_check.py`
- `docs/assets/`
