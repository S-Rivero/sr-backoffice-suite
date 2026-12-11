# DEC-008 — Rediseño Visual NiceGUI, Sistema de Temas y Ergonomía Operativa (`v0.2.0`)

- **Estado:** Aceptada
- **Fecha:** 2026-12-11
- **Alcance:** Capa `app/src/sr_backoffice/gui/` (`theme.py`, `state.py`, `app.py`, `components/`, `tabs/`) y assets públicos (`docs/assets/`)

## 1. Contexto

Tras consolidar la modularización funcional en `v0.1.0` (`DEC-003` a `DEC-007`), la interfaz gráfica NiceGUI presentaba cuatro fricciones ergonómicas recurrentes:
1. La barra horizontal superior con 8 pestañas competía visualmente con los sub-tabs internos (`Subdiarios IVA`, `Analytics E-Com`) y comprimía el espacio útil al convivir con una consola lateral fija del 42% del ancho.
2. Los 7 accesos directos a carpetas al pie de la consola estaban hardcodeados en `console.py` (incluyendo carpetas no relevantes al módulo activo) en lugar de responder al contexto de cada vista.
3. Los estilos dependían de clases Tailwind oscuras fijas (`bg-slate-900`, `text-slate-100`, `props("dark")`), impidiendo alternar paletas o soportar un modo claro legible.
4. El período global inicializaba en el mes en curso, aunque la operación administrativa habitual trabaja principalmente sobre el cierre del **mes anterior**, y no existía una señal inequívoca del estado de `TaskRunner` en la cabecera.

## 2. Decisión

Se adopta un rediseño visual integral (`U1` → `v0.2.0`) sin alterar los contratos públicos de `gui/app.py`, `gui/gui_app.py`, `TAB_BUILDERS`, `TaskRunner` ni `services/registry.py`:

1. **Navegación por Sidebar Izquierda Agrupada (`D1`):** `ui.left_drawer` colapsable agrupada por dominio (*Finanzas & Fiscal*, *E-Commerce*, *Operaciones*, *Sistema*), respetando `listar_modulos(orden="gui", solo_habilitados=True)` y la carga dinámica tolerante a clones parciales, con 1 acceso global `📂 Abrir datos/` al pie.
2. **Consola de Ejecución en Drawer Inferior Plegable (`D2`):** `ui.footer` colapsable estilo terminal IDE con barra `ui.linear_progress` indeterminada, resumen de última línea (`mini_status`), botón `Limpiar`, botón `Colapsar / Expandir` y **auto-expansión** automática al iniciar cualquier tarea vía `TaskRunner`.
3. **Design System y 4 Paletas en Vivo (`D3`):** Centralización en `gui/theme.py` (CSS Custom Properties `--sr-*` + clases `theme-<key>` + `ui.dark_mode()`) y `gui/components/ui_kit.py` (`page_header`, `section_card`, `status_badge`, `empty_state`). Catálogo oficial de 4 paletas intercambiables en vivo desde `🎨 Tema`:
   - `carbon_emerald` (Dark — Default)
   - `obsidian_indigo` (Dark)
   - `slate_violet` (Dark)
   - `daylight_slate` (Light)
4. **Cabecera Operativa, Período Mes Anterior y Contexto por Módulo (`D4`–`D5`):**
   - Badge de entorno/ERP activo (`<ERP> · v0.2.0`) y pill inequívoca de estado (`Sin tareas en curso` → `Ejecutando: <tarea> (MM/AAAA)` → `Última: <tarea> (MM/AAAA · OK/ERROR · X.Xs)`).
   - Selector de Período compacto con flechas `◀` / `▶` (`desplazar_periodo()`), inicializado por defecto en el **mes anterior al actual** (`calcular_periodo_mes_anterior()`), sincronizado con badges contextuales en cada vista (`Período Global: MM/AAAA`, `Usa rango propio`, `Por lotes`, `Sin período`).
   - Accesos a carpetas contextuales en el `page_header()` de las 8 vistas, eliminando los accesos hardcodeados del pie de la consola.
5. **Assets Públicos Sanitizados (`D6`):** Capturas HD Dark Mode (`Carbon Emerald`) y GIF de ejecución en vivo en `docs/assets/` generados en modo DEMO limpio (`SR_NEGOCIO_FILE=app/config/negocio.json`, `SR_DATA_DIR` temporal, `0` leaks).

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
