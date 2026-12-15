# DEC-009 — Ingesta Modal Drag & Drop, Flujo Estándar de 3 Bloques y Fix Win32 Explorer Foreground

- **Estado:** Aceptada
- **Fecha:** 2026-12-15
- **Alcance:** `app/src/sr_backoffice/gui/components/` (`fs_actions.py`, `upload_modal.py`, `module_flow.py`, `console.py`, `header.py`) y `app/src/sr_backoffice/gui/tabs/`

## 1. Contexto

Hasta `v0.2.0`, la interfaz gráfica NiceGUI ofrecía botones para abrir carpetas en el Explorador del SO (`1_Entrada/` y `2_Resultados/`), obligando al usuario a copiar manualmente los archivos, recordar las convenciones exactas de nombrado (`ERP_Compras_AAAA-MM`, `2026_11-erp-galicia`, `Lista_<lote>`) y volver al Explorador para abrir el último reporte generado. Adicionalmente, en Windows 10/11 la invocación simple de `explorer.exe` frecuentemente quedaba detrás de la ventana activa parpadeando en la barra de tareas.

## 2. Decisión

Se adopta el contrato de ingesta y flujo operativo `U2` (`v0.2.1`):

1. **Modal Drag & Drop con prefijo protegido (`gui/components/upload_modal.py`):**
   - Toda carga asistida de archivos desde la GUI usa `abrir_modal_carga(...)` sobre `ui.upload` (NiceGUI 3.16+ `UploadEventArguments.file` / `await e.file.read()`, con fallback defensivo).
   - Cuando un insumo requiere un prefijo esperado por el motor (`prefijo_fijo`), dicho prefijo se muestra como badge read-only inmutable. El usuario solo puede añadir un `Comentario adicional` opcional sanitizado a `[A-Za-z0-9_-]`:
     - Sin comentario: `<prefijo_fijo>.<ext>`
     - Con comentario: `<prefijo_fijo>_<comentario_adicional>.<ext>`
   - En cargas libres/múltiples (`prefijo_fijo=None`, ej. PDFs de Proveedores o archivos ZPL), se conserva el nombre original limpio (bloqueando path traversal `../`).
   - **Política de duplicados:** checkbox `Reemplazar si existe` tildado por defecto (`reemplazar=True`); si se destilda y existe colisión, se agrega sufijo secuencial `_2`, `_3`, ... antes de la extensión.
2. **Estructura estándar de 3 Bloques (`gui/components/module_flow.py`):**
   - **Bloque 1 (`render_bloque_entradas`):** checklist vivo con contador `X/Y requeridos cargados`, estado `✅ Cargado` / `⚠️ Falta` / `⚪ Opcional` y botones `+ Cargar` / `↻ Reemplazar` + acceso rápido a carpeta.
   - **Bloque 2:** controles de parámetros y botón de ejecución del módulo.
   - **Bloque 3 (`render_bloque_resultados`):** lista `@ui.refreshable` con los últimos 5 archivos de `2_Resultados/` (excluyendo `~$*` y `.gitkeep`), botones `Abrir` y `📁`, y auto-refresco mediante el hook `on_task_complete` en `console.py`.
   - Aplicado de forma completa en los 5 módulos `Subdiarios IVA`, `Proveedores`, `Analytics E-Com`, `Precios Web` y `Etiquetas ZPL`, e integración ligera (`+ Cargar insumos` + `Resultados Recientes`) en `Bancos` y `Conciliaciones MP` (reservando su refactor profundo para Paso 8 `F1` / `F3`).
3. **Fix real Win32 Explorer Foreground (`gui/components/fs_actions.py`):**
   - Al abrir carpetas en Windows, se enumeran las ventanas visibles `CabinetWClass` previas, se lanza `explorer.exe <ruta>` y un hilo daemon no bloqueante (puro `ctypes`) detecta la nueva ventana (o reutilizada por título) y la trae al frente con `AttachThreadInput` + `ShowWindow` + pulso `SetWindowPos(HWND_TOPMOST → HWND_NOTOPMOST)` + `BringWindowToTop` + `SetForegroundWindow`.
4. **Preparación para `v0.2.2` (Mapeador de Columnas):**
   - Al centralizar toda la ingesta en `upload_modal.py` y desacoplar las funciones puras (`construir_nombre_destino`, `guardar_bytes_ingesta`), en `v0.2.2` se podrá enchufar un paso previo opcional de inspección y mapeo de columnas sin modificar las 7 pestañas.

## 3. Alternativas Consideradas

- **Renombrado libre del nombre completo en el modal:** descartado porque permitiría al usuario borrar el prefijo o el período que esperan los buscadores automáticos de cada motor.
- **Abrir un diálogo nativo `tkinter.filedialog`:** descartado porque bloquea el event loop de NiceGUI y rompe el modo navegador/headless.
- **Reestructurar por completo `tab_bancos.py` y `tab_mp.py` en `v0.2.1`:** descartado para evitar retrabajo antes de las fases funcionales `F1` y `F3`.

## 4. Consecuencias

- **Beneficios:** el usuario opera el ciclo completo *Cargar → Ejecutar → Abrir resultado* sin salir de la aplicación, con nombres consistentes y sin pérdida de foco del Explorador en Windows.
- **Trade-offs:** las pestañas de `Bancos` y `Conciliaciones MP` mantienen por ahora una integración ligera de carga rápida hasta su refactor dedicado.
- **Reglas a futuro:** todo nuevo insumo de GUI debe integrarse vía `render_bloque_entradas` / `abrir_modal_carga` y testearse aislado en `tmp_path`.

## 5. Evidencia en Código

- `app/src/sr_backoffice/gui/components/fs_actions.py`
- `app/src/sr_backoffice/gui/components/upload_modal.py`
- `app/src/sr_backoffice/gui/components/module_flow.py`
- `app/src/sr_backoffice/gui/components/console.py`
- `app/src/sr_backoffice/gui/tabs/tab_{subdiarios,proveedores,analytics,precios_web,etiquetas_zpl,bancos,mp}.py`
- `app/tests/test_gui_ingesta.py`
