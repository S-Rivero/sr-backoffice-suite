# Changelog

Todos los cambios relevantes de **SR BackOffice Suite** se documentan en este archivo.

El formato está basado en [Keep a Changelog 1.1.0](https://keepachangelog.com/es-ES/1.1.0/) y el proyecto adhiere a [Semantic Versioning 2.0.0](https://semver.org/lang/es/).

---

## [Unreleased]

### Added
- **Carga Masiva con Auto-detección Estructural y Catálogo Externo (`app/config/ingesta_catalogo.json`, `gui/components/ingesta_detectors.py`, `gui/components/upload_modal.py`, `gui/components/module_flow.py`, `gui/tabs/tab_subdiarios.py`, `app/tests/test_ingesta_inteligente.py`):** motor genérico 100% declarativo dirigido por configuración externa (`ingesta_catalogo.json` + `ingesta.d/*.json` + `ingesta_catalogo.local.json`, expandiendo módulos desde `modulos.json`, entidades desde `config_negocio.py` y siglas fiscales desde `comprobantes.py`), clasificador universal por firmas estructurales positivas (`detectar_insumo_universal`) con aviso y confirmación 1-clic ante compatibilidad cross-módulo, modal multi-archivo `abrir_modal_carga_inteligente()` con omisión segura por defecto y rescate manual en línea, conectado en `Subdiarios IVA` mediante el botón `Cargar Muchos Automáticamente` y cubierto por pruebas aisladas en `tmp_path`.
- **Sección 5 de Configuración — Mapeos y Maestros de Equivalencias (`core/config_negocio.py`, `core/comprobantes.py`, `gui/components/maestros_panel.py`, `gui/tabs/tab_config.py`, `app/tests/test_maestros_ui.py`):** editor extensible por módulo (iniciando con *Subdiarios IVA — Comprobantes*: `Siglas ERP → Canónico`, `Códigos ARCA → Canónico` y `Equivalencias de Cruce`) con Modo Lectura limpio por defecto, buscador en vivo, confirmación explícita bloqueada ante tareas activas, restauración puntual a defaults de fábrica (`↺`) y persistencia de diff mínimo en `app/config/negocio.local.json` preservando intactas las demás secciones de negocio.
- **Motor unificado de Conciliación de Subdiarios IVA (`subdiarios_iva/in_insumos.py`, `proc_motor_iva.py`, `out_reporte_iva.py`):** búsqueda recursiva (`rglob`) en subcarpetas anuales con soporte `.xlsx`/`.xls`/`.csv`, 100% aritmética en `Decimal` (`ROUND_HALF_UP`), conversión automática de moneda extranjera (USD) con `Tipo Cambio` de ARCA como fuente de verdad (`[ALERTA USD]`), cruce jerárquico en 3 niveles (evitando confundir Factura con Nota de Crédito `[ALERTA TIPO]` y detectando `[NRO DISTINTO]`), validación separada de percepciones/otros tributos (`[DIF. PERCEPCIONES]` / `[DIF. IVA]` / `[DIF. NETO]` / `[DIF. TOTAL]`), regla de fechas con cruce inter-período en modo Rango (`[ALERTA MES]`) y reportes Excel Opción A (`1_Resumen`, `2_Revisar`, `3_Exactos` en mes individual; `Resumen_Consolidado`, `Alertas_Interperiodo` y solapas `AAAA_MM` en rango) (ver [DEC-013](docs/decisions/DEC-013-motor-unificado-subdiarios-iva-erp-arca.md)).
- **Servicio `subdiarios.compras_rango`, mapeo declarativo de tipos (`core/comprobantes.json`, `core/comprobantes.py`) y suite `app/tests/test_subdiarios_iva.py`:** registro en `services/registry.py` (`conciliar_rango_compras`), bloque simétrico `Otros (Percep/Ret/NoGrav/Exento/Sellos) = Total - Neto - IVA`, mapeo de tipos ARCA ↔ ERP (`17 - Liquidación de Servicios Públicos Clase A`, `99 - Otro Comprobante...`, `63 - Liquidación A` + overrides opcionales `erp.mapeo_tipos_erp`/`mapeo_tipos_arca` en `negocio*.json`) y 8 pruebas aisladas en `tmp_path`.

### Changed
- **Fachadas y GUI de Subdiarios IVA (`proc_compras.py`, `proc_ventas_arca.py`, `gui/state.py`, `gui/scanners.py`, `gui/tabs/tab_subdiarios.py`):** reescritura como fachadas delgadas sobre el motor unificado (preservando `proc_correlatividad_ventas.py` intacto), habilitación del modo Rango `Desde/Hasta` en Compras (quitando `Próximamente en F2`), checklist recursivo unificado vía `in_insumos.py`, prefijo protegido `AAAA_MM` y regeneración limpia de los baselines DEMO de Compras y Ventas.

### Fixed
- **Arranque nativo `pywebview` desde rutas de red UNC (`Iniciar_App.bat`, `gui/app.py`):** al abrir `Iniciar_App.bat` desde una ruta UNC (`\\servidor\...`), `cmd.exe` caía en `C:\Windows`, cuya carpeta `C:\Windows\System` sombreaba el namespace `.NET` `System` de `pythonnet` (`ImportError: cannot import name 'Array' from 'System'`). Se resuelve con defensa en 2 capas sin hardcodear ninguna IP: `pushd "%DIR_SUITE%"` (fallback `%TEMP%` + `popd`) en `Iniciar_App.bat` y `asegurar_cwd_seguro_para_pywebview()` antes de `ui.run(native=True, ...)` en `gui/app.py`.

---

## [0.2.5] - 2026-12-16

Lock distribuido Multi-PC por módulo (`O_CREAT | O_EXCL`) con heartbeat automático, recuperación de locks *stale* y sincronización viva en cabecera (`F0.4`).

### Added
- **Motor de lock distribuido por módulo (`core/process_lock.py`):** `get_locks_dir()` (`datos/99_Sistema_No_Tocar/_locks` con override `locks_dir` para tests), `ModuleFileLock` (creación atómica `os.O_CREAT | os.O_EXCL`, payload JSON `{modulo, tarea, usuario, equipo, pid, inicio, heartbeat}`, hilo daemon de heartbeat cada `5s` y recuperación automática de locks *stale* `> 30s`), `ModuleLockError` y `listar_locks_activos()` (ver [DEC-012](docs/decisions/DEC-012-lock-distribuido-multipc-por-modulo.md)).
- **Suite de pruebas aisladas en `app/tests/test_process_lock.py`:** 8 nuevas pruebas en `tmp_path` cubriendo resolución de directorio, adquisición/liberación y payload JSON, colisión en el mismo módulo, paralelismo permitido entre módulos distintos, heartbeat en vivo, recuperación automática de locks *stale*, integración con `TaskRunner` (`run_sync` / `run_async` + `REMOTE_LOCK_ACTIVE`) y retrocompatibilidad sin `lock_modulo`.

### Changed
- **Capa de servicios retrocompatible (`services/runner.py`):** `TaskRunner.run_sync` y `TaskRunner.run_async` incorporan `lock_modulo: Optional[str] = None`; ante colisión con un lock remoto activo devuelven `ServiceResult(ok=False, error="REMOTE_LOCK_ACTIVE", resumen="Bloqueado por <usuario> en <equipo> (<tarea>)")`.
- **Integración GUI y sincronización viva (`gui/components/console.py`, `gui/components/header.py`, `gui/state.py`, `app/pyproject.toml`):** `crear_ejecutor_tareas()` deriva `lock_modulo` por módulo y notifica bloqueos remotos (`🔒`); `header.py` agrega polling liviano `ui.timer(3.0)` que muestra locks remotos (`🔒 <equipo> (<usuario>): <tarea>`) y dispara `on_task_complete` al liberarse para refrescar checklists y `Resultados Recientes`; versión actualizada a `v0.2.5` / `0.2.5`.

---

## [0.2.4] - 2026-12-16

Ventana responsiva para notebooks `1366×768`, control de densidad UI (`GUI_DENSITY`) y estilizado nativo de ventana Win32 (barra Dark/Light + color de cabecera + ícono `SR`) (`F0.3`).

### Added
- **Ícono oficial `SR` empaquetado (`gui/assets/sr_icon.ico`, `app/pyproject.toml`):** ícono multi-resolución (`16, 32, 48, 64, 256 px`) registrado en `[tool.setuptools.package-data]` (`"sr_backoffice.gui" = ["assets/*.ico"]`) y utilizado como `favicon` y en `WM_SETICON`.
- **Helper nativo Win32 en puro `ctypes` (`gui/components/window_win32.py`):** `obtener_resolucion_pantalla_win32()` (`GetSystemMetrics`), `calcular_geometria_inicial()` (arranque maximizado en `<= 1440×900` como `1366×768`, normal `(1440, 900)` en monitores mayores), `hex_a_colorref()` y `aplicar_estilo_ventana_win32()` en hilo daemon no bloqueante (`DWMWA_USE_IMMERSIVE_DARK_MODE` `20`/`19`, `DWMWA_CAPTION_COLOR` `35` y `WM_SETICON`, no-op fuera de Windows) (ver [DEC-011](docs/decisions/DEC-011-ventana-responsiva-y-estilo-nativo-win32.md)).
- **CSS responsivo `1366×768` y Densidad de Interfaz (`gui/theme.py`, `gui/state.py`, `gui/tabs/tab_config.py`):** media queries `@media (max-width: 1400px), (max-height: 820px)`, clase `.sr-density-compact`, preferencia `GUI_DENSITY` (`normal` | `compact`) persistida en `user_prefs.json` vía `cargar_densidad_usuario()` / `guardar_densidad_usuario()` / `aplicar_densidad()`, y selector **Densidad de Interfaz** en `1. 🎨 Preferencias de Interfaz`.
- **Pruebas unitarias aisladas en `app/tests/test_gui_check.py`:** 4 nuevas pruebas cubriendo `calcular_geometria_inicial()` (`1366×768` vs `1920×1080`), conversión hex → `COLORREF` (`#0e1618` → `0x0018160E`), persistencia/fallback de `GUI_DENSITY` en `tmp_path` y validez binaria de `sr_icon.ico`.

### Changed
- **Arranque nativo adaptativo y sincronización en vivo (`gui/app.py`, `gui/theme.py`, `gui/state.py`, `app/pyproject.toml`):** `main()` configura `app.native.window_args["maximized"] = True` cuando corresponde, pasa `favicon=sr_icon.ico` y dispara `aplicar_estilo_ventana_win32(...)`; `aplicar_tema()` sincroniza la barra nativa Win32 al cambiar de paleta en vivo; versión actualizada a `v0.2.4` / `0.2.4`.

---

## [0.2.3] - 2026-12-16

Separación de **Configuración de Usuario** (`%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json`) vs **Configuración de Sistema/Proyecto** (`app/config/entorno.local.json`), orden visual personal desacoplado de `modulos.json` y fix de `gui --check` para rutas externas configurables (`F0.2`).

### Added
- **Capa de preferencias de usuario (`gui/theme.py`):** nueva función `get_user_prefs_path()` (`config_dir` > `SR_USER_PREFS_FILE` > `%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json` > fallback `app/config/user_prefs.local.json`), migración automática one-shot de claves `GUI_*` desde `entorno.local.json` hacia `user_prefs.json` (preservando intactas las claves del proyecto), soporte para `GUI_MODULOS_ORDEN`, `calcular_nuevo_orden_modulos_usuario()` y `restaurar_orden_modulos_usuario()` (ver [DEC-010](docs/decisions/DEC-010-separacion-config-usuario-y-sistema.md)).
- **Separación de rutas internas vs externas en diagnóstico (`gui/scanners.py`):** nuevos helpers `resolver_rutas_internas_gui()` y `resolver_rutas_externas_gui()` para mantener validación estricta de sandbox sobre rutas internas mientras se validan rutas externas configurables (`PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`, `prov_indice`) sin falsos fallos.
- **Pruebas unitarias aisladas en `app/tests/test_gui_check.py`:** 4 nuevas pruebas en `tmp_path` cubriendo precedencia de `get_user_prefs_path()`, migración one-shot `entorno.local.json` → `user_prefs.json`, orden visual `GUI_MODULOS_ORDEN` sin alterar `modulos.json` y `gui --check` PASS con `PROV_ARCHIVE_DIR` externo.

### Changed
- **Desacople de orden visual personal y badges de alcance (`gui/app.py`, `gui/state.py`, `gui/tabs/tab_config.py`):** la sidebar aplica `GUI_MODULOS_ORDEN` sobre el orden default de `modulos.json`; `Configuración & Rutas` muestra badges explícitos `Usuario (Local)`, `Usuario + Proyecto` y `Proyecto (app/config/)`, persiste `GUI #1..#7` en `user_prefs.json` (con botón `Restaurar orden visual`) y reserva `Mover` / `Renombrar` para las carpetas físicas del proyecto.
- **Versión y desinstalador (`app/pyproject.toml`, `gui/state.py`, `Desinstalar_Entorno.bat`):** actualización de versión a `v0.2.3` / `0.2.3` y actualización de la opción `[1]` de `Desinstalar_Entorno.bat` para indicar explícitamente la limpieza de `.venv`, `tools` y `user_prefs.json` en `%LOCALAPPDATA%\sr-backoffice-suite\`.

---

## [0.2.2] - 2026-12-15

Entorno aislado 100% `.venv` + `uv` (sin permisos de administrador), auto-instalación transparente en `Iniciar_App.bat` y desinstalador incremental seguro con backup `.zip` (`F0`).

### Added
- **Instalador 1-clic (`Instalar_Entorno.bat`):** aprovisiona un entorno aislado `.venv` en `%LOCALAPPDATA%\sr-backoffice-suite\.venv` (con fallback automático a `%DIR_SUITE%\.venv`), descarga `uv` en modo portable sin modificar `PATH` (con fallback estándar a `venv` + `pip`), soporta `--no-pause` / `SR_NO_PAUSE` y valida el entorno con `sr_backoffice gui --check`.
- **Desinstalador incremental seguro (`Desinstalar_Entorno.bat`):** 3 escenarios progresivos (`[1]` entorno local, `[2]` limpieza como recién clonado, `[3]` desinstalación completa con backup `.zip` verificado + guía `.txt` de reinstalación + borrado desacoplado desde `%TEMP%`).
- **Suite `app/tests/test_entorno_bat.py`:** verificación automática de ASCII puro + CRLF, reglas batch y auditoría AST de dependencias declaradas en `app/pyproject.toml`.

### Changed
- **Arranque 100% aislado (`app/scripts/_init_env.bat`, `Iniciar_App.bat`):** `_init_env.bat` resuelve Python estrictamente en 2 niveles `.venv` (sin fallback al Python del sistema/portable ni `pause`), habilitando la auto-instalación transparente desde `Iniciar_App.bat`.

---

## [0.2.1] - 2026-12-15

Ingesta modal Drag & Drop con prefijo protegido, flujo estándar de 3 bloques (`1. Archivos de Entrada → 2. Ejecutar → 3. Resultados Recientes`) y fix real Win32 para abrir el Explorador en primer plano (`U2`).

### Added
- **Motor y modal Drag & Drop (`gui/components/upload_modal.py`):** funciones puras `sanitizar_comentario()`, `construir_nombre_destino()` y `guardar_bytes_ingesta()` (prefijo fijo inmutable `<prefijo_fijo>[_<comentario>].<ext>`, protección contra path traversal y política de duplicados `Reemplazar si existe` vs sufijo secuencial `_2`, `_3`), más componente `abrir_modal_carga()` compatible con NiceGUI 3.16+ (`UploadEventArguments.file` / `await e.file.read()`) (ver [DEC-009](docs/decisions/DEC-009-ingesta-modal-drag-drop-y-flujo-tres-bloques.md)).
- **Componentes de Flujo 3 Bloques (`gui/components/module_flow.py`):** `render_bloque_entradas()` (checklist vivo con contador `X/Y requeridos cargados`, estado `✅ Cargado` / `⚠️ Falta` / `⚪ Opcional` y botón `+ Cargar` / `↻ Reemplazar`), `escanear_resultados_recientes()` y `render_bloque_resultados()` (últimos 5 archivos excluyendo `~$*` y `.gitkeep`, botones `Abrir` + `📁` y auto-refresco al finalizar tareas vía hook `on_task_complete` en `gui/components/console.py`).
- **Tests unitarios de ingesta en `app/tests/test_gui_ingesta.py`:** 8 nuevas pruebas aisladas en `tmp_path` cubriendo sanitización, prefijo protegido, bloqueo de path traversal, política de duplicados `_2`/`_3`, escritura de bytes, escáner de resultados recientes y lectura de eventos `ui.upload` de NiceGUI 3.16+ (total: 79 pruebas automatizadas).

### Changed
- **Fix real Win32 Explorer Foreground (`gui/components/fs_actions.py`):** detección de ventana `CabinetWClass` en hilo daemon no bloqueante (puro `ctypes`) + `AttachThreadInput` + `ShowWindow` + pulso `SetWindowPos(HWND_TOPMOST → HWND_NOTOPMOST)` + `BringWindowToTop` + `SetForegroundWindow`, con fallback seguro en otros SO.
- **Flujo estándar de 3 bloques en 5 módulos y carga rápida en Bancos/MP (`gui/tabs/*`, `gui/state.py`):**
  - `Subdiarios IVA`, `Proveedores`, `Analytics E-Com`, `Precios Web` y `Etiquetas ZPL` adoptan la estructura completa `1. Archivos de Entrada → 2. Ejecutar → 3. Resultados Recientes`.
  - `Bancos` incorpora botón `+ Cargar insumos` (selector ERP / Extracto / Resumen PDF con prefijo `AAAA_MM-...`) + `Resultados Recientes` debajo de la matriz.
  - `Conciliaciones MP` incorpora botón rápido `+ Cargar insumos` en el header con selector de subcarpeta de `1_Entrada/`.
  - Actualización del badge de versión visible en cabecera a `v0.2.1`.

---

## [0.2.0] - 2026-12-11

Rediseño visual y ergonómico integral de la interfaz gráfica NiceGUI (`U1` + pulidos `U1.1` + cierre `U1.2`): sidebar izquierda personalizable (por categorías o por orden personalizado) al 100% de alto con refresco en vivo, pestaña `Configuración & Rutas` en formato Master–Detail compacto (`ui.splitter`, panel derecho cerrado por defecto), consola plegable al pie del workspace colapsada por defecto, cabecera de 3 zonas con período centrado y 2 badges separados, sistema de diseño con 4 paletas persistibles en `entorno.local.json`, edición segura de rutas locales y assets visuales DEMO públicos (`0` leaks).

### Added
- **Design System, 4 paletas en vivo y persistencia local (`gui/theme.py`, `gui/components/ui_kit.py`):** tokens CSS `--sr-*`, sincronización con `ui.dark_mode()`, catálogo oficial de 4 paletas (`carbon_emerald` default, `obsidian_indigo`, `slate_violet`, `daylight_slate` Light), persistencia automática de `GUI_THEME` y `GUI_SIDEBAR_SHOW_IDS` en `app/config/entorno.local.json` (`cargar_preferencia_local()` / `guardar_preferencia_local()`), más componentes reutilizables `page_header()`, `section_card()`, `status_badge()` y `empty_state()` (ver [DEC-008](docs/decisions/DEC-008-rediseño-visual-nicegui-y-temas.md)).
- **Edición segura de entorno local y preferencias UI (`gui/tabs/tab_config.py`, `gui/components/config_dialogs.py`):** diálogo seguro `abrir_dialogo_editar_entorno_local()` (bloqueado si `TaskRunner.is_running`) para editar y restaurar overrides locales (`SR_DATA_DIR`, `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`, `SR_DEMO_MODE`) en `entorno.local.json` con recarga automática `recargar_paths()`, más switch en vivo para mostrar/ocultar los IDs numéricos (`01..07`) de la barra lateral.
- **Navegación lateral agrupada al 100% y consola plegable en el workspace (`gui/app.py`, `gui/components/console.py`):** `ui.left_drawer` colapsable agrupada por dominio (*Finanzas & Fiscal*, *E-Commerce*, *Operaciones*, *Sistema* con acceso global `📂 Abrir datos/`) ocupando el 100% del alto hasta el borde inferior, y consola plegable anclada al pie del área principal (colapsada por defecto al iniciar y con auto-expansión al ejecutar tareas vía `TaskRunner`).
- **Cabecera operativa de 3 zonas (`gui/components/header.py`, `gui/state.py`):** branding con 2 badges separados (`v0.2.0` y `ERP: <nombre>`), selector de Período centrado con flechas `◀` / `▶` (`desplazar_periodo()` y mes anterior por defecto vía `calcular_periodo_mes_anterior()`), pill limpia de estado de `TaskRunner` (`Última: <tarea> · OK · X.Xs`, sin duplicar fechas) y selector persistente `🎨 Tema`.
- **Apertura de carpetas en primer plano en Windows (`gui/components/fs_actions.py`):** habilitación segura de foco foreground (`AllowSetForegroundWindow(-1)`) y apertura de directorios vía `explorer.exe` con fallback seguro a `os.startfile`.
- **Assets públicos DEMO en `docs/assets/`:** 3 capturas HD (`1440×900`) en Dark Mode (`Carbon Emerald`) y 1 GIF de ejecución en vivo generados en modo DEMO limpio (`SR_NEGOCIO_FILE=app/config/negocio.json`, `0` leaks).
- **Configuración compacta Master–Detail (`ui.splitter`) y categorías de sidebar customizables en vivo (`U1.2` — `gui/theme.py`, `gui/state.py`, `gui/app.py`, `gui/tabs/tab_config.py`, `gui/components/header.py`):**
  - Nuevos helpers puros y persistentes en `entorno.local.json`: `cargar_config_sidebar()`, `guardar_config_sidebar()` y `restaurar_categorias_sidebar()` (`GUI_SIDEBAR_MODE` y `GUI_SIDEBAR_CATEGORIAS`), hidratados en `state.py`.
  - Sidebar izquierda refactorizada con `@ui.refreshable` (`render_sidebar_nav`) soportando en vivo el modo `Por categorías` (categorías custom + fallback `Otros`) y `Orden personalizado` (orden estricto por `orden_gui`), más toggle de IDs `01..07` sin recargar la página (F5).
  - Rediseño de `Configuración & Rutas` en 4 secciones ordenadas (`1. 🎨 Preferencias de Interfaz`, `2. 🧭 Menú Lateral y Categorías`, `3. 🧩 Módulos y Carpetas`, `4. 📁 Rutas y Entorno Local`) con panel inspector derecho cerrado por defecto y apertura redimensionable vía `ui.splitter` con botón `✕ Cerrar`, sincronización bidireccional de tema con la cabecera y CRUD completo de categorías (crear, renombrar, eliminar con reasignación, reordenar `▲`/`▼`, asignar módulos y restaurar defaults).
- **Nuevas pruebas unitarias en `app/tests/test_gui_check.py`:** verificación del catálogo de 4 paletas, tokens `--sr-*`, defaults `U1.1`/`U1.2` (`consola_colapsada=True`, `sidebar_show_ids=False`, `sidebar_mode="categorias"`), persistencia y saneamiento aislados en `tmp_path` de `GUI_THEME`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS` y `GUI_SIDEBAR_CATEGORIAS`, restauración segura sin borrar otras preferencias, guardado/restauración de overrides en `entorno.local.json`, además de cálculo y desplazamiento de período (total: 71 pruebas automatizadas).

### Changed
- **Homologación visual y pulidos `P1`–`P5` en pestañas y diálogos (`gui/tabs/*`, `gui/components/config_dialogs.py`):** migración completa a `ui_kit.py` y variables `--sr-*`, badge `Auto / Selector propio` y nombres completos con tooltip (sin truncado fijo `[:34]`) en `tab_bancos.py`, eliminación del botón duplicado `Abrir Listas de Costos` en `tab_analytics.py`, y contenedor de alto contraste para el toggle `Compras / Ventas` en `tab_subdiarios.py`.
- **Subtítulo y contador dinámicos en Bancos (`gui/tabs/tab_bancos.py`):** reemplazo del listado fijo de 4 entidades por las entidades habilitadas dinámicamente desde `config_negocio.py`.

---

## [0.1.0] - 2026-12-09

Primera versión pública consolidada de **SR BackOffice Suite** (*Operaciones, Finanzas & E-Commerce*) con los **7/7 módulos parametrizados**, configuración declarativa dual (`entorno*.json` + `negocio*.json`), estructura UX Propuesta 1, 7 datasets DEMO validados `$0.00` y blindaje automático anti-fugas (`0` leaks).

### Added
- **Almacenamiento vertical y configuración declarativa:** esquema `datos/<id>_<nombre>` gobernado por `app/config/modulos.json` con `slug` técnico inmutable, dependencias de solo-lectura declarativas y sincronización segura en 2 fases vía `app/src/sr_backoffice/core/sync_carpetas.py` (ver [DEC-001](docs/decisions/DEC-001-almacenamiento-vertical-y-modulos-json.md)).
- **Paquete Python estándar y red de regresión:** estructura instalable `app/src/sr_backoffice/` con `app/pyproject.toml` (compatible con `pip install -e ./app` y `PYTHONPATH=app/src`), 7 módulos de negocio operativos, 7 datasets DEMO sintéticos en `app/examples/` validados `$0.00` mediante `core/golden_master.py` y suite `pytest` aislada en `tmp_path` con 64 pruebas automatizadas (ver [DEC-002](docs/decisions/DEC-002-paquete-src-y-golden-master-pytest.md)).
- **Interfaz gráfica modular (NiceGUI 3.16+):** descomposición del monolito inicial en `app/src/sr_backoffice/gui/` (`app.py`, `state.py`, `scanners.py`, `components/`, `tabs/`), pestañas ensambladas dinámicamente 1:1 desde `modulos.json`, vista unificada *Mix* en `Subdiarios IVA` (Conciliación Compras/Ventas + Correlatividad) y priorización de Contribución Marginal en `Analytics E-Com` (ver [DEC-003](docs/decisions/DEC-003-gui-modular-nicegui-y-subdiarios-mix.md)).
- **Capa de servicios y CLI unificada:** orquestador thread-safe `TaskRunner` con contrato `ServiceResult` y streaming unificado de `stdout`/`stderr`/`logging` (`services/runner.py`), catálogo tipado `services/registry.py` con 30 servicios registrados y CLI `python -m sr_backoffice {gui,sync,list,run}` en `__main__.py` (ver [DEC-004](docs/decisions/DEC-004-capa-servicios-taskrunner-y-cli.md)).
- **Configuración externa portable y panel seguro de gestión:** plantillas `.env.example` y `app/config/entorno.example.json` con precedencia `os.environ > .env > entorno.local.json > entorno.json` y trazabilidad de origen en `core/paths.py`, más panel GUI de administración de módulos (`tab_config.py` + `components/config_dialogs.py`) con vista previa *dry-run* y bloqueo ante tareas en curso (ver [DEC-005](docs/decisions/DEC-005-config-externa-precedencia-y-panel-seguro.md)).
- **Configuración declarativa de negocio (`G1.0`):** incorporación de `core/config_negocio.py` con deep-merge recursivo (`app/config/negocio.json` ← `negocio.local.json` ← `SR_NEGOCIO_FILE`), plantillas genéricas `app/config/negocio.json` y `app/config/negocio.example.json`, y pruebas en `app/tests/test_config_negocio.py` (ver [DEC-006](docs/decisions/DEC-006-configuracion-negocio-declarativa-y-publicacion-incremental.md)).
- **Desacople ERP en `core/`:** nuevo parser neutro `core/erp_compras.py` (`leer_erp`, `parse_erp_comp`, `clean_cuit`) y alias neutros en `core/comprobantes.py`.
- **Blindaje automático de sanitización pública (`7/7` módulos):** suite `app/tests/test_sanitizacion_publica.py` auditando el alcance publicado completo (`ALCANCE_SANITIZADO` sobre los 7 módulos, datasets DEMO, GUI, scripts, configuración y documentación) contra fugas de rutas locales o datos privados.
- **Documentación viva de ingeniería con IA:** incorporación de [AI_WORKFLOW.md](AI_WORKFLOW.md), [AGENTS.md](AGENTS.md), registro de decisiones [docs/decisions/](docs/decisions/README.md) (`DEC-001`..`DEC-007`) y caso de estudio técnico [docs/case-studies/01-refactor-gui-s2/](docs/case-studies/01-refactor-gui-s2/README.md).

### Changed
- **Hardening final de privacidad pre-release (`G1.8`):** externalización de patrones privados de `app/tests/test_sanitizacion_publica.py` hacia `app/config/sanitizacion.local.json` (ignorado por `.gitignore`) con plantilla pública `app/config/sanitizacion.example.json` y soporte `SR_SANITIZACION_PATTERNS_FILE`, ampliación del alcance sanitizado a todos los `app/tests/*.py`, y retiro definitivo de los aliases legacy en `core/comprobantes.{py,json}`.
- **Parametrización integral de `analytics_ecommerce` y refresco de portfolio (`G1.7`):** desacople data-driven completo de los sub-pipelines de Ingresos y Contribución Marginal (`cfg_analytics.py` + 17 módulos en `analytics_ecommerce/` y `gui/tabs/tab_analytics.py`) conectado a `core/config_negocio.py` (`tiendas[]`, `analytics.vendedores`/`vendedor_min` con fallback por plataforma, `split_gastos`, `logistica_y_otros_mp[]`, `reglas_excepcionales.reclasificaciones_comprobantes`, `mapeo_exacto_facturas_a`, `custom_pdf` y `erp.nombre`), generación dinámica de solapas/tablas/gráficos Excel por tienda, migración completa a rutas Propuesta 1 (`1_Entrada/*`, `2_Resultados/*`, `3_Maestros/listas_de_costos`), sanitización y regeneración del dataset DEMO `app/examples/analytics_ecommerce/` en modo público (`ML`/`TN`/`WC`, `$0.00`, `0` fugas en texto y binarios), prueba dedicada `test_analytics_ecommerce_reglas_y_tiendas_custom`, cierre del blindaje `test_sanitizacion_publica.py` al `7/7` y refresco completo de `README.md`.
- **Modularización y parametrización de `conciliaciones_mp` (`G1.6`):** descomposición estructural del paquete en `6` subpaquetes acíclicos (`ingesta_mp/`, `ingesta_visa/`, `tiendas/`, `billetera_mp/`, `envios/`, `visa_varios/`), renombrado limpio de módulos (`in_pdf_externas.py`, `in_externas.py`, `proc_billetera.py`, `out_billetera.py`, `run_billetera.py`), migración de rutas a Propuesta 1 (`1_Entrada/*`, `2_Resultados/*` en `rutas.py`, `gui/tabs/tab_mp.py` y `gui/components/console.py`), parametrización integral contra `core/config_negocio.py` (`erp.cuentas_billetera_mp`, `tiendas[]`, `logistica_y_otros_mp[]`, `cliente_consumidor_final`, `clientes_erp_legacy` opcional y `erp.nombre`), regeneración sanitizada del dataset DEMO `app/examples/conciliaciones_mp/` (`$0.00`, `0` fugas en texto y binarios), prueba dedicada de override `SR_NEGOCIO_FILE` y ampliación del blindaje `test_sanitizacion_publica.py`.
- **Parametrización de `nivelacion_precios` (`G1.5`):** desacople 100% data-driven de `ConfigTienda` y del pipeline (`cfg_maestro.py`, `in_lista_nueva.py`, `in_tiendas.py`, `proc_nivelacion.py`, `out_comparativa.py`, `out_importables.py`, `run_actualizar.py`, `__init__.py` y `gui/tabs/tab_precios_web.py`) conectado a `core/config_negocio.get_tiendas()` y `get_erp_config()` despachando por `plataforma` (`mercadolibre`, `tiendanube`, `woocommerce`) y rutas canónicas Propuesta 1 (`1_Entrada_Lotes`, `2_Resultados`, `3_Maestro`), regeneración del dataset DEMO `app/examples/nivelacion_precios/` en modo público (`ML`/`TN`/`WC`, `$0.00`, `0` fugas), prueba de tienda custom vía `SR_NEGOCIO_FILE` en `test_examples_demo.py` y ampliación de `test_sanitizacion_publica.py`.
- **Parametrización de `conciliacion_bancaria` (`G1.4`):** renombrado del lector legacy del ERP a `in_erp.py`, sanitización de `cfg_mapeos.json` (migración de clave raíz a `"erp"` y extracción de patrones específicos de empresa/ERP hacia `bancos.patrones_erp_extra` en `negocio.local.json` con merge dinámico vía `cfg_mapeador.py`), parametrización completa de `proc_conciliador.py`, `out_reporte.py`, `run_conciliador.py`, `tool_buscador.py`, `in_banco_*.py`, `gui/tabs/tab_bancos.py` y `gui/scanners.py` sobre `get_erp_config()`, `get_bancos_config()` y rutas Propuesta 1 (`1_Entrada/<banco>`, `2_Resultados`), actualización del dataset DEMO `app/examples/conciliacion_bancaria/` (`2026_01-erp-galicia_demo.xlsx` + `expected/` `$0.00` sin fugas) y ampliación de `test_sanitizacion_publica.py`.
- **Reorganización UX de `datos/` (`Propuesta 1`), `.gitignore` blindado y `.gitattributes` (`G1.3B`):** adopción de subcarpetas numeradas (`1_Entrada`, `2_Resultados`, `3_Revisar`, `3_Maestros`) en `app/config/modulos.json`, aislamiento de `_cache` en `datos/99_Sistema_No_Tocar/_cache/<slug>/` vía `core/paths.py` y `core/sync_carpetas.py` (con `.module_meta.json` oculto en Windows), actualización de módulos publicados, `gui/` y tests, limpieza de `.gitignore` (`datos/*` + `!datos/.gitkeep`) y creación de `.gitattributes` estándar (`LF` + `CRLF` para scripts Windows) (ver [DEC-007](docs/decisions/DEC-007-estructura-carpetas-usuario-no-tecnico-y-sistema-aislado.md)).
- **Parametrización de `facturas_proveedores` (`G1.3`):** renombrado del módulo de pendientes legacy a `proc_pendientes_erp.py`, migración completa a `core/erp_compras.py` + `core/config_negocio.py` (`get_erp_config()` y `get_proveedores()` para los CUITs fallback), parametrización de `gui/tabs/tab_proveedores.py`, `gui/scanners.py` y `services/registry.py`, actualización del dataset DEMO `app/examples/facturas_proveedores/` (`erp_compras_demo_2026_01.xlsx` + `Facturas_Proveedores_Pendientes_ERP.xlsx` + `expected/` genéricos `$0.00`), ampliación de `test_sanitizacion_publica.py` y retiro definitivo del shim temporal de compras legacy.
- **Parametrización de `subdiarios_iva` (`G1.2`):** desacoplamiento completo de etiquetas y prefijos de archivo del ERP vía `core/config_negocio.py` (`get_erp_config()`), migración a `core/erp_compras.py` y `1_Entrada/erp` en `subdiarios_iva/` y `gui/tabs/tab_subdiarios.py`, actualización del dataset DEMO `app/examples/subdiarios_iva/` (`ERP_*` + `expected/` genéricos `$0.00`) y ampliación de `test_sanitizacion_publica.py`.
- Estandarización de la variable de entorno raíz de datos a `SR_DATA_DIR` en `.env.example`, `app/config/entorno*.json`, `core/paths.py`, `gui/tabs/tab_config.py`, ejemplos y pruebas.
- Limpieza de `app/config/entorno.json` a valores 100% genéricos (delegando overrides locales a `entorno.local.json`) y estandarización de `app/scripts/_init_env.bat` en ASCII puro + CRLF (`DIR_PARENT`).
- Transición desde scripts sueltos y lanzadores `.bat` acoplados hacia un paquete Python instalable con servicios directos, lanzador mínimo `Iniciar_App.bat` y streaming unificado de logs en GUI y CLI.

### Security
- Reglas estrictas en `.gitignore` bloqueando `datos/`, planillas y PDFs fuera de `app/examples/`, `.env`, `app/config/entorno.local.json` y `app/config/negocio.local.json`.
- Eliminación total de rutas absolutas hardcodeadas y datos privados de producción en el código fuente, datasets DEMO y documentación pública.
