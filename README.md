# SR BackOffice Suite

Suite modular de automatización administrativa y financiera (*Operaciones, Finanzas & E-Commerce*) construida en Python y NiceGUI. Cubre conciliaciones bancarias multientidad, conciliación de billeteras digitales y tiendas e-commerce, procesamiento de facturas PDF de proveedores, subdiarios fiscales (ARCA vs ERP corporativo), análisis de contribución marginal e ingresos e-commerce, nivelación de precios web y conversión de etiquetas térmicas ZPL.

> **Versión:** `v0.2.5` — Interfaz NiceGUI responsiva (`1366×768` auto-maximizada, densidad `Normal`/`Compacta` y barra nativa Win32 Dark/Light + ícono `SR`) con lock distribuido Multi-PC por módulo (`O_CREAT | O_EXCL` + heartbeat + sincronización viva en cabecera), separación de configuración de usuario (`%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json`) vs sistema (`app/config/entorno.local.json`), ingesta modal Drag & Drop, flujo estándar de 3 bloques (`Entradas → Ejecutar → Resultados Recientes`), sidebar personalizable, consola plegable y 4 paletas Dark/Light en vivo; 7/7 módulos parametrizados, 7 datasets DEMO sintéticos validados `$0.00` y blindaje automático anti-fugas (`0` leaks).

---

## Vista Previa (`Carbon Emerald` · Modo DEMO)

![Ejecución en vivo de conciliación bancaria DEMO](docs/assets/demo_conciliacion.gif)

| Conciliación Bancaria (Sidebar + Matriz + Consola) | Analytics E-Commerce (Contribución Marginal) | Subdiarios IVA (ARCA vs ERP) |
| :---: | :---: | :---: |
| ![Conciliación Bancaria Dark](docs/assets/01_bancos_dark.png) | ![Analytics E-Commerce Dark](docs/assets/02_analytics_dark.png) | ![Subdiarios IVA Dark](docs/assets/03_subdiarios_dark.png) |

> La interfaz incluye selector en vivo **🎨 Tema** en la cabecera con 4 paletas: **Carbon Emerald** (Dark — Default), **Obsidian Indigo** (Dark), **Slate Violet** (Dark) y **Daylight Slate** (Light).

---

## Módulos Operativos (`7/7`)

| ID | Slug (`modulos.json`) | Carpeta en `datos/` | Alcance Funcional |
|---|---|---|---|
| `01` | `conciliacion_bancaria` | `01_Conciliacion_Bancaria` | Pipeline de 4 etapas (ERP vs extracto multientidad: Galicia, Comafi, Macro, Nación, Santander), segregación operativos/impuestos, conciliador con *Leave-k-Out*, auditoría PDF y reporte Excel de 6 solapas. |
| `02` | `conciliaciones_mp` | `02_Conciliaciones_MP` | Arquitectura modular en **6 subpaquetes acíclicos** (`ingesta_mp/`, `ingesta_visa/`, `tiendas/`, `billetera_mp/`, `envios/`, `visa_varios/`): cruce de tiendas e-commerce, billetera MP / carteras, fletes y extractos PDF Visa. |
| `03` | `facturas_proveedores` | `03_Facturas_Proveedores` | Ingesta de PDFs de proveedores (Andreani, dLocal, Linkedstore, Mercado Libre), normalización decimal (`Decimal`), deduplicación fiscal por `(PV, Tipo, Nro, CAE)`, archivo cronológico y control de pendientes contra ERP. |
| `04` | `subdiarios_iva` | `04_Conciliacion_Subdiarios_IVA` | Conciliación fiscal ARCA vs Libro IVA Compras y Ventas (mes individual o rango consolidado) y verificación de correlatividad cronológica de comprobantes. |
| `05` | `analytics_ecommerce` | `05_Analytics_Ecommerce` | **2 vistas integradas:** (1) *Contribución Marginal* (costeo evolutivo, consolidación de mayores de gastos con splits configurables, prorrateo dinámico de fletes y dashboard ejecutivo con gráficos) y (2) *Análisis de Ingresos* (segmentación B2B vs E-Commerce, productos y consolidado de 7 solapas). |
| `06` | `nivelacion_precios` | `06_Nivelacion_Precios_Web` | Actualización unificada por lotes desde maestro de equivalencias y lista de costos, despacho por plataforma (`mercadolibre`, `tiendanube`, `woocommerce`), comparativa de spread e importables listos por tienda. |
| `07` | `etiquetas_zpl` | `07_Conversor_Etiquetas_ZPL` | Conversor de etiquetas térmicas ZPL de 2 a 3 columnas (29×20 mm) con previsualización PNG. |

---

## Estructura del Proyecto y UX de `datos/` (Propuesta 1)

```text
sr-backoffice-suite/
├── Iniciar_App.bat                      # Lanzador mínimo de escritorio (Windows, ASCII + CRLF)
├── Instalar_Entorno.bat                 # Instalador 1-clic de entorno aislado `.venv` + `uv` (Windows, ASCII + CRLF)
├── Desinstalar_Entorno.bat              # Desinstalador incremental seguro 3 escenarios + backup `.zip` (Windows, ASCII + CRLF)
├── .env.example                         # Plantilla de variables de entorno locales (`SR_DATA_DIR`)
├── app/
│   ├── pyproject.toml                   # Paquete Python estándar (`sr-backoffice-suite`, src layout)
│   ├── config/
│   │   ├── modulos.json                 # Registro declarativo de los 7 módulos (slug inmutable)
│   │   ├── entorno.json                 # Defaults versionables de rutas y flags
│   │   ├── entorno.example.json         # Plantilla para override local (`entorno.local.json`)
│   │   ├── negocio.json                 # Defaults genéricos de negocio (ERP, tiendas, proveedores)
│   │   └── negocio.example.json         # Plantilla para override local (`negocio.local.json`)
│   ├── scripts/_init_env.bat            # Detección de Python local/portable y PYTHONPATH
│   ├── src/sr_backoffice/
│   │   ├── __main__.py                  # CLI unificada: `python -m sr_backoffice {gui,sync,list,run}`
│   │   ├── core/                        # Rutas dinámicas, process_lock Multi-PC, config_negocio, sync 2 fases, Decimal, Excel, Golden Master
│   │   ├── services/                    # `TaskRunner`, `ServiceResult` y catálogo tipado (30 servicios)
│   │   ├── gui/                         # Interfaz modular NiceGUI (`app`, `theme`, `state`, `scanners`, `components/`, `tabs/`)
│   │   └── <7 módulos de negocio>/      # Motores operativos M1..M7 100% parametrizados
│   ├── examples/                        # 7 datasets DEMO sintéticos (`input/` y `expected/`, paridad $0.00)
│   └── tests/                           # Suite pytest aislada en `tmp_path` (105 tests, 7/7 blindados)
├── datos/                               # Almacenamiento vertical operativo (ignorado por Git salvo `.gitkeep`)
│   ├── 01_Conciliacion_Bancaria/        # `1_Entrada/<banco>`, `2_Resultados/`
│   ├── 02_Conciliaciones_MP/            # `1_Entrada/*`, `2_Resultados/{tiendas,billetera_mp,envios,varios}`
│   ├── 03_Facturas_Proveedores/         # `1_Entrada/<prov>`, `2_Resultados/`, `3_Revisar/{duplicados,error_revision}`
│   ├── 04_Conciliacion_Subdiarios_IVA/  # `1_Entrada/{erp,arca}`, `2_Resultados/{compras,ventas}`
│   ├── 05_Analytics_Ecommerce/          # `1_Entrada/*`, `2_Resultados/*`, `3_Maestros/listas_de_costos`
│   ├── 06_Nivelacion_Precios_Web/       # `1_Entrada_Lotes/`, `2_Resultados/`, `3_Maestro/`
│   ├── 07_Conversor_Etiquetas_ZPL/      # `1_Entrada/`, `2_Resultados/`
│   └── 99_Sistema_No_Tocar/             # Carpeta técnica aislada (`_cache/<slug>/`, `_locks/`, metadata interna)
└── docs/
    ├── assets/                          # Capturas Dark Mode y GIF DEMO (`0` leaks)
    ├── decisions/                       # Registro de decisiones arquitectónicas (`DEC-001`..`DEC-012`)
    └── case-studies/                    # Casos de estudio curados
```

La estructura numerada de `datos/` (`1_Entrada`, `2_Resultados`, `3_Revisar`, `3_Maestros`) separa los insumos de trabajo del usuario de los archivos temporales/cachés técnicos, que `core/paths.py` aísla automáticamente bajo `99_Sistema_No_Tocar/_cache/<slug>/` (ver [DEC-007](docs/decisions/DEC-007-estructura-carpetas-usuario-no-tecnico-y-sistema-aislado.md)).

---

## Configuración Dual: Entorno + Negocio Declarativo

La suite separa explícitamente las **rutas de entorno** de las **reglas de negocio**, garantizando que el repositorio público no contenga marcas, cuentas contables, CUITs ni excepciones privadas:

### 1. Configuración de Sistema / Proyecto (`core/paths.py`)
Copiar [`.env.example`](.env.example) a `.env` en la raíz o [`app/config/entorno.example.json`](app/config/entorno.example.json) a `app/config/entorno.local.json` (ambos ignorados por Git) para rutas compartidas del proyecto (`SR_DATA_DIR`, `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`, `SR_DEMO_MODE`). Precedencia estricta:

1. Variables de entorno del sistema operativo (`os.environ`, ej. `SR_DATA_DIR`)
2. Archivo `.env` en la raíz del repositorio
3. `app/config/entorno.local.json`
4. `app/config/entorno.json`

### 2. Preferencias de Usuario Locales (`gui/theme.py`)
Las preferencias personales de interfaz (`GUI_THEME`, `GUI_DENSITY`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS`, `GUI_SIDEBAR_CATEGORIAS`, `GUI_MODULOS_ORDEN`) se guardan por máquina en `%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json` (override `SR_USER_PREFS_FILE`, fallback `app/config/user_prefs.local.json`), con migración automática one-shot desde `entorno.local.json` y sin modificar `app/config/modulos.json` (ver [DEC-010](docs/decisions/DEC-010-separacion-config-usuario-y-sistema.md) y [DEC-011](docs/decisions/DEC-011-ventana-responsiva-y-estilo-nativo-win32.md)).

### 3. Reglas de Negocio (`core/config_negocio.py`)
Copiar [`app/config/negocio.example.json`](app/config/negocio.example.json) a `app/config/negocio.local.json` (ignorado por Git) o definir `SR_NEGOCIO_FILE` para personalizar sin tocar código:
- **Deep-merge recursivo:** `app/config/negocio.json` ← `app/config/negocio.local.json` (o `SR_NEGOCIO_FILE`).
- **Parámetros declarativos:** `erp` (nombre, prefijos de archivo, cliente CF, cuentas billetera MP), `tiendas[]` (códigos, plataformas, vendedores, `split_gastos`, reglas MP y precios web), `logistica_y_otros_mp[]`, `proveedores[]`, `bancos` (`entidades_habilitadas`, `patrones_erp_extra`) y `reglas_excepcionales` (`reclasificaciones_comprobantes`, `mapeo_exacto_facturas_a`) (ver [DEC-006](docs/decisions/DEC-006-configuracion-negocio-declarativa-y-publicacion-incremental.md)).

---

## Instalación, CLI Unificada y Pruebas

### Instalación rápida en Windows (cero fricción, sin permisos de administrador)

Basta con hacer doble clic en **`Iniciar_App.bat`** desde la raíz del repositorio:

- Si aún no existe un entorno virtual `.venv`, `Iniciar_App.bat` ejecuta automáticamente **`Instalar_Entorno.bat --no-pause`** y luego inicia la interfaz gráfica.
- También puede ejecutarse `Instalar_Entorno.bat` manualmente en cualquier momento para crear o reparar el entorno aislado sin menús interactivos:
  - **Destino principal (automático):** `%LOCALAPPDATA%\sr-backoffice-suite\.venv` en disco local `C:\` (evita ejecutar Python a través de una unidad de red y previene colisiones entre PCs).
  - **Fallback automático:** si no se puede crear/escribir en `%LOCALAPPDATA%`, instala automáticamente en `.\.venv` dentro de la carpeta del proyecto.
- El instalador busca `uv` en `PATH` o `%LOCALAPPDATA%\sr-backoffice-suite\tools\uv.exe`; si no está disponible, descarga `uv` en modo portable sin permisos de administrador (`UV_NO_MODIFY_PATH=1`) y aprovisiona Python 3.12 + dependencias (`uv venv --python 3.12` + `uv pip install -e ./app`). Como alternativa ante falta de `uv`, incluye fallback estándar a `python -m venv` / `py -3 -m venv` + `pip install -e ./app`.

Al iniciar, `app/scripts/_init_env.bat` trabaja **100% sobre `.venv` aislado** (sin depender del Python del sistema) en este orden estricto:
1. `%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe`
2. `%DIR_SUITE%\.venv\Scripts\python.exe`

### Desinstalación y limpieza segura (`Desinstalar_Entorno.bat`)

Para limpiar el entorno o desinstalar la suite sin perder información operativa, ejecutar **`Desinstalar_Entorno.bat`** y elegir entre los 3 escenarios incrementales (`[0]` cancela):

- **`[1]` Borrar entorno local (`.venv`, `tools` y `user_prefs.json`) solo en esta máquina:** elimina `%LOCALAPPDATA%\sr-backoffice-suite\` conservando el repositorio, `app\config\*.local.json` y `datos/`.
- **`[2]` Limpiar proyecto como recién clonado (incluye `[1]`):** borra además `.venv`, `.uv_tools`, `datos\99_Sistema_No_Tocar\_cache`, `__pycache__`, `.pytest_cache`, `*.egg-info`, `build` y `dist`, manteniendo intactos `datos\01..07`, `.env` y `app\config\*.local.json`.
- **`[3]` Desinstalar completamente con backup `.zip` previo (incluye `[1]` + `[2]`):** requiere escribir `ELIMINAR`, crea y verifica un backup `.zip` fuera del repositorio (Escritorio o carpeta padre) con `datos\01..07`, `.env` y `app\config\*.local.json` junto a una guía `.txt` de reinstalación, y solo tras verificar el `.zip` elimina la carpeta del proyecto.

### Instalación manual y comandos desde terminal

Ejecutar los comandos desde la raíz del repositorio:

```powershell
# Instalación en modo editable (opcional; también funciona con PYTHONPATH=app/src)
python -m pip install --no-deps -e ./app

# Diagnóstico determinista de la GUI (imports 31/31, rutas y escaneadores sin levantar servidor)
python -m sr_backoffice gui --check

# Suite completa de tests automatizados (en tmp_path, 7/7 DEMO $0.00 y 0 leaks)
python -m pytest app/tests -v

# Inspeccionar rutas efectivas resueltas en caliente
python -m sr_backoffice.core.paths
```

### Comandos principales de la CLI (`python -m sr_backoffice`)

```powershell
# Iniciar la interfaz gráfica NiceGUI (escritorio nativo con fallback navegador)
python -m sr_backoffice gui

# Iniciar en modo web headless en un puerto específico
python -m sr_backoffice gui --port 8099 --no-browser

# Listar los 7 módulos, estado en disco y los 30 servicios registrados
python -m sr_backoffice list

# Asegurar estructura de carpetas en datos/ o simular sincronización en 2 fases
python -m sr_backoffice sync --asegurar
python -m sr_backoffice sync --dry-run

# Ejecutar un servicio registrado vía TaskRunner
python -m sr_backoffice run <service_id> --mes 01 --anio 2026 --arg clave=valor
```

---

## Calidad, Pruebas y Blindaje

- **93 pruebas automatizadas (`pytest`):** ejecutadas 100% en `tmp_path` sin tocar `datos/` ni archivos productivos.
- **7/7 datasets DEMO sintéticos (`app/examples/`):** validados extremo a extremo con `core/golden_master.py` a tolerancia `$0.00` / 0 diferencias en modo público (`app/config/negocio.json`), más pruebas dedicadas de parametrización custom vía `SR_NEGOCIO_FILE`.
- **Blindaje anti-fugas (`app/tests/test_sanitizacion_publica.py`):** auditoría permanente sobre los **7/7 módulos**, sus datasets DEMO, tabs GUI, scripts, configuración y documentación (`0` fugas).

---

## Documentación e Ingeniería

- [AI_WORKFLOW.md](AI_WORKFLOW.md) — Metodología viva de ingeniería asistida por IA (ciclo de 2 sesiones, salvaguardas y gobernanza).
- [AGENTS.md](AGENTS.md) — Reglas arquitectónicas, invariantes de dominio y comandos obligatorios para agentes y colaboradores.
- [CHANGELOG.md](CHANGELOG.md) — Historial de versiones (*Keep a Changelog* + *SemVer*).
- [docs/decisions/README.md](docs/decisions/README.md) — Registro de decisiones arquitectónicas (`DEC-001` a `DEC-010`).
- [docs/case-studies/README.md](docs/case-studies/README.md) — Vitrina curada de casos de estudio técnicos.
