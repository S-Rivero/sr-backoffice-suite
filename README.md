# SR BackOffice Suite

[![Version](https://img.shields.io/badge/version-v0.2.5-10b981?style=flat-square)](CHANGELOG.md)
[![Python](https://img.shields.io/badge/Python-3.11%2B-3776ab?style=flat-square&logo=python&logoColor=white)](app/pyproject.toml)
[![NiceGUI](https://img.shields.io/badge/UI-NiceGUI_3.16%2B-5898d4?style=flat-square)](app/src/sr_backoffice/gui/app.py)
[![Tests](https://img.shields.io/badge/pytest-105_passed_%7C_%240.00_parity-16a34a?style=flat-square)](app/tests/)
[![Modules](https://img.shields.io/badge/m%C3%B3dulos-7%2F7_parametrizados-0ea5e9?style=flat-square)](app/config/modulos.json)

Suite modular de escritorio y CLI para automatización administrativa, financiera y e-commerce (*Operaciones, Finanzas & E-Commerce*) construida en **Python** y **NiceGUI**. Cubre conciliaciones bancarias multientidad, billeteras digitales y tiendas e-commerce, extracción PDF de facturas de proveedores, subdiarios fiscales (ARCA vs. ERP), análisis de contribución marginal e ingresos, nivelación de precios web y conversión de etiquetas térmicas ZPL.

### Aspectos Destacados de Arquitectura
- **Precisión contable y regresión `$0.00`:** aritmética financiera en `Decimal` (`ROUND_HALF_UP`), deduplicación fiscal estricta por `(PV, Tipo, Nro, CAE)` y **7 datasets DEMO** validados extremo a extremo con `Golden Master` (`105` tests en `pytest`, 100% aislados en `tmp_path` y `0` fugas).
- **Concurrencia Multi-PC segura:** capa de servicios thread-safe (`TaskRunner` + catálogo tipado de 30 servicios) y lock distribuido atómico por módulo (`O_CREAT | O_EXCL`, heartbeat cada 5s, recuperación de locks *stale* y sincronización viva en cabecera).
- **Configuración declarativa sin código privado:** separación estricta entre entorno (`os.environ > .env > entorno.local.json`), preferencias locales de usuario (`%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json`) y reglas de negocio (`negocio.json` + *deep-merge* recursivo).
- **UX de escritorio 1-clic en Windows:** auto-instalación en `.venv` aislado con `uv` (sin permisos de admin), ventana responsiva `1366×768` con barra nativa Win32 Dark/Light, ingesta modal Drag & Drop y flujo estándar `Entradas → Ejecutar → Resultados Recientes`.

---

## Vista Previa (`Carbon Emerald` · Modo DEMO)

![Ejecución en vivo de conciliación bancaria DEMO](docs/assets/demo_conciliacion.gif)

| Conciliación Bancaria (Sidebar + Matriz + Consola) | Analytics E-Commerce (Contribución Marginal) | Subdiarios IVA (ARCA vs ERP) |
| :---: | :---: | :---: |
| ![Conciliación Bancaria Dark](docs/assets/01_bancos_dark.png) | ![Analytics E-Commerce Dark](docs/assets/02_analytics_dark.png) | ![Subdiarios IVA Dark](docs/assets/03_subdiarios_dark.png) |

> Selector en vivo **🎨 Tema** en la cabecera con 4 paletas persistentes: **Carbon Emerald** (Dark — Default), **Obsidian Indigo** (Dark), **Slate Violet** (Dark) y **Daylight Slate** (Light), más selector de densidad `Normal` / `Compacta`.

---

## Quickstart (Modo DEMO en 1 minuto)

**En Windows (1 clic, sin permisos de administrador):**
```powershell
git clone https://github.com/S-Rivero/sr-backoffice-suite.git
cd sr-backoffice-suite
.\Iniciar_App.bat   # Crea .venv aislado con uv si no existe y abre la GUI
```

**Desde terminal (cualquier entorno Python 3.11+):**
```powershell
python -m pip install -e ./app
python -m sr_backoffice gui --check      # Diagnóstico determinista (imports, rutas y escaneadores)
python -m pytest app/tests -v            # Suite completa (105 tests, 7/7 DEMO $0.00 y 0 leaks)
python -m sr_backoffice gui              # Inicia la interfaz gráfica NiceGUI
```

---

## Módulos Operativos (`7/7`)

| ID | Slug (`modulos.json`) | Carpeta en `datos/` | Alcance Funcional |
|---|---|---|---|
| `01` | `conciliacion_bancaria` | `01_Conciliacion_Bancaria` | Pipeline de 4 etapas (ERP vs extracto multientidad: Galicia, Comafi, Macro, Nación, Santander), segregación operativos/impuestos, conciliador en `Decimal` con *Leave-k-Out*, auditoría PDF y reporte Excel de 6 solapas. |
| `02` | `conciliaciones_mp` | `02_Conciliaciones_MP` | Arquitectura modular en **6 subpaquetes acíclicos** (`ingesta_mp/`, `ingesta_visa/`, `tiendas/`, `billetera_mp/`, `envios/`, `visa_varios/`): cruce de tiendas e-commerce, billetera MP / carteras, fletes y extractos PDF Visa. |
| `03` | `facturas_proveedores` | `03_Facturas_Proveedores` | Ingesta de PDFs de proveedores (Andreani, dLocal, Linkedstore, Mercado Libre) con `pypdf`, normalización decimal (`Decimal`), deduplicación fiscal por `(PV, Tipo, Nro, CAE)`, archivo cronológico y control de pendientes contra ERP. |
| `04` | `subdiarios_iva` | `04_Conciliacion_Subdiarios_IVA` | Conciliación fiscal ARCA vs Libro IVA Compras y Ventas (mes individual o rango consolidado) y verificación de correlatividad cronológica de comprobantes. |
| `05` | `analytics_ecommerce` | `05_Analytics_Ecommerce` | **2 vistas integradas:** (1) *Contribución Marginal* (costeo evolutivo, consolidación de mayores de gastos con splits configurables, prorrateo dinámico de fletes y dashboard ejecutivo con gráficos) y (2) *Análisis de Ingresos* (segmentación B2B vs E-Commerce, productos y consolidado de 7 solapas). |
| `06` | `nivelacion_precios` | `06_Nivelacion_Precios_Web` | Actualización unificada por lotes en `Decimal` desde maestro de equivalencias y lista de costos, despacho por plataforma (`mercadolibre`, `tiendanube`, `woocommerce`), comparativa de spread e importables listos por tienda. |
| `07` | `etiquetas_zpl` | `07_Conversor_Etiquetas_ZPL` | Conversor de etiquetas térmicas ZPL de 2 a 3 columnas (29×20 mm) con previsualización PNG. |

---

## CLI Unificada (`python -m sr_backoffice`)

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

# Inspeccionar rutas efectivas resueltas en caliente
python -m sr_backoffice.core.paths
```

---

## Estructura del Proyecto y UX de `datos/` (Propuesta 1)

La estructura numerada de `datos/` (`1_Entrada`, `2_Resultados`, `3_Revisar`, `3_Maestros`) separa los insumos de trabajo del usuario de los archivos temporales, cachés y locks técnicos, que `core/paths.py` aísla automáticamente bajo `99_Sistema_No_Tocar/` (ver [DEC-007](docs/decisions/DEC-007-estructura-carpetas-usuario-no-tecnico-y-sistema-aislado.md)).

<details>
<summary><strong>Ver árbol completo del repositorio y carpetas de <code>datos/</code></strong></summary>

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
│   │   ├── negocio.example.json         # Plantilla para override local (`negocio.local.json`)
│   │   └── sanitizacion.example.json    # Plantilla pública de patrones privados para CI/tests
│   ├── scripts/_init_env.bat            # Resolución estricta de entorno `.venv` en 2 niveles y PYTHONPATH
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

</details>

---

## Configuración por Capas (Sistema, Usuario y Negocio)

La suite separa explícitamente las **rutas de proyecto**, las **preferencias personales de interfaz** y las **reglas de negocio**, garantizando cero datos privados en el repositorio público:

1. **Sistema / Proyecto (`core/paths.py`):** precedencia estricta `os.environ` > `.env` > `app/config/entorno.local.json` > `app/config/entorno.json` para `SR_DATA_DIR`, `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR` y `SR_DEMO_MODE` (plantillas [`.env.example`](.env.example) y [`entorno.example.json`](app/config/entorno.example.json)).
2. **Preferencias de Usuario Locales (`gui/theme.py`):** `GUI_THEME`, `GUI_DENSITY`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS`, `GUI_SIDEBAR_CATEGORIAS` y `GUI_MODULOS_ORDEN` se guardan por máquina en `%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json` sin alterar `modulos.json` (ver [DEC-010](docs/decisions/DEC-010-separacion-config-usuario-y-sistema.md) y [DEC-011](docs/decisions/DEC-011-ventana-responsiva-y-estilo-nativo-win32.md)).
3. **Reglas de Negocio (`core/config_negocio.py`):** *deep-merge* recursivo `app/config/negocio.json` ← `app/config/negocio.local.json` (o `SR_NEGOCIO_FILE`) para `erp`, `tiendas[]`, `logistica_y_otros_mp[]`, `proveedores[]`, `bancos` y `reglas_excepcionales` (plantilla [`negocio.example.json`](app/config/negocio.example.json), ver [DEC-006](docs/decisions/DEC-006-configuracion-negocio-declarativa-y-publicacion-incremental.md)).

---

## Instalación y Desinstalación en Windows (Detalle)

<details>
<summary><strong>Auto-instalación con <code>Iniciar_App.bat</code> / <code>Instalar_Entorno.bat</code></strong></summary>

- Si aún no existe un entorno virtual `.venv`, `Iniciar_App.bat` ejecuta automáticamente **`Instalar_Entorno.bat --no-pause`** y luego inicia la interfaz gráfica.
- **Destino principal (automático):** `%LOCALAPPDATA%\sr-backoffice-suite\.venv` en disco local `C:\` (evita ejecutar Python a través de una unidad de red y previene colisiones entre PCs).
- **Fallback automático:** si no se puede crear/escribir en `%LOCALAPPDATA%`, instala automáticamente en `.\.venv` dentro de la carpeta del proyecto.
- El instalador busca `uv` en `PATH` o `%LOCALAPPDATA%\sr-backoffice-suite\tools\uv.exe`; si no está disponible, descarga `uv` en modo portable sin permisos de administrador (`UV_NO_MODIFY_PATH=1`) y aprovisiona Python 3.12 + dependencias (`uv venv --python 3.12` + `uv pip install -e ./app`). Como alternativa ante falta de `uv`, incluye fallback estándar a `python -m venv` / `py -3 -m venv` + `pip install -e ./app`.
- Al iniciar, `app/scripts/_init_env.bat` trabaja **100% sobre `.venv` aislado** en orden estricto:
  1. `%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe`
  2. `%DIR_SUITE%\.venv\Scripts\python.exe`

</details>

<details>
<summary><strong>Desinstalación y limpieza segura en 3 niveles (<code>Desinstalar_Entorno.bat</code>)</strong></summary>

Ejecutar **`Desinstalar_Entorno.bat`** y elegir entre los 3 escenarios incrementales (`[0]` cancela):

- **`[1]` Borrar entorno local (`.venv`, `tools` y `user_prefs.json`) solo en esta máquina:** elimina `%LOCALAPPDATA%\sr-backoffice-suite\` conservando el repositorio, `app\config\*.local.json` y `datos/`.
- **`[2]` Limpiar proyecto como recién clonado (incluye `[1]`):** borra además `.venv`, `.uv_tools`, `datos\99_Sistema_No_Tocar\_cache`, `__pycache__`, `.pytest_cache`, `*.egg-info`, `build` y `dist`, manteniendo intactos `datos\01..07`, `.env` y `app\config\*.local.json`.
- **`[3]` Desinstalar completamente con backup `.zip` previo (incluye `[1]` + `[2]`):** requiere escribir `ELIMINAR`, crea y verifica un backup `.zip` fuera del repositorio (Escritorio o carpeta padre) con `datos\01..07`, `.env` y `app\config\*.local.json` junto a una guía `.txt` de reinstalación, y solo tras verificar el `.zip` elimina la carpeta del proyecto.

</details>

---

## Calidad, Pruebas y Blindaje

- **105 pruebas automatizadas (`pytest`):** ejecutadas 100% en `tmp_path` sin tocar `datos/` ni archivos productivos.
- **7/7 datasets DEMO sintéticos (`app/examples/`):** validados extremo a extremo con `core/golden_master.py` a tolerancia `$0.00` / 0 diferencias en modo público (`app/config/negocio.json`), más pruebas dedicadas de parametrización custom vía `SR_NEGOCIO_FILE`.
- **Blindaje anti-fugas (`app/tests/test_sanitizacion_publica.py`):** auditoría permanente sobre los **7/7 módulos**, sus datasets DEMO, tabs GUI, scripts, configuración, tests y documentación (`0` fugas).

---

## Documentación e Ingeniería

- [AI_WORKFLOW.md](AI_WORKFLOW.md) — Metodología viva de ingeniería asistida por IA (ciclo de 2 sesiones, salvaguardas y gobernanza).
- [AGENTS.md](AGENTS.md) — Reglas arquitectónicas, invariantes de dominio y comandos obligatorios para agentes y colaboradores.
- [CHANGELOG.md](CHANGELOG.md) — Historial de versiones (*Keep a Changelog* + *SemVer*).
- [docs/decisions/README.md](docs/decisions/README.md) — Registro de decisiones arquitectónicas (`DEC-001` a `DEC-012`).
- [docs/case-studies/README.md](docs/case-studies/README.md) — Vitrina curada de casos de estudio técnicos.
