# Guía para Agentes y Colaboradores (`AGENTS.md`)

Esta guía define las reglas arquitectónicas, invariantes de dominio y comandos de verificación obligatorios para cualquier colaborador humano o agente de IA que trabaje en **SR BackOffice Suite**.

Para el marco metodológico completo (sesiones de diseño/ejecución y gobernanza), consultar [AI_WORKFLOW.md](AI_WORKFLOW.md).

---

## 1. Mapa del Repositorio

```text
sr-backoffice-suite/
├── Iniciar_App.bat                  # Lanzador mínimo de escritorio (Windows, ASCII + CRLF)
├── Instalar_Entorno.bat             # Instalador 1-clic de entorno aislado `.venv` + `uv` (Windows, ASCII + CRLF)
├── Desinstalar_Entorno.bat          # Desinstalador incremental seguro 3 escenarios + backup `.zip` (Windows, ASCII + CRLF)
├── .env.example                     # Plantilla de variables de entorno locales
├── app/
│   ├── pyproject.toml               # Metadatos del paquete (`sr-backoffice-suite`, src layout)
│   ├── config/
│   │   ├── modulos.json             # Registro declarativo de los 7 módulos (slug inmutable)
│   │   ├── entorno.json             # Defaults versionables de entorno
│   │   └── entorno.example.json     # Plantilla para override local (`entorno.local.json`)
│   ├── scripts/_init_env.bat        # Detección de Python local/portable y PYTHONPATH
│   ├── src/sr_backoffice/
│   │   ├── __main__.py              # CLI unificada: `python -m sr_backoffice {gui,sync,list,run}`
│   │   ├── core/                    # Rutas, sync 2 fases, Decimal, estilos/writer Excel, Golden Master
│   │   ├── services/                # `TaskRunner`, `ServiceResult` y catálogo tipado `registry.py`
│   │   ├── gui/                     # Interfaz modular NiceGUI (`app`, `state`, `scanners`, `components/`, `tabs/`)
│   │   └── <7 módulos de negocio>/  # Motores contables, fiscales, e-commerce, precios y ZPL
│   ├── examples/                    # 7 datasets DEMO sintéticos (input/ + expected/)
│   └── tests/                       # Suite pytest aislada en tmp_path
├── datos/                           # Almacenamiento vertical operativo (ignorado por Git salvo .gitkeep)
└── docs/
    ├── decisions/                   # Registros de decisiones arquitectónicas (DEC-XXX)
    └── case-studies/                # Casos de estudio curados (máx. 2)
```

---

## 2. Invariantes de Dominio (No Negociables)

1. **Precisión contable exacta (`Decimal`):**
   - Todo cálculo financiero o fiscal nuevo debe utilizar `Decimal` con redondeo explícito `ROUND_HALF_UP` al centavo mediante `app/src/sr_backoffice/core/decimal_utils.py`.
   - Evitar introducir aritmética monetaria nueva sobre `float` binario.
2. **Deduplicación estricta de comprobantes fiscales:**
   - La identidad única de un comprobante fiscal se resuelve por la tupla `(Punto_Venta, Tipo_Comprobante, Numero_Comprobante, CAE)`.
   - No relajar ni reemplazar esta clave compuesta al procesar facturas o subdiarios.
3. **Resiliencia ante bloqueos de archivos en Windows:**
   - Al guardar reportes `.xlsx`, contemplar explícitamente `PermissionError` (archivo abierto en Excel) sin corromper salidas existentes ni perder trazabilidad.
4. **Sistema corporativo de estilos y escritura Excel:**
   - Reutilizar `app/src/sr_backoffice/core/estilos_excel.py` y `app/src/sr_backoffice/core/excel_writer.py` para cualquier reporte `.xlsx`. No crear estilos ad-hoc duplicados.

---

## 3. Convenciones de Plataforma y Stack

### 3.1 Rutas Dinámicas y Configuración Externa

- **Cero rutas absolutas hardcodeadas:** toda resolución de carpetas pasa por `app/src/sr_backoffice/core/paths.py` consultando por `slug` técnico inmutable definido en `app/config/modulos.json`.
- **Precedencia estricta de configuración de sistema/proyecto** (de mayor a menor prioridad, reservada para `SR_DATA_DIR`, `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`, `SR_DEMO_MODE`):
  ```text
  1. os.environ (variables del sistema operativo)
  2. .env en la raíz del repositorio (ignorado por Git)
  3. app/config/entorno.local.json (ignorado por Git)
  4. app/config/entorno.json (defaults versionables)
  ```
- **Configuración de usuario local (GUI):** las preferencias personales (`GUI_THEME`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS`, `GUI_SIDEBAR_CATEGORIAS`, `GUI_MODULOS_ORDEN`) se persisten por máquina en `%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json` vía `gui/theme.py` (`get_user_prefs_path()`, override `SR_USER_PREFS_FILE` para tests en `tmp_path`, fallback `app/config/user_prefs.local.json`), con migración automática one-shot desde `entorno.local.json` y sin modificar `app/config/modulos.json` (ver `DEC-010`).
- Para auditar de qué capa proviene cada valor de entorno, utilizar `cargar_entorno_con_origen()` en `core/paths.py`.

### 3.2 Capa de Servicios y CLI

- Toda ejecución de procesos de negocio desde la interfaz gráfica o desde línea de comandos pasa por `app/src/sr_backoffice/services/runner.py` (`TaskRunner`, `ServiceResult`) y el catálogo tipado `app/src/sr_backoffice/services/registry.py`.
- Prohibido invocar subprocesos `.bat` desde la GUI o dispersar llamadas `importlib.import_module` en `gui/tabs/`.
- Operaciones de modificación física sobre `datos/` desde la GUI deben bloquearse mientras `TaskRunner.is_running` sea verdadero y mostrar vista previa *dry-run* antes de confirmar.

### 3.3 Interfaz Gráfica (NiceGUI 3.16+)

- Construir siempre el árbol de widgets dentro de `construir_interfaz()` y arrancar mediante `ui.run(root=construir_interfaz, ...)` en `app/src/sr_backoffice/gui/app.py`. Evitar widgets globales a nivel de módulo.
- Al ejecutar pruebas HTTP headless de NiceGUI en un subproceso lanzado desde `pytest`, limpiar previamente las variables de entorno `PYTEST_*` del entorno hijo para evitar colisiones internas con el modo testing de NiceGUI.
- Mantener la modularidad de `gui/`: separar estado (`state.py`), escaneo de archivos (`scanners.py`), componentes reutilizables (`components/`) y vistas por módulo (`tabs/`).

### 3.4 Scripts Batch (Windows)

- Los únicos scripts `.bat` del repositorio son el lanzador con auto-instalación `Iniciar_App.bat`, el instalador directo `Instalar_Entorno.bat`, el desinstalador incremental `Desinstalar_Entorno.bat` y el inicializador `app/scripts/_init_env.bat`.
- `app/scripts/_init_env.bat` resuelve Python exclusivamente desde entornos virtuales aislados en 2 niveles (`%LOCALAPPDATA%\sr-backoffice-suite\.venv\Scripts\python.exe` → `%DIR_SUITE%\.venv\Scripts\python.exe`), sin fallback a Python del sistema ni `000_Python_Portable`, y devuelve `exit /b 1` sin `pause` para permitir la auto-instalación desde `Iniciar_App.bat`.
- Todos los scripts `.bat` deben guardarse en **ASCII puro** y con saltos de línea **CRLF** para evitar problemas de codificación en `cmd.exe`.

---

## 4. Seguridad, Pruebas y Verificación Obligatoria

### 4.1 Protección de Datos

- Nunca commitear archivos reales en `datos/`, planillas o PDFs productivos fuera de `app/examples/`, archivos `.env`, ni `app/config/entorno.local.json`.
- Toda prueba automatizada en `app/tests/` debe aislar escritura y lectura en `tmp_path` (nunca depender del contenido local de `datos/`).

### 4.2 Comandos de Verificación antes de Cerrar Cambios

```powershell
# Compilación de sintaxis
python -m compileall -q app/src/sr_backoffice

# Diagnóstico determinista de GUI (imports, rutas y escaneadores)
python -m sr_backoffice gui --check

# Suite completa de tests automatizados
python -m pytest app/tests -v
```

### 4.3 Política Documental

- **Decisiones estructurales:** documentar en [docs/decisions/](docs/decisions/README.md) siguiendo la convención `DEC-XXX-<breve-descripcion>.md` y actualizar el índice.
- **Historial:** registrar cambios relevantes en [CHANGELOG.md](CHANGELOG.md) bajo `## [Unreleased]`.
- **Regla Fail-Fast:** ante 2 fallos consecutivos en una validación determinista, detener la ejecución y reportar el error exacto antes de intentar cambios especulativos.

---

## 5. Estándar de Branching, Versionado (SemVer) y Commits

### 5.1 Estrategia de Ramas (`main ← dev ← feat/*`)

- **`main`:** siempre estable y desplegable. **Solo** recibe merges desde `dev` (releases) o desde `fix/*` (hotfixes urgentes). Cada merge en `main` lleva **1 tag de versión (`vX.Y.Z`)** y su Release en GitHub.
- **`dev`:** rama de integración continua. Acá se mergean las ramas `feat/*` y `refactor/*` a medida que se terminan. **No se crean tags en `dev`.**
- **`feat/<nombre>` / `refactor/<nombre>`:** salen siempre de `dev` y vuelven a `dev` con `git merge --no-ff`. (Para módulos grandes, 1 branch por entidad o sub-flujo).
- **`fix/<nombre>` (hotfix urgente):** sale de `main`, se mergea a `main` con tag de parche (`vX.Y.Z+1`) y luego se trae a `dev` con `git merge main`.

### 5.2 Versionado Semántico (`vMAYOR.MENOR.PARCHE` — a nivel Suite)

- **`MAYOR` (`v1.0.0`):** hito de madurez (suite completa operando en producción).
- **`MENOR` (`v0.X.0`):** release funcional nueva (uno o varios módulos/mejoras acumuladas en `dev`).
- **`PARCHE` (`vX.Y.Z`):** bugfix, hotfix o ajuste menor sobre la versión actual de `main`, sin importar a qué módulo pertenezca.

### 5.3 Seguimiento en `CHANGELOG.md` (*Keep a Changelog*)

- En `dev`, cada rama agrega sus cambios bajo **`## [Unreleased]`** (`Added` / `Changed` / `Fixed` / `Security`).
- Al cortar una versión (`dev → main`), se renombra `## [Unreleased]` a `## [X.Y.Z] - AAAA-MM-DD`, se abre un nuevo `## [Unreleased]` vacío arriba, se actualiza la versión en `app/pyproject.toml` y `app/src/sr_backoffice/gui/state.py`, y se crea el **tag únicamente sobre el merge commit de `main`**.

### 5.4 Convención de Idioma y Commits (Español Técnico + Conventional Commits)

- **Idioma del proyecto:** dominio, funciones de negocio, docstrings, comentarios, UI y documentación en **español**; inglés permitido en términos técnicos estándar (`runner`, `slug`, `payload`, `lock`, `dry_run`, `spec`), prefijos Conventional Commits y títulos *Keep a Changelog*.
- **Commits:** prefijo en inglés (`feat`, `fix`, `refactor`, `docs`, `test`, `chore`) + **mensaje en español**.
- **Sin enumeraciones internas:** prohibido incluir códigos internos de planificación en commits y merges; el historial público debe entenderse solo.
- **Features:** título + cuerpo breve con 3–5 bullets (`-m "título" -m "- ..."`).
- **Fixes chicos:** 1 sola línea.
- **Merges:** `Merge branch '<rama>' into <dev|main>: <resumen funcional en español>`.

```bash
# Ejemplo feature hacia dev
git commit -m "feat(gui,core): agregar seccion de mapeos y maestros de equivalencias" -m "- Persistir overrides en negocio.local.json preservando otras claves
- Agregar helpers de tabla vigente y diff minimo
- Sumar pruebas aisladas y actualizar CHANGELOG.md"
git push -u origin feat/maestros-equivalencias-ui

git checkout dev
git merge --no-ff feat/maestros-equivalencias-ui -m "Merge branch 'feat/maestros-equivalencias-ui' into dev: incorporar editor visual de mapeos y equivalencias"
git push origin dev

# Ejemplo release dev -> main (único momento donde se crea el tag)
git checkout main
git merge --no-ff dev -m "Merge branch 'dev' into main: release v0.3.0"
git tag -a v0.3.0 -m "Release v0.3.0"
git push origin main --follow-tags
```
