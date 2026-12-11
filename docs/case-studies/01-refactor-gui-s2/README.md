# Caso de Estudio 01 — Descomposición de la GUI Monolítica NiceGUI

- **Decisión asociada:** [DEC-003](../../decisions/DEC-003-gui-modular-nicegui-y-subdiarios-mix.md) (complementada por [DEC-004](../../decisions/DEC-004-capa-servicios-taskrunner-y-cli.md) y [DEC-005](../../decisions/DEC-005-config-externa-precedencia-y-panel-seguro.md))
- **Metodología aplicada:** Ciclo de 2 sesiones con validación determinista ([AI_WORKFLOW.md](../../../AI_WORKFLOW.md))
- **Alcance:** `app/src/sr_backoffice/gui/` y `app/tests/test_gui_check.py`

---

## 1. Problema y Contexto

Al iniciar la consolidación de la plataforma, toda la interfaz gráfica operativa de la suite residía en un único archivo monolítico (`gui_app.py`) de **~3.200 líneas (~119 KB)**. Ese acoplamiento generaba cuatro fricciones concretas:

1. **Responsabilidades mezcladas:** estado global, escaneadores de archivos en disco, consola de logs, cabecera, navegación y la lógica de los 7 módulos de negocio convivían en un mismo archivo.
2. **Acoplamiento visual a artefactos legacy:** varios botones y etiquetas de la interfaz exponían nombres de scripts `.bat` en lugar de conceptos operativos del dominio.
3. **Incompatibilidad con NiceGUI 3.16+:** la construcción de widgets a nivel de módulo chocaba con el ciclo de vida recomendado por las versiones recientes de NiceGUI (`ui.run(root=...)`).
4. **Dificultad para evolucionar UX por módulo:** cualquier ajuste en una pestaña (por ejemplo, Subdiarios IVA o Analytics E-Commerce) implicaba navegar miles de líneas y arriesgaba regresiones colaterales.

---

## 2. Diseño Previo Asistido por IA (Sesión 1)

Siguiendo el principio de *diseño antes que código*, no se inició el refactor dividiendo archivos al azar. En la Sesión de Diseño se evaluaron las alternativas de arquitectura y experiencia de usuario mediante una revisión visual previa de decisiones (comparando opciones lado a lado antes de tocar código) y se cerraron cuatro contratos explícitos:

1. **Taxonomía 1:1 con `modulos.json`:** cada módulo habilitado en `app/config/modulos.json` se ensambla dinámicamente como una pestaña propia mediante `TAB_BUILDERS`, respetando el orden visual (`orden_gui`) y el branding **SR BackOffice Suite** (*Operaciones, Finanzas & E-Commerce*).
2. **Vista unificada *Mix* en `Subdiarios IVA` (`tab_subdiarios.py`):** agrupar la conciliación de Compras y Ventas (incluyendo indicador para evolución multi-período futura) junto con la verificación de Correlatividad de Ventas en una vista coherente.
3. **Prioridad operativa en `Analytics E-Com` (`tab_analytics.py`):** posicionar **Contribución Marginal** como primera sub-pestaña y **Análisis de Ingresos** a continuación.
4. **Partición en 3 bloques cohesivos (`B1..B3`):** infraestructura base (`state`, `scanners`, `components`) → extracción de pestañas (`tabs/`) y ensamblador (`app.py`) → pruebas deterministas (`--check` + arranque HTTP headless).

---

## 3. Ejecución Continua y Hallazgos Reales Resueltos (Sesión 2)

Durante la ejecución continua sobre un único hilo (manteniendo el contexto y la coherencia entre los 18 archivos creados en el refactor original), la validación determinista por consola detectó y resolvió tres problemas técnicos reales:

### 3.1 Compatibilidad estricta con NiceGUI 3.16+

- **Hallazgo:** NiceGUI 3.16+ exige que el árbol de componentes se construya dentro de una función raíz pasada a `ui.run(root=construir_interfaz, ...)` en lugar de instanciar widgets en el nivel superior del módulo.
- **Resolución:** se encapsuló toda la construcción en `construir_interfaz()` dentro de [app/src/sr_backoffice/gui/app.py](../../../app/src/sr_backoffice/gui/app.py) y se dejó `gui/gui_app.py` como un shim de retrocompatibilidad de apenas `32` líneas.

### 3.2 Colisión de variables `PYTEST_*` en pruebas HTTP headless

- **Hallazgo:** al lanzar la GUI en modo `--no-browser --port <puerto>` dentro de un subproceso desde `pytest` para verificar respuesta HTTP `200`, NiceGUI detectaba variables de entorno `PYTEST_*` heredadas del proceso padre y alteraba su modo de arranque.
- **Resolución:** en [app/tests/test_gui_check.py](../../../app/tests/test_gui_check.py) se limpiaron explícitamente las variables `PYTEST_*` del diccionario de entorno del subproceso antes de levantar el servidor de verificación, logrando un test HTTP `200` determinista y reproducible.

### 3.3 Desacople progresivo de `importlib` dispersos

- **Hallazgo:** en una primera etapa las pestañas extraídas todavía resolvían los motores de negocio mediante `importlib.import_module` locales.
- **Resolución:** el diseño modular dejó la frontera limpia para que en la iteración siguiente ([DEC-004](../../decisions/DEC-004-capa-servicios-taskrunner-y-cli.md)) se reemplazaran todas las cargas dispersas por el catálogo tipado `services/registry.py` (`30` servicios) y el ejecutor thread-safe `TaskRunner`.

---

## 4. Resultados Medibles (Antes vs Después)

| Métrica | Antes (Monolito) | Después (Arquitectura Modular Actual) |
| :--- | :--- | :--- |
| Cantidad de archivos en `gui/` | `1` archivo (`gui_app.py`) | `18` en el refactor inicial / `19` actuales (con `config_dialogs.py`) |
| Tamaño del archivo más grande | `~3.200` líneas (`~119 KB`) | `426` líneas ([scanners.py](../../../app/src/sr_backoffice/gui/scanners.py)) |
| Tamaño máximo de una pestaña | Mezcladas en un solo archivo | `360` líneas (`tab_analytics.py`; resto entre `110` y `339` líneas) |
| Shim de retrocompatibilidad | N/A | `32` líneas (`gui_app.py`) |
| Referencias visibles `(.bat)` en UI | Múltiples botones/labels | `0` |
| Rutas absolutas hardcodeadas | Presentes en entorno legacy | `0` |
| Validación automatizada | Manual | `python -m sr_backoffice gui --check` OK + HTTP `200` + `50/50 pytest` PASS |

---

## 5. Lecciones Aplicables a Futuros Refactors

### Qué repetir
- **Cerrar decisiones de UX y fronteras de módulos antes de escribir código:** evitar mezclar decisiones de producto con decisiones de refactor técnico durante la sesión de ejecución.
- **Combinar diagnóstico sin servidor (`--check`) con smoke test HTTP real:** `--check` valida imports, rutas y escaneadores en menos de un segundo; el test HTTP confirma que el servidor NiceGUI realmente responde `200 OK`.
- **Conservar un shim temporal mínimo:** mantener `gui_app.py` (32 líneas) evitó romper invocaciones previas mientras se consolidaba la CLI unificada `python -m sr_backoffice gui`.

### Qué evitar
- **No asumir compatibilidad silenciosa de frameworks UI en pruebas:** verificar siempre el arranque real en subproceso limpio (sin variables heredadas de `pytest`).
- **No acoplar pestañas a detalles de ejecución de procesos:** centralizar toda invocación de lógica de negocio en la capa `services/` desde el primer día.
