# DEC-004 — Capa de Servicios (`TaskRunner`, `ServiceResult`, `registry`) y CLI Unificada

- **Estado:** Aceptada
- **Fecha:** 2026-12-04
- **Alcance:** `app/src/sr_backoffice/services/`, `app/src/sr_backoffice/__main__.py`, `Iniciar_App.bat`

---

## 1. Contexto

Tras modularizar la interfaz gráfica ([DEC-003](DEC-003-gui-modular-nicegui-y-subdiarios-mix.md)), las pestañas todavía resolvían entrypoints de negocio mediante llamadas `importlib.import_module` dispersas y carecían de un contrato homogéneo para ejecución síncrona/asíncrona, control de concurrencia y captura unificada de logs. Al mismo tiempo, no existía una CLI unificada para operar los módulos sin abrir la interfaz gráfica.

---

## 2. Decisión

Introducir una capa dedicada de servicios (`app/src/sr_backoffice/services/`) y una CLI unificada (`python -m sr_backoffice`):

1. **Orquestador `TaskRunner` y contrato `ServiceResult` (`services/runner.py`):**
   - Control de concurrencia thread-safe (`threading.Lock` + propiedades `is_running` y `current_title`), rechazando ejecuciones superpuestas con código explícito `CONCURRENT_TASK_REJECTED`.
   - Soporte dual `run_sync()` (CLI / tests) y `run_async()` vía `asyncio.to_thread` (NiceGUI sin bloquear el event loop).
   - Captura thread-safe unificada de `stdout`, `stderr` y `logging.getLogger()` con limpieza garantizada de handlers en `finally` y retorno estructurado `ServiceResult(ok, titulo, duracion_seg, archivos_salida, resumen, error, data)`.
2. **Catálogo tipado de servicios (`services/registry.py`):**
   - Registro declarativo `SERVICIOS_REGISTRADOS` mediante dataclasses inmutables `ServiceSpec` cubriendo `30` servicios (`2` de `core` + `28` distribuidos en los 7 módulos de negocio), eliminando `importlib` dispersos en `gui/tabs/`.
3. **CLI unificada (`__main__.py`):**
   - Subcomandos estándar: `gui`, `sync`, `list` y `run <service_id> [--mes MM] [--anio AAAA] [--arg clave=valor ...]`.
   - Reducción de `Iniciar_App.bat` a un lanzador mínimo de escritorio que invoca `python -m sr_backoffice gui`.

---

## 3. Alternativas Consideradas

- **Invocar subprocesos Python o `.bat` por cada botón de la GUI:** descartada por penalización de arranque, pérdida de tipado en resultados y complejidad para cancelar o coordinar exclusión mutua.
- **Usar un broker de colas externo (Celery/Redis):** descartada por ser innecesariamente pesada para una suite de escritorio/estación local sin infraestructura de servidores.

---

## 4. Consecuencias

- **Positivas:** paridad total entre ejecución desde GUI y desde CLI; logs normalizados con timestamp y severidad (`INFO`, `WARN`, `ERROR`, `OK`); `TaskRunner.is_running` habilita bloqueos seguros para operaciones de administración en disco ([DEC-005](DEC-005-config-externa-precedencia-y-panel-seguro.md)).
- **Trade-offs:** el modelo de concurrencia es deliberadamente de **una tarea de negocio activa a la vez** por instancia de `TaskRunner`, priorizando integridad contable y evitando bloqueos simultáneos sobre archivos Excel en Windows.

---

## 5. Evidencia en Código

- [app/src/sr_backoffice/services/runner.py](../../app/src/sr_backoffice/services/runner.py) — Implementación de `TaskRunner`, `ServiceResult` y captura de streams/logging.
- [app/src/sr_backoffice/services/registry.py](../../app/src/sr_backoffice/services/registry.py) — Catálogo de `30` `ServiceSpec` y helpers `listar_servicios`, `obtener_servicio`, `resolver_callable`.
- [app/src/sr_backoffice/__main__.py](../../app/src/sr_backoffice/__main__.py) — CLI unificada (`gui`, `sync`, `list`, `run`).
- [app/tests/test_services.py](../../app/tests/test_services.py) — Pruebas automatizadas de `TaskRunner`, `registry` y CLI.
