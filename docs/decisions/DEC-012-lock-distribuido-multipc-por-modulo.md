# DEC-012 — Lock Distribuido Multi-PC por Módulo y Sincronización Viva (`v0.2.5`)

- **Estado:** Aceptada
- **Fecha:** 2026-12-16
- **Alcance:** `app/src/sr_backoffice/core/process_lock.py`, `app/src/sr_backoffice/services/runner.py`, `app/src/sr_backoffice/gui/components/console.py`, `app/src/sr_backoffice/gui/components/header.py`, `app/src/sr_backoffice/gui/state.py`

## 1. Contexto

En despliegues reales sobre carpeta compartida en red (`SR_DATA_DIR`), dos o más usuarios pueden operar **SR BackOffice Suite** simultáneamente desde distintas PCs. Hasta `v0.2.4`, `TaskRunner` solo garantizaba exclusión mutua dentro del mismo proceso (`threading.Lock`), lo cual dejaba expuestos dos escenarios:

1. Dos PCs ejecutando el mismo módulo en paralelo podían pisar archivos temporales o sobrescribir reportes `.xlsx` en la misma carpeta de salida.
2. Cuando una PC remota terminaba un proceso, las demás sesiones abiertas no se enteraban hasta refrescar manualmente sus checklists o `Resultados Recientes`.

Por otro lado, un lock global único para toda la suite sería innecesariamente restrictivo: PC A debe poder ejecutar `conciliacion_bancaria` mientras PC B procesa `facturas_proveedores` en paralelo sin interferencias.

## 2. Decisión

Se implementa un mecanismo de **lock distribuido cooperativo por módulo** basado en archivos atómicos y sincronización pasiva en cabecera:

1. **Motor `core/process_lock.py`:**
   - Directorio técnico por defecto: `get_locks_dir()` → `datos/99_Sistema_No_Tocar/_locks/` (con parámetro explícito `locks_dir` para aislamiento total en `tmp_path`).
   - `ModuleFileLock(modulo, tarea, locks_dir=None, stale_seconds=30.0, heartbeat_interval=5.0)`:
     - Adquisición atómica vía `os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)` creando `<modulo>.lock` con payload JSON `{modulo, tarea, usuario, equipo, pid, inicio, heartbeat}`.
     - Hilo daemon de heartbeat cada `5s` que renueva el timestamp `heartbeat`.
     - Recuperación automática de locks *stale* (`> 30s` sin heartbeat): previene deadlocks permanentes ante cortes de energía o cierres forzados de proceso.
     - Ante colisión con un proceso vivo del mismo módulo, lanza `ModuleLockError(info)` con resumen legible `"Bloqueado por <usuario> en <equipo> (<tarea>)"`.
   - `listar_locks_activos(locks_dir=None, stale_seconds=30.0)`: consulta solo-lectura de locks vigentes (nunca crea carpetas ni modifica archivos).
2. **Integración retrocompatible en `services/runner.py`:**
   - `TaskRunner.run_sync` y `TaskRunner.run_async` incorporan el parámetro opcional `lock_modulo: Optional[str] = None`.
   - Si `lock_modulo` es `None`, el comportamiento previo permanece intacto.
   - Si otro proceso posee el lock activo del módulo, retorna `ServiceResult(ok=False, error="REMOTE_LOCK_ACTIVE", resumen="Bloqueado por <usuario> en <equipo> (<tarea>)", data=info)`.
3. **Integración GUI y sincronización viva (`console.py`, `header.py`):**
   - `crear_ejecutor_tareas()` deriva `lock_modulo` a partir del módulo activo y notifica al usuario con icono de candado ante `REMOTE_LOCK_ACTIVE`.
   - `header.py` ejecuta un `ui.timer(3.0, ...)` liviano que inspecciona `listar_locks_activos()` ignorando el PID/equipo local:
     - Si detecta locks remotos activos, actualiza la pill de estado a `🔒 <equipo> (<usuario>): <tarea>`.
     - Cuando los locks remotos se liberan, restaura la pill y dispara los callbacks `on_task_complete` para refrescar checklists y `Resultados Recientes` automáticamente.

## 3. Alternativas Consideradas

- **Lock global único para toda la suite:** descartado porque impediría el trabajo concurrente legítimo en módulos independientes (ej. Bancos y Proveedores).
- **Base de datos SQLite compartida en SMB o broker de mensajería (Redis/WebSockets):** descartado por complejidad operativa, dependencias externas y conocidos problemas de locking de SQLite sobre unidades de red Windows/SMB.
- **`msvcrt.locking` / `fcntl.flock`:** descartado por diferencias de semántica entre Windows SMB y POSIX y porque no expone metadata legible (usuario, equipo, tarea) para mostrar en la GUI.

## 4. Consecuencias

- **Beneficios:**
  - Cero colisiones de escritura en el mismo módulo entre múltiples PCs, manteniendo paralelismo real entre módulos distintos.
  - Cero deadlocks tras caídas abruptas gracias al heartbeat cada `5s` y expiración automática a los `30s`.
  - Visibilidad en tiempo real de actividad remota y refresco automático al finalizar procesos en otra PC.
  - 100% libre de dependencias externas y completamente testeable en `tmp_path`.
- **Trade-offs aceptados:**
  - Un proceso remoto detenido abruptamente libera su lock tras `30s` (latencia aceptable para operación administrativa).
  - La sincronización en cabecera utiliza polling liviano cada `3s` sobre archivos pequeños en `_locks/`.

## 5. Evidencia en Código

- `app/src/sr_backoffice/core/process_lock.py`
- `app/src/sr_backoffice/services/runner.py`
- `app/src/sr_backoffice/gui/components/console.py`
- `app/src/sr_backoffice/gui/components/header.py`
- `app/src/sr_backoffice/gui/state.py`
- `app/tests/test_process_lock.py`
