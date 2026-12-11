# DEC-005 — Configuración Externa Portable con Precedencia y Panel GUI Seguro

- **Estado:** Aceptada
- **Fecha:** 2026-12-04
- **Alcance:** `.env.example`, `app/config/entorno.example.json`, `core/paths.py`, `core/sync_carpetas.py`, `gui/tabs/tab_config.py`, `gui/components/config_dialogs.py`

---

## 1. Contexto

Para operar la suite en múltiples entornos (desarrollo local, pruebas automatizadas, despliegues portables o futuros colaboradores) era necesario poder sobrescribir rutas operativas sin editar archivos versionados en Git. Asimismo, permitir mover o renombrar módulos desde la interfaz gráfica exigía mecanismos preventivos para evitar renombrados accidentales o colisiones mientras un proceso de negocio está escribiendo en `datos/`.

---

## 2. Decisión

1. **Configuración externa portable y sin dependencias extra:**
   - Publicar plantillas versionables [`.env.example`](../../.env.example) y [`app/config/entorno.example.json`](../../app/config/entorno.example.json), manteniendo `.env` y `app/config/entorno.local.json` estrictamente ignorados por Git.
   - Implementar un parser liviano de `.env` en `core/paths.py` (`_leer_dotenv`) y exponer `cargar_entorno_con_origen()` respetando precedencia determinista de mayor a menor prioridad:
     `os.environ` > `.env` > `app/config/entorno.local.json` > `app/config/entorno.json` > `default`.
2. **Panel GUI seguro de administración de módulos (`tab_config.py` + `components/config_dialogs.py`):**
   - Antes de mover o renombrar un módulo en disco, invocar funciones de simulación pura en `core/sync_carpetas.py` (`previsualizar_mover_modulo`, `previsualizar_renombrar_modulo`) y mostrar en un diálogo modal la vista previa *dry-run* de los cambios exactos de carpetas.
   - Bloquear cualquier operación de modificación física en disco mientras `TaskRunner.is_running` sea `True`, protegiendo procesos activos contra carreras sobre el sistema de archivos.

---

## 3. Alternativas Consideradas

- **Agregar `python-dotenv` como dependencia obligatoria:** descartada para mantener liviano el entorno portable offline cuando un parser de ~30 líneas cubre el subconjunto necesario de `.env` con soporte `utf-8-sig`, comentarios y comillas.
- **Aplicar reordenamientos y renombres en `tab_config.py` sin confirmación previa:** descartada por el alto riesgo operativo de desplazar carpetas activas sin visibilidad de cascada.

---

## 4. Consecuencias

- **Positivas:** cero secretos ni rutas locales en Git; diagnóstico transparente en la pestaña `Configuración & Rutas` indicando exactamente qué capa aportó cada variable; mutaciones sobre `datos/` auditables antes de confirmarse y protegidas contra concurrencia.
- **Trade-offs:** tras reordenar o renombrar módulos desde `tab_config.py`, la interfaz solicita recargar o reiniciar la sesión para reconstruir las pestañas dinámicas en el nuevo orden.

---

## 5. Evidencia en Código

- [.env.example](../../.env.example) y [app/config/entorno.example.json](../../app/config/entorno.example.json) — Plantillas portables de configuración externa.
- [app/src/sr_backoffice/core/paths.py](../../app/src/sr_backoffice/core/paths.py) — Parser `_leer_dotenv` y resolución con trazabilidad `cargar_entorno_con_origen`.
- [app/src/sr_backoffice/core/sync_carpetas.py](../../app/src/sr_backoffice/core/sync_carpetas.py) — Simuladores `previsualizar_mover_modulo` y `previsualizar_renombrar_modulo`.
- [app/src/sr_backoffice/gui/tabs/tab_config.py](../../app/src/sr_backoffice/gui/tabs/tab_config.py) y [app/src/sr_backoffice/gui/components/config_dialogs.py](../../app/src/sr_backoffice/gui/components/config_dialogs.py) — Panel de configuración y diálogos *dry-run* con bloqueo por concurrencia.
- [app/tests/test_config_externa.py](../../app/tests/test_config_externa.py) — Pruebas automatizadas de precedencia, `.env` y vistas previas *dry-run*.
