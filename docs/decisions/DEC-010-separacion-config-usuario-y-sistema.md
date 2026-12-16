# DEC-010 — Separación de Configuración de Usuario (`%LOCALAPPDATA%`) vs Configuración de Sistema (`app/config/`) y Fix `gui --check`

- **Estado:** Aceptada
- **Fecha:** 2026-12-16
- **Alcance:** `app/src/sr_backoffice/gui/` (`theme.py`, `state.py`, `app.py`, `scanners.py`, `tabs/tab_config.py`), `Desinstalar_Entorno.bat`, `app/tests/test_gui_check.py`

## 1. Contexto

Hasta `v0.2.2`, la suite persistía las preferencias personales de interfaz (`GUI_THEME`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS`, `GUI_SIDEBAR_CATEGORIAS`) dentro de `app/config/entorno.local.json` junto con las rutas operativas del proyecto (`SR_DATA_DIR`, `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`, `SR_DEMO_MODE`), y el cambio de orden visual de pestañas (`GUI #1..#7`) modificaba directamente `app/config/modulos.json` (archivo versionado en Git).

En escenarios de uso compartido en red (varias PCs accediendo al mismo repositorio):
1. Las preferencias visuales de un usuario pisaban a las de otro y ensuciaban `modulos.json` en Git.
2. El diagnóstico determinista `python -m sr_backoffice gui --check` exigía que *todas* las rutas devueltas por `resolver_todas_las_rutas_gui()` estuvieran contenidas dentro de `get_datos_root()`, provocando un falso fallo cuando `PROV_ARCHIVE_DIR` apuntaba a una carpeta compartida externa en red.

## 2. Decisión

Se adopta la separación explícita en **2 capas de configuración JSON** (`v0.2.3`):

1. **Configuración de Usuario (Local por PC):**
   - Archivo canónico: `%LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json` (resuelto mediante `get_user_prefs_path()` en `gui/theme.py`), con:
     - Override explícito `config_dir` (para tests aislados en `tmp_path`).
     - Override por variable de entorno `SR_USER_PREFS_FILE`.
     - Fallback multiplataforma `app/config/user_prefs.local.json` (ignorado por `*.local.json` en `.gitignore`) cuando `LOCALAPPDATA` no está definido.
   - Claves almacenadas: `GUI_THEME`, `GUI_SIDEBAR_MODE`, `GUI_SIDEBAR_SHOW_IDS`, `GUI_SIDEBAR_CATEGORIAS` y `GUI_MODULOS_ORDEN` (`{slug: orden_int}`).
   - **Migración automática one-shot:** al leer o escribir `user_prefs.json`, si aún no existe pero hay claves `GUI_*` en `app/config/entorno.local.json`, se copian automáticamente a `user_prefs.json` y se remueven de `entorno.local.json` preservando intactas todas las claves del proyecto.
2. **Configuración de Sistema / Proyecto (Compartida):**
   - `app/config/entorno.local.json` queda reservado exclusivamente para overrides de entorno del proyecto (`SR_DATA_DIR`, `PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`, `SR_DEMO_MODE`).
   - `app/config/modulos.json` gobierna la numeración física (`id`), nombres de carpeta y orden visual por defecto (`orden_gui`), pero el selector `GUI #1..#7` en `Configuración & Rutas` persiste el orden personal en `user_prefs.json` (`GUI_MODULOS_ORDEN`) sin modificar `modulos.json`. `Mover ID` y `Renombrar carpeta` siguen operando sobre `modulos.json` + disco.
3. **Visibilidad explícita de alcance en GUI (`gui/tabs/tab_config.py`):**
   - Las 4 secciones de `Configuración & Rutas` muestran badges explícitos de alcance (`Usuario (Local)` para Preferencias y Menú Lateral, `Usuario + Proyecto` para Módulos y Carpetas, y `Proyecto (app/config/)` para Rutas y Entorno Local).
4. **Distinción de rutas internas vs externas en `gui --check` (`gui/scanners.py`):**
   - Se separan `resolver_rutas_internas_gui()` (validación estricta de contención dentro de `get_datos_root()`) y `resolver_rutas_externas_gui()` (`PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR` y derivados como `prov_indice`), validando que las externas sean rutas resolubles sin exigir que residan dentro de `datos/`.
5. **Desinstalador local (`Desinstalar_Entorno.bat`):**
   - La opción `[1]` documenta explícitamente que elimina `%LOCALAPPDATA%\sr-backoffice-suite\` (`.venv`, `tools` y `user_prefs.json`), conservando repositorio, `app\config\*.local.json` y `datos/`.

## 3. Alternativas Consideradas

- **Guardar preferencias por usuario como `entorno.<usuario>.local.json` dentro de `app/config/`:** descartado porque sigue escribiendo archivos personales dentro de una carpeta compartida en red y complica la limpieza por máquina.
- **Desactivar la validación de contención de `gui --check`:** descartado porque la garantía de que los módulos internos nunca escriban fuera de `datos/` es una salvaguarda crítica; distinguir explícitamente rutas internas vs externas conserva el blindaje y elimina el falso positivo.

## 4. Consecuencias

- **Beneficios:** cero colisiones de tema/sidebar/orden entre usuarios en red, `modulos.json` no se ensucia al reordenar pestañas visualmente, migración transparente sin pérdida de preferencias previas y `Instalar_Entorno.bat` / `gui --check` en verde con `PROV_ARCHIVE_DIR` externo.
- **Trade-offs:** limpiar el entorno local con `Desinstalar_Entorno.bat` opción `[1]` también restablece las preferencias visuales locales del usuario en esa PC (comportamiento esperado y explicitado en el menú).
- **Reglas a futuro:** toda nueva preferencia personal de interfaz debe usar prefijo `GUI_` y persistirse vía `gui/theme.py` (`user_prefs.json`), nunca en `entorno.local.json` ni `modulos.json`.

## 5. Evidencia en Código

- `app/src/sr_backoffice/gui/theme.py`
- `app/src/sr_backoffice/gui/state.py`
- `app/src/sr_backoffice/gui/app.py`
- `app/src/sr_backoffice/gui/tabs/tab_config.py`
- `app/src/sr_backoffice/gui/scanners.py`
- `Desinstalar_Entorno.bat`
- `app/tests/test_gui_check.py`
