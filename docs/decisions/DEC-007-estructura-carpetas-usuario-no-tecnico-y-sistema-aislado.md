# DEC-007 — Estructura de Carpetas para Usuario No Técnico (`Propuesta 1`) y Sistema Técnico Aislado

- **Estado:** Aceptada
- **Fecha:** 2026-12-09
- **Alcance:** `app/config/modulos.json`, `core/paths.py`, `core/sync_carpetas.py`, módulos publicados (`etiquetas_zpl`, `subdiarios_iva`, `facturas_proveedores`), `gui/`, `.gitignore` y `.gitattributes`

## 1. Contexto

El árbol inicial de carpetas dentro de `datos/<id>_<nombre>/` mezclaba subcarpetas operativas de negocio (`entrada/`, `resultados/`, `andreani/`, `_duplicados/`, `_error_revision/`) con directorios técnicos internos (`_cache/`, `.module_meta.json` visible en Windows) y dejaba libros Excel de salida en la raíz de `03_Facturas_Proveedores/`. Para usuarios no técnicos que operan desde el Explorador de Windows, esta mezcla generaba fricción y riesgo de borrado accidental de archivos técnicos.

Adicionalmente, las reglas `!datos/**/` y `!datos/**/.gitkeep` en `.gitignore` provocaban ruido de archivos `.gitkeep` no rastreados dentro de `datos/`, y faltaba un archivo `.gitattributes` estándar para normalizar finales de línea (`LF` en código y `CRLF` en scripts `.bat`/`.cmd`/`.ps1`) y declarar archivos binarios.

## 2. Decisión

Se adopta la **Propuesta 1** como contrato canónico del árbol `datos/`:

1. **Orden numerado uniforme por módulo en `app/config/modulos.json`:**
   - `1_Entrada/...` (o `1_Entrada_Lotes` en `nivelacion_precios`) para todos los insumos que deposita el usuario.
   - `2_Resultados/...` para todos los reportes y salidas generadas (incluyendo `Facturas_Proveedores_Lote_Actual.xlsx`, `Facturas_Proveedores_Pendientes_ERP.xlsx` y el acceso directo `Archivo_Cronologico (Acceso Directo).lnk` en `facturas_proveedores`).
   - `3_Revisar/{duplicados,error_revision}` en `facturas_proveedores`, `3_Maestros/listas_de_costos` en `analytics_ecommerce` y `3_Maestro` en `nivelacion_precios`.
2. **Aislamiento de archivos técnicos en `99_Sistema_No_Tocar/`:**
   - Se declara `"carpeta_sistema": "99_Sistema_No_Tocar"` en `app/config/modulos.json`.
   - `core/paths.py` redirige automáticamente cualquier consulta `get_path(slug, "_cache")` o `get_path(slug, "_cache/...")` hacia `datos/99_Sistema_No_Tocar/_cache/<slug>/...`.
   - `core/sync_carpetas.py` crea `datos/99_Sistema_No_Tocar/_cache/<slug>/` para cada módulo y aplica el atributo `FILE_ATTRIBUTE_HIDDEN` (`0x02`) a `.module_meta.json` en Windows.
3. **Compatibilidad neutra temporal para módulos pendientes (`G1.4..G1.7`):**
   - `core/paths.py` traduce automáticamente los prefijos neutros heredados (`entrada` → `1_Entrada`, `resultados` → `2_Resultados`, `maestros` → `3_Maestros`, `lotes` → `1_Entrada_Lotes`, `_maestro` → `3_Maestro`, `_duplicados` → `3_Revisar/duplicados`, `_error_revision` → `3_Revisar/error_revision`) sin introducir siglas privadas.
4. **Blindaje de `.gitignore` y estandarización de `.gitattributes`:**
   - `.gitignore` restringe `datos/` únicamente a `datos/*` y `!datos/.gitkeep`.
   - `.gitattributes` establece `* text=auto eol=lf`, `*.bat`/`*.cmd`/`*.ps1` en `eol=crlf` y marcado `binary` para planillas, PDFs, imágenes y accesos directos `.lnk`.

## 3. Alternativas Consideradas

- **Mantener `_cache/` dentro de cada módulo:** descartada porque expone carpetas técnicas al usuario final y aumenta el riesgo de alteración manual.
- **Migrar todos los módulos restantes en un solo paso gigante:** descartada para preservar la publicación incremental (`G1.4..G1.7`) manteniendo el 100% de la suite de regresión y los 7 ejemplos DEMO en `$0.00`.

## 4. Consecuencias

- Las carpetas de usuario quedan limpias y autoexplicativas (`1_Entrada`, `2_Resultados`, `3_Revisar`/`3_Maestros`), mientras los metadatos y cachés técnicos quedan ocultos o aislados en `99_Sistema_No_Tocar/`.
- Todos los nuevos módulos y migraciones futuras (`G1.4..G1.7`) deben consumir directamente las rutas numeradas canónicas (`1_Entrada`, `2_Resultados`, etc.) y delegar cachés vía `get_path(slug, "_cache/...")`.
- Cero archivos `.gitkeep` internos de `datos/` aparecen como `Untracked` en Git, y los scripts `.bat` preservan `CRLF` de forma determinista entre plataformas.

## 5. Evidencia en Código

- `app/config/modulos.json`
- `app/src/sr_backoffice/core/paths.py`
- `app/src/sr_backoffice/core/sync_carpetas.py`
- `app/src/sr_backoffice/etiquetas_zpl/formateador_zpl.py`
- `app/src/sr_backoffice/subdiarios_iva/{proc_compras,proc_ventas_arca,proc_correlatividad_ventas}.py`
- `app/src/sr_backoffice/facturas_proveedores/{run_facturas,proc_pendientes_erp}.py`
- `app/src/sr_backoffice/gui/scanners.py` y `app/src/sr_backoffice/gui/tabs/{tab_etiquetas_zpl,tab_subdiarios,tab_proveedores}.py`
- `.gitignore` y `.gitattributes`
- `app/tests/{test_core,test_config_externa,test_examples_demo,test_gui_check}.py`
