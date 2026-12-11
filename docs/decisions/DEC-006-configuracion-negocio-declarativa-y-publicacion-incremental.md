# DEC-006 — Configuración Declarativa de Negocio (`negocio.json`) y Publicación Incremental

- **Estado:** Aceptada
- **Fecha:** 2026-12-07
- **Alcance:** `core/config_negocio.py`, `core/erp_compras.py`, `core/paths.py`, `app/config/negocio*.json`, `app/scripts/_init_env.bat`, `app/tests/test_sanitizacion_publica.py`

## 1. Contexto
Para publicar **SR BackOffice Suite** en un repositorio público sin exponer marcas comerciales, nombres de ERP propietarios, cuentas contables, CUITs reales ni reglas excepcionales de una operación específica —y al mismo tiempo preservar paridad contable exacta (`$0.00`) en entornos productivos locales— era necesario desacoplar los parámetros de negocio del código fuente.

Adicionalmente, persistían restos del entorno local original (variables de entorno legacy de datos/directorio padre, comentarios con rutas absolutas locales y rutas de sandbox en `entorno.json`) que debían generalizarse antes del primer push público.

## 2. Decisión
1. **Capa declarativa `core/config_negocio.py`:**
   - Se introduce `app/config/negocio.json` (genérico, versionable) y `app/config/negocio.example.json` como plantilla documentada.
   - Los overrides privados de cada organización viven exclusivamente en `app/config/negocio.local.json` (ignorado por `.gitignore` vía `*.local.json`) o en un archivo externo indicado por `SR_NEGOCIO_FILE` (útil para pruebas aisladas en `tmp_path`).
   - `core/config_negocio.py` aplica un **deep-merge recursivo** (`negocio.json` ← `negocio.local.json` / `SR_NEGOCIO_FILE`) con caché en memoria, `recargar_negocio()` y getters tipados (`get_erp_config`, `get_tiendas`, `get_tienda`, `get_proveedores`, `get_bancos_config`, `get_reglas_excepcionales`).
2. **Desacople progresivo de ERP en `core/`:**
   - Se crea `core/erp_compras.py` (`leer_erp`, `parse_erp_comp`, `clean_cuit`) y alias neutros en `core/comprobantes.py` (`MAPEO_TIPO_ERP_A_FISCAL`, `CANONICO_A_ERP_PROV`).
   - El shim de compras legacy se reduce a un puente mínimo de retrocompatibilidad temporal hasta completar la migración de `subdiarios_iva` y `facturas_proveedores`.
3. **Estandarización de entorno:**
   - La variable de entorno de datos raíz se estandariza como `SR_DATA_DIR` en toda la plataforma (`.env.example`, `entorno*.json`, `core/paths.py`, `gui/tabs/tab_config.py`, ejemplos y `app/tests/`).
   - `app/config/entorno.json` se alinea con valores genéricos portables; los overrides de sandbox quedan en `app/config/entorno.local.json`.
   - `app/scripts/_init_env.bat` usa `DIR_PARENT`, elimina rutas locales en comentarios y se guarda en ASCII puro + CRLF.
4. **Publicación incremental blindada por tests:**
   - Se incorpora `app/tests/test_sanitizacion_publica.py`, que audita automáticamente el `ALCANCE_SANITIZADO` (Core, docs, configuración pública, scripts y módulos ya migrados como `etiquetas_zpl`) y falla ante cualquier fuga de datos privados o rutas locales.

## 3. Alternativas Consideradas
- **Hardcodear alias por código o ramas separadas (`public` vs `private`):** descartado por alto riesgo de divergencia y costo de mantenimiento al sincronizar parches.
- **Publicar los 7 módulos en un solo mega-PR sin guardas automáticas:** descartado por riesgo de filtrar identificadores privados; el enfoque incremental (`G1.0` → `G1.7`) permite auditar y publicar módulo por módulo con `test_sanitizacion_publica.py` expandiéndose en cada paso.

## 4. Consecuencias
- **Positivas:** un único código base soporta tanto el modo público/demo genérico como cualquier despliegue productivo mediante `negocio.local.json`, manteniendo paridad `$0.00`.
- **Reglas a respetar:** todo nuevo parámetro específico de empresa (ERP, tienda, cuenta, CUIT o excepción puntual) debe declararse en `negocio.json`/`negocio.local.json` y consumirse vía `core/config_negocio.py`, nunca hardcodearse en `app/src/`.

## 5. Evidencia en Código
- `app/src/sr_backoffice/core/config_negocio.py`
- `app/src/sr_backoffice/core/erp_compras.py`
- `app/src/sr_backoffice/core/comprobantes.py`
- `app/src/sr_backoffice/core/paths.py`
- `app/config/negocio.json` y `app/config/negocio.example.json`
- `app/config/entorno.json`, `app/config/entorno.example.json` y `.env.example`
- `app/scripts/_init_env.bat`
- `app/tests/test_config_negocio.py` y `app/tests/test_sanitizacion_publica.py`
