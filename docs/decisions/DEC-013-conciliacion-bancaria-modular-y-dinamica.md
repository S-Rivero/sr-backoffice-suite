# DEC-013 — Conciliación Bancaria Modular, Enchufable y 100% Dinámica

- **Estado:** Aceptada
- **Fecha:** 2026-12-17
- **Alcance:** `core/config_negocio.py`, `core/sync_carpetas.py`, `app/config/{negocio,negocio.example,modulos}.json`, `conciliacion_bancaria/*`, `gui/{state,scanners,tabs/tab_bancos}.py`

## 1. Contexto

El módulo `conciliacion_bancaria` combinaba lógica genérica con múltiples puntos rígidos acoplados a entidades puntuales:

- `app/config/negocio.json`, `modulos.json` y `gui/scanners.py` incluían una entidad sin adaptador (`santander`) y listas fijas de bancos/períodos.
- `run_conciliador.py` mantenía un diccionario estático `REGISTRO_PARSERS_BANCO` y `in_banco_galicia.py` duplicaba parsing de decimales, fechas y ensamblado de totales fuera de `AdaptadorBancoBase`.
- `tool_buscador.py` y `tool_auditor_pdf.py` contenían condicionales por nombre de banco (`galicia`, `nacion`, `comafi`).
- `buscar_subset_leave_k_out()` en `proc_conciliador.py` devolvía el primer subconjunto encontrado dentro de `±tolerancia` sin garantizar optimalidad ni invarianza ante el orden de entrada.
- `gui/tabs/tab_bancos.py` tenía `_PERIODOS_CB` fijo, un botón específico para Comafi y textos fijos de entidades.

## 2. Decisión

Se rediseña el módulo bajo 5 principios (`D1..D5`):

1. **Genérico por defecto, adaptador Python solo ante excepciones (`D1`):**
   - Se crea `conciliacion_bancaria/registry_bancos.py` con `AdaptadorBancoPerfil(AdaptadorBancoBase)`, gobernado 100% desde `bancos.perfiles_extracto.<slug>` en `negocio*.json` (soportando tanto columna única `importe` como par separado `debito`/`credito`, cronología ascendente/descendente, encabezados dinámicos, exclusión de filas, `saldo_es_previo`, `filtrar_por_periodo` y `reglas_clasificacion_extra`).
   - Se incorpora un registro enchufable (`registrar_adaptador`, `obtener_adaptador`, `listar_adaptadores`, `obtener_extensiones_banco`) y un registro equivalente para auditores PDF (`REGISTRO_AUDITORES_PDF`, `registrar_auditor_pdf`, `soporta_auditoria_pdf`).
2. **Núcleo estándar unificado (`D2`):**
   - `in_banco_universal.py` centraliza redondeo contable `ROUND_HALF_UP` vía `core/decimal_utils.py`, `clasificar_movimiento_estandar()` y la preservación de `COLUMNAS_OPCIONALES_TRAZABILIDAD` en `ensamblar_extracto_bancario_universal()`.
   - `in_banco_galicia.py` migra a `AdaptadorBancoGalicia(AdaptadorBancoBase)` y los adaptadores de Comafi, Macro y Nación delegan la clasificación común al núcleo estándar.
3. **Determinismo estricto en `Leave-k-Out` y cruces (`D3`):**
   - `buscar_subset_leave_k_out()` evalúa de forma exacta (con bisección y poda) el óptimo lexicográfico `(k, abs(suma - delta_objetivo), tuple(str(i) for i in ids_ordenados))`.
   - `conciliar_movimientos()` ordena sistemáticamente `sorted(apo_unm)` / `sorted(ban_unm)` y desempata en `1A`/`1B` por `(diff_dias, abs_diff_importe, id_origen)`.
4. **Contrato dinámico de entidades con 100% retrocompatibilidad (`D4`):**
   - `core/config_negocio.py` expone `get_bancos_entidades()`, `get_banco_entidad()` y `get_bancos_perfiles_extracto()`, reconciliando automáticamente overrides legacy que solo definan `bancos.entidades_habilitadas`.
   - Se elimina `santander` de los archivos de configuración base; `modulos.json` deja solo `["1_Entrada", "2_Resultados"]` y `core/sync_carpetas.py` crea dinámicamente `1_Entrada/<slug>` para cada entidad habilitada.
   - `cfg_mapeador.py` soporta `bancos.mapeos_banco_extra` desde `negocio*.json`.
5. **GUI 100% dinámica (`D5`):**
   - `gui/state.py` elimina `BANCOS_BASE` y usa `"banco_sel": None`.
   - `gui/scanners.py` genera `cb_entrada_<slug>` dinámicamente en `resolver_rutas_internas_gui()` y escanea insumos usando `get_bancos_entidades()`, `obtener_extensiones_banco()` y `extraer_periodo_de_nombre()`.
   - `gui/tabs/tab_bancos.py` calcula períodos dinámicamente, reemplaza el botón fijo de Comafi por `"Auditar Resumen PDF"` reactivo a `soporta_auditoria_pdf(banco_sel)` pasando por `ejecutar_tarea()` (heredando el lock Multi-PC `DEC-012`), y muestra extensiones y guía dinámicas.

## 3. Alternativas Consideradas

- **Crear un archivo Python por cada nuevo banco:** descartado por generar código duplicado para extractos tabulares estándar y exigir despliegues para sumar entidades simples.
- **Reemplazar `entidades_habilitadas` sin capa de compatibilidad:** descartado porque rompería archivos `negocio.local.json` existentes en equipos operativos.

## 4. Consecuencias

- Incorporar un banco tabular estándar ya no requiere modificar código Python ni la GUI: basta declarar la entidad y su perfil en `negocio.local.json` o `SR_NEGOCIO_FILE`.
- Se mantiene paridad Golden Master `$0.00` en el dataset DEMO y compatibilidad total con los wrappers `parsear_banco_*()`.
- Los resultados de `Leave-k-Out` son 100% reproducibles e independientes del orden de entrada.

## 5. Evidencia en Código

- `app/src/sr_backoffice/core/config_negocio.py`
- `app/src/sr_backoffice/core/sync_carpetas.py`
- `app/config/negocio.json`, `app/config/negocio.example.json`, `app/config/modulos.json`
- `app/src/sr_backoffice/conciliacion_bancaria/in_banco_universal.py`
- `app/src/sr_backoffice/conciliacion_bancaria/registry_bancos.py`
- `app/src/sr_backoffice/conciliacion_bancaria/in_banco_{galicia,comafi,macro,nacion}.py`
- `app/src/sr_backoffice/conciliacion_bancaria/{cfg_mapeador,tool_buscador,tool_auditor_pdf,proc_conciliador,run_conciliador,out_reporte}.py`
- `app/src/sr_backoffice/gui/{state,scanners,tabs/tab_bancos}.py`
- `app/tests/test_bancos_modular.py`
