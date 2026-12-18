# DEC-013 — Motor Unificado de Subdiarios IVA (ARCA vs ERP) en `Decimal` y Reporte Opción A

- **Estado:** Aceptada
- **Fecha:** 2026-12-18
- **Alcance:** Módulo `subdiarios_iva`, capa `services/registry.py` y pestaña GUI `gui/tabs/tab_subdiarios.py`

## 1. Contexto
Hasta `v0.2.5`, la conciliación de Subdiarios IVA de Compras (`proc_compras.py`) y Ventas (`proc_ventas_arca.py`) mantenía dos implementaciones paralelas con diferencias estructurales:
- `proc_compras.py` operaba con aritmética `float`, no soportaba modo Rango multi-período ni lectura de `.csv` nativos de ARCA, y podía cruzar Facturas con Notas de Crédito del mismo `PV + Nro`.
- Ambas exportaban reportes de 6 solapas separadas que obligaban al operador a revisar 4 pestañas distintas para encontrar excepciones y no distinguían automáticamente percepciones/otros tributos, moneda extranjera (USD) ni comprobantes cargados en meses adyacentes.
- El checklist de `tab_subdiarios.py` buscaba archivos solo en el primer nivel (`iterdir()`), ignorando subcarpetas anuales (`2025/`, `2026/`), y mantenía el modo Rango de Compras deshabilitado (`Próximamente en F2`).

## 2. Decisión
Se reescribió desde cero el núcleo de conciliación de Subdiarios IVA (manteniendo intacto `proc_correlatividad_ventas.py` y su baseline DEMO) sobre tres componentes modulares compartidos:

1. **Insumos Unificados (`subdiarios_iva/in_insumos.py`):**
   - Búsqueda recursiva (`rglob`) en `1_Entrada/erp/` y `1_Entrada/arca/` con soporte nativo para `.xlsx`, `.xls` y `.csv` (autodetección de encoding y delimitador) y tolerancia a períodos históricos (`2026 07`, `2026_07`, `2026-07`, `07_2026`, `202607`, `<Emisor>_<Compras/Ventas>_AAAA_MM`).
   - Lectores unificados ARCA y ERP 100% en `Decimal` (`ROUND_HALF_UP` vía `core/decimal_utils.py`), conversión automática de moneda extranjera usando `Tipo Cambio` de ARCA como fuente de verdad y deducción de `otros_tributos = total - (neto + no_grav + exento + iva)`.
2. **Motor Contable Único (`subdiarios_iva/proc_motor_iva.py`):**
   - Cruce jerárquico en 3 niveles por `CUIT/DNI`: Nivel 1 (`CUIT + Familia/Tipo + PV + Nro`, evitando cruzar Factura con Nota de Crédito), Nivel 2 (`CUIT + PV + Nro` con distinto tipo → `[ALERTA TIPO]`) y Nivel 3 (`CUIT + Total ± tolerancia` → `[NRO DISTINTO]`), con tolerancia configurable default `Decimal("0.10")`.
   - Regla de fechas: mismo mes distinto día = `EXACTO` sin alerta; distinto mes (en mensual o cruce inter-período de rango) = matcheado con `[ALERTA MES] ARCA MM/AAAA vs ERP MM/AAAA`.
   - Regla USD: desvío > tolerancia sobre comprobante en moneda extranjera → `[ALERTA USD]`.
   - Validación separada de Total, Neto, IVA y Percepciones/Otros Tributos (`[DIF. PERCEPCIONES]`, `[DIF. IVA]`, `[DIF. NETO]`, `[DIF. TOTAL]`).
3. **Reporte Excel Opción A (`subdiarios_iva/out_reporte_iva.py`):**
   - **Mes individual (3 solapas):** `1_Resumen`, `2_Revisar` (todas las alertas, diferencias y pendientes juntas con autofiltro y `Fila <ERP>`, o 1 fila verde *"Sin discrepancias"*), `3_Exactos`.
   - **Rango multi-período:** `Resumen_Consolidado`, `Alertas_Interperiodo` y 1 solapa `AAAA_MM` por cada mes del rango.
   - Reutiliza estilos corporativos (`core/excel_writer.py`) y guardado resiliente ante `PermissionError` (`core/decimal_utils.py`).
4. **Fachadas, Servicio y GUI:**
   - `proc_compras.py` (sumando `conciliar_rango_compras`) y `proc_ventas_arca.py` actúan como fachadas delgadas retrocompatibles.
   - Se registra `subdiarios.compras_rango` en `services/registry.py`, se habilita el selector Rango `Desde/Hasta` en Compras en `gui/tabs/tab_subdiarios.py` (vía `ejecutar_tarea()` heredando el lock Multi-PC `DEC-012`), se unifica el checklist con `buscar_archivo_individual()` y se estandariza el prefijo protegido `AAAA_MM`.

## 3. Alternativas Consideradas
- **Parchear los dos motores por separado (`proc_compras.py` y `proc_ventas_arca.py`):** descartado por duplicación de lógica de cruce, inconsistencia `float` vs `Decimal` y costo de mantenimiento ante nuevas reglas fiscales.
- **Mantener 6 solapas en el reporte mensual:** descartado porque dispersaba excepciones accionables en 4 hojas separadas y dificultaba el control rápido mes a mes.

## 4. Consecuencias
- Un único núcleo contable en `Decimal` gobierna Compras y Ventas (mensual y rango), reduciendo superficie de bugs y garantizando paridad de criterios.
- Se regeneraron únicamente los baselines DEMO `2026_01 - Conciliacion Subdiario Compras.xlsx` y `2026_01 - Conciliacion Subdiario Ventas.xlsx` (sin modificar `2026_01 - Correlatividad Ventas.xlsx`).
- La suite `app/tests/test_subdiarios_iva.py` blinda en `tmp_path` todos los escenarios fiscales (CSV, subcarpetas, 3 niveles, percepciones, inter-período, USD y reportes Opción A).

## 5. Evidencia en Código
- `app/src/sr_backoffice/subdiarios_iva/in_insumos.py`
- `app/src/sr_backoffice/subdiarios_iva/proc_motor_iva.py`
- `app/src/sr_backoffice/subdiarios_iva/out_reporte_iva.py`
- `app/src/sr_backoffice/subdiarios_iva/proc_compras.py`
- `app/src/sr_backoffice/subdiarios_iva/proc_ventas_arca.py`
- `app/src/sr_backoffice/services/registry.py`
- `app/src/sr_backoffice/gui/state.py`
- `app/src/sr_backoffice/gui/scanners.py`
- `app/src/sr_backoffice/gui/tabs/tab_subdiarios.py`
- `app/tests/test_subdiarios_iva.py`
