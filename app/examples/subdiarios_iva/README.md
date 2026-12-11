# Ejemplo Sintético — `subdiarios_iva` (Conciliación ARCA vs ERP y Correlatividad Ventas)

- **Qué entra (`input/`):** 4 planillas sintéticas 100% ficticias bajo la convención oficial `<Emisor/Origen>_<Compras/Ventas>_<fecha>.xlsx` (cero CUITs, proveedores o clientes reales):
  - `ERP_Compras_2026_01.xlsx` + `ARCA_Compras_2026_01.xlsx` (9 comprobantes ARCA / 9 ERP): cubre los 5 escenarios de conciliación de Compras (`4` Exactos — FA, NCA, FB, FC —, `2` Diferencia en Montos por redondeo y percepción, `1` Coincide Monto con error de tipeo de comprobante, `2` Solo en ARCA y `2` Solo en ERP incluyendo resumen bancario `RCTAB`).
  - `ERP_Ventas_2026_01.xlsx` + `ARCA_Ventas_2026_01.xlsx` (8 comprobantes ARCA / 9 ERP): cubre los 5 escenarios de conciliación de Ventas (`5` Exactos, `1` Diferencia en Montos, `1` Coincide Monto con error de tipeo de comprobante, `1` Solo en ARCA, `2` Solo en ERP incluyendo `NDINT` interno PV `00000`), además de ejercitar la auditoría de correlatividad con **2 saltos de numeración** (`FACA 00003-00000105..00000106`) y **1 comprobante duplicado** (`FEB 00003-00000202`).
- **Qué transforma:**
  - `proc_compras.py`: lee el subdiario ERP vía `core.erp_compras.leer_erp`, normaliza tipos vía `core.comprobantes` y ejecuta matcheo jerárquico por CUIT (Nivel 1 Comprobante, Nivel 2 Monto).
  - `proc_ventas_arca.py`: concilia Ventas ARCA vs ERP con precisión `Decimal` y genera el dashboard corporativo de 6 solapas.
  - `proc_correlatividad_ventas.py`: audita secuencias, saltos, duplicados y cronología de fechas por serie/prefijo en ERP Ventas.
- **Qué sale (`expected/`):**
  - `2026_01 - Conciliacion Subdiario Compras.xlsx`
  - `2026_01 - Conciliacion Subdiario Ventas.xlsx`
  - `2026_01 - Correlatividad Ventas.xlsx`
  *(Todos validados 3/3 idénticos `$0.00` / 0 diferencias mediante `core/golden_master.py` usando la configuración genérica `app/config/negocio.json`).*

## Ejecución rápida de verificación

```powershell
# Copiar input/ERP_*.xlsx a datos/04_Conciliacion_Subdiarios_IVA/entrada/erp/
# y input/ARCA_*.xlsx a datos/04_Conciliacion_Subdiarios_IVA/entrada/arca/
python -m sr_backoffice run subdiarios.compras -- 01 2026
python -m sr_backoffice run subdiarios.ventas_arca -- --mes 01 --anio 2026
python -m sr_backoffice run subdiarios.correlatividad_ventas -- 01 2026 individual

python -m pytest app/tests/test_examples_demo.py -k subdiarios_iva -v
```
