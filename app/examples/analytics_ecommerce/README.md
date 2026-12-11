# Ejemplo Sintético — `analytics_ecommerce` (Ingresos E-Commerce y Contribución Marginal)

- **Qué entra (`input/`):** 4 planillas sintéticas 100% ficticias para el período `2026-01` (cero SKUs, precios, clientes o CUITs reales):
  - `listas_de_costos/Costos-01-01-2026.xlsx`: 5 SKUs ficticios (`SKU-DEMO-01..05`) con `Id de producto` y `costo directo`.
  - `estad_prod_cf/26_01.xlsx`: 10 líneas de productos + flete en formato jerárquico ERP sobre 7 comprobantes PV 7 (6 facturas `FEB` + 1 nota de crédito `NCEB`) distribuidos en 3 tiendas por código de vendedor configurado en `app/config/negocio.json` (`7000` ML, `7001` TN, `7003` WC).
  - `mayor_gastos/mayor_plataformas-01_26.xlsx`: 5 asientos contables cubriendo Cargos y Comisiones (`621116.1` MERCALIBRE y LINKEDSTORE con split configurable vía `tiendas[].analytics.split_gastos`, 100% TN en modo público), Envíos (`621116.2` MELILOG y CORREOANDR con prorrateo dinámico `WC+TN`) y Publicidad (`621116.3` MERCALIBRE).
  - `subdiario_ventas_erp/2026_01 - subdiario ventas erp.xlsx`: 10 comprobantes combinando B2B General (2 FCE PV 3 + 1 FB PV 6 con CUIT de 11 dígitos para ejercitar reclasificación a General) y los 7 comprobantes E-Commerce PV 7 con DNI conciliando `$0.00` contra `26_01.xlsx`.
- **Qué transforma:**
  - **Sub-pipeline A (`run_ingresos.py`):** segmentación B2B vs E-Commerce (`prep_segmentar_ventas`), extracción de productos (`prep_productos_ecommerce`), unificación por comprobante/tienda (`prep_unificar_comprobantes`) y consolidado final de 7 solapas dinámicas por tienda (`out_reporte_ingresos`).
  - **Sub-pipeline B (`run_contribucion_marginal.py`):** costeo evolutivo (`in_extractor_costos`), consolidación de mayores de gastos (`proc_gastos_servicios`), prorrateo dinámico de envíos (`proc_datos_cm`) y libro ejecutivo con Dashboard + Gráficos + solapas por tienda (`ML`, `TN`, `WC` en modo público; `out_workbook_cm`, `out_dashboard_cm`, `out_hojas_cm`).
- **Qué sale (`expected/`):**
  - `26_01-26_01 - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx`
  - `2026_01_a_2026_01 - Resumen Costos TODAS.xlsx`
  *(Ambos validados 2/2 idénticos `$0.00` / 0 diferencias en modo público con `core/golden_master.py`).*

## Ejecución rápida de verificación

```powershell
# Copiar los 4 archivos de input/ a las carpetas correspondientes bajo $env:SR_DATA_DIR
# (3_Maestros/listas_de_costos, 1_Entrada/estad_prod_cf, 1_Entrada/mayor_gastos y subdiarios_iva/1_Entrada/erp)
$env:PYTHONPATH = "app/src"
$env:SR_NEGOCIO_FILE = "app/config/negocio.json"

python -m sr_backoffice.analytics_ecommerce.run_ingresos --desde 01/2026 --hasta 01/2026
python -m sr_backoffice.analytics_ecommerce.run_contribucion_marginal 01_26 01_26 TODAS

python -m sr_backoffice.core.golden_master "app/examples/analytics_ecommerce/expected/26_01-26_01 - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx" "datos/05_Analytics_Ecommerce/2_Resultados/ingresos/26_01-26_01 - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx" --tolerancia 0.00 --ignorar-timestamps
python -m sr_backoffice.core.golden_master "app/examples/analytics_ecommerce/expected/2026_01_a_2026_01 - Resumen Costos TODAS.xlsx" "datos/05_Analytics_Ecommerce/2_Resultados/contribucion_marginal/2026_01_a_2026_01 - Resumen Costos TODAS (DD_MM_AA).xlsx" --tolerancia 0.00 --ignorar-timestamps
```
