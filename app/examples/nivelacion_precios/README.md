# Ejemplo Sintético — `nivelacion_precios` (Nivelación Unificada de Precios Web)

- **Qué entra (`input/`):** mini-lote sintético `DEMO_L01` con 5 SKUs ficticios (`SKU-001`..`SKU-005`) + 1 combo sin SKU intacto: `maestro_equivalencias_demo.xlsx`, `lista_nueva_costos_demo.xlsx`, `export_mercadolibre_demo.xlsx` (hojas ocultas + escalón mayorista), `export_tiendanube_demo.csv` (incluye bulto x10 y producto con promo vigente) y `export_woocommerce_demo.csv`.
- **Qué transforma:** aplica aritmética `Decimal` exacta para unificar `max(Lista c/IVA, Piso TN, Piso WC)`, proyecta recargo `+10%` en Mercado Libre con nivelación de escalón mayorista a base web, recalcula bultos (`-10%`) en Tienda Nube y preserva intactos combos sin SKU y promociones vigentes con alertas ejecutivas.
- **Qué sale (`expected/`):** `comparativa_spread_web_demo.xlsx` (reporte gerencial de 7 solapas), `importar_mercadolibre_demo.xlsx`, `importar_tiendanube_demo.csv` y `importar_woocommerce_demo.csv` (validados `$0.00` en modo público `app/config/negocio.json`).

## Ejecución rápida de verificación

```bash
python -m sr_backoffice.nivelacion_precios.run_actualizar --test
python -m sr_backoffice.core.golden_master app/examples/nivelacion_precios/expected/importar_tiendanube_demo.csv <salida_tn.csv>
```
