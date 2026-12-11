# Ejemplo Sintético — `facturas_proveedores` (Ingesta PDF, Archivo Cronológico y Pendientes ERP)

- **Qué entra (`input/`):** 4 PDFs sintéticos 100% ficticios (CUITs, CAEs y montos inventados, sin datos reales de la empresa) + 1 mini subdiario de compras ERP sintético (`erp_compras_demo_2026_01.xlsx` en formato de 12 columnas):
  - `andreani/demo_andreani_001.pdf` (`FACPA 04148-00000101`, ya cargada en el subdiario ERP demo) + `andreani/demo_andreani_001_copia.pdf` (copia duplicada para probar deduplicación a `_duplicados/`).
  - `linkedstore/demo_linkedstore_002.pdf` (`FACPA 0003-00000202`, pendiente en ERP, con percepción IIBB CABA).
  - `mercadolibre/demo_mercadolibre_003.pdf` (`FACPA 0011-00000303`, pendiente en ERP, con discriminación Neto Normal vs Neto ADS, Percepción IVA RG 2408 e IIBB CABA + Interior).
- **Qué transforma:** extrae campos fiscales con los parsers especializados (`in_pdf_{andreani,linkedstore,mercadolibre}`), normaliza con aritmética `Decimal`, deduplica por tupla fiscal `(PtoVenta, Tipo, NroComp, CAE)` descartando la copia a `_duplicados/`, archiva los 3 comprobantes únicos con nomenclatura ISO 8601 (`AAAA/AAAA-MM/AAAA_MM_DD-PROVEEDOR-TIPO-PV_NRO.pdf`) y cruza contra el subdiario ERP vía `core.erp_compras.leer_erp` (detectando 2 pendientes de 3).
- **Qué sale (`expected/`):** `Facturas_Proveedores_Lote_Actual.xlsx`, `Indice_Facturas_Proveedores.xlsx` y `Facturas_Proveedores_Pendientes_ERP.xlsx` (validados `$0.00` / 0 diferencias en modo público con `app/config/negocio.json`).

## Ejecución rápida de verificación

```bash
# Copiar input/{andreani,linkedstore,mercadolibre}/*.pdf a datos/03_Facturas_Proveedores/
# y input/erp_compras_demo_2026_01.xlsx a datos/04_Conciliacion_Subdiarios_IVA/entrada/erp/
python -m sr_backoffice.facturas_proveedores.run_facturas --dry-run --verbose
python -m sr_backoffice.facturas_proveedores.run_facturas --verbose
python -m sr_backoffice.core.golden_master app/examples/facturas_proveedores/expected/Facturas_Proveedores_Lote_Actual.xlsx datos/03_Facturas_Proveedores/Facturas_Proveedores_Lote_Actual.xlsx --tolerancia 0.00 --ignorar-timestamps
```
