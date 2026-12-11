# Ejemplo Sintético — `conciliacion_bancaria` (Conciliación Bancaria v2)

- **Qué entra (`input/`):** dataset 100% ficticio del período `2026-01` (cero datos, CUITs ni cuentas reales) con formato nativo de mayor bancario ERP + Extracto Banco Galicia CSV:
  - `2026_01-erp-galicia_demo.xlsx` (10 movimientos, saldo inicial `$1.000.000,00`)
  - `2026_01-Movimientos-Galicia_demo.csv` (15 movimientos, saldo inicial `$1.000.000,00`)
- **Escenarios cubiertos:**
  - **6 cruces operativos 1-a-1 exactos** (transferencias, eCheq por número de comprobante, pago de servicios, haberes y transferencia con ventana temporal `+1` día).
  - **1 cruce operativo 1-a-3 por fecha y concepto** (`$150.000,00` en ERP contra 3 transferencias en Banco).
  - **1 bloque fiscal/comisiones conciliado por fecha** (`$18.450,00` asiento global en ERP contra 4 débitos: Ley 25413, IIBB SIRCREB, Comisión de mantenimiento e IVA).
  - **2 partidas pendientes en ERP (en tránsito):** 1 cheque emitido (`-$64.000,00`) y 1 depósito (`+$95.000,00`).
  - **2 partidas pendientes en Banco (no contabilizadas):** 1 débito Ley 25413 (`-$3.150,00`) y 1 transferencia recibida (`+$22.500,00`).
  - **Cuadre matemático exacto:** `diferencia_conciliacion == $0.00` (`cuadre_exacto = True`).
- **Qué sale (`expected/`):** `2026-01 - Conciliacion_Galicia.xlsx` (libro corporativo con solapas `Resumen`, `Cruce Cara a Cara`, `Movimientos Completos`, `Pendientes ERP` y `Pendientes Banco`, validado `$0.00` en modo público con `app/config/negocio.json`).

## Ejecución rápida de verificación

```powershell
# Ejecutar contra el dataset sintético en modo público:
$env:PYTHONPATH = "app\src"
$env:SR_NEGOCIO_FILE = "app\config\negocio.json"
python -c "from pathlib import Path; from sr_backoffice.conciliacion_bancaria.in_erp import parsear_erp; from sr_backoffice.conciliacion_bancaria.in_banco_galicia import parsear_banco_galicia; from sr_backoffice.conciliacion_bancaria.proc_conciliador import conciliar_movimientos; from sr_backoffice.conciliacion_bancaria.out_reporte import generar_reporte_conciliacion; d = Path('app/examples/conciliacion_bancaria'); conc = conciliar_movimientos(parsear_erp(d/'input/2026_01-erp-galicia_demo.xlsx', banco='Galicia'), parsear_banco_galicia(d/'input/2026_01-Movimientos-Galicia_demo.csv', periodo='2026-01')); generar_reporte_conciliacion(conc, ruta_salida=d/'_salida_test.xlsx')"
python -m sr_backoffice.core.golden_master "app/examples/conciliacion_bancaria/expected/2026-01 - Conciliacion_Galicia.xlsx" "app/examples/conciliacion_bancaria/_salida_test.xlsx" --tolerancia 0.00 --ignorar-timestamps
```
