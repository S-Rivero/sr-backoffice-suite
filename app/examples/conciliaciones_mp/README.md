# Ejemplo Sintético — `conciliaciones_mp` (`02_Conciliaciones_MP`)

- **Qué entra (`input/`):** dataset **100% ficticio** del período `2026_01` (cero clientes, CUITs, operaciones ni montos reales) con los formatos nativos de Mercado Pago, Pago Nube, ERP y Carteras Bancarias bajo la configuración pública `app/config/negocio.json` (`MP_NETO`/`MP_RET`/`MP_COM`, `CF_GENERAL`, tiendas `ML`/`TN`/`WC`):
  - `reportes_mp/2026_01 - Reporte MP.xlsx`: 11 movimientos sintéticos cubriendo cobros **ML** (incluyendo 2 ítems consecutivos que se comprimen como `ML [Juntado]` + 1 cobro pendiente), **TN** (2 ventas), **WC** (2 ventas con prefijo `WEBSTORE`), pago logístico **Andreani** (`-$18.500,00`), **Transferencia** saliente (`-$120.000,00`) y gasto **VARIOS** sin contrapartida (`-$15.500,00`).
  - `pago_nube/2026_01 - PagoNube.csv`: 3 liquidaciones ficticias (`Cliente Demo Alpha/Beta/Gamma`, formato CSV `;`) + 1 fila `Retiro` (filtrada automáticamente).
  - `comprobantes_pendientes/2026_01 - Pendientes Tiendas.xlsx`: 10 comprobantes `CF_GENERAL` (vendedores `7000` ML, `7001` TN/Pago Nube, `7003` WC), incluyendo 1 factura pendiente sin cobro (`$19.900,00`).
  - `comprobantes_pendientes/2026_01 - Pendientes Proveedores.xlsx`: 2 facturas ficticias de `CORREO ANDREANI S.A. (DEMO)` (1 conciliada contra MP y 1 pendiente).
  - `movs_carteras/2026_01 - Movimientos Carteras.xlsx`: 5 movimientos de cartera bancaria (liquidaciones grupales exactas para `ML`, `TN` y `WC`, 1 transferencia 1-a-1 de `-$120.000,00` y 1 débito pendiente de `-$32.000,00`).
- **Qué sale (`expected/`):**
  - `2026_01 - Conciliacion Tiendas.xlsx` (solapas `Facturas A`, `Pago Nube`, `CFINAL`, `ANDREANI`, `Auditoria ML` y `VARIOS`)
  - `2026_01 - Conciliacion Billetera MP.xlsx` (solapas `Resumen Carteras`, `Pendientes_Consumidor_Final`, `Pendientes` y `Plantilla Pendientes`)
  - Ambos archivos fueron validados **2/2 idénticos (`$0.00` / 0 diferencias)** con `sr_backoffice.core.golden_master --tolerancia 0.00 --ignorar-timestamps`.

## Ejecución rápida de verificación

```powershell
# Ejecutar contra el dataset sintético usando un SR_DATA_DIR temporal y negocio.json público:
$tmp = Join-Path $env:TEMP "demo_conciliaciones_mp"
$ent = Join-Path $tmp "02_Conciliaciones_MP\1_Entrada"
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
foreach ($d in "reportes_mp","pago_nube","pdfs_visa","movs_carteras","comprobantes_pendientes","cancelados","facturas_a_tiendas","facturas_externas") {
    New-Item -ItemType Directory -Path (Join-Path $ent $d) -Force | Out-Null
}
Copy-Item "app\examples\conciliaciones_mp\input\*" $ent -Recurse -Force

$env:PYTHONPATH = "app\src"
$env:SR_DATA_DIR = $tmp
$env:SR_NEGOCIO_FILE = "app\config\negocio.json"

python -m sr_backoffice run mp.tiendas 01 2026
python -m sr_backoffice run mp.billetera 01 2026

python -m sr_backoffice.core.golden_master "app\examples\conciliaciones_mp\expected\2026_01 - Conciliacion Tiendas.xlsx" "$tmp\02_Conciliaciones_MP\2_Resultados\tiendas\2026_01 - Conciliacion Tiendas.xlsx" --tolerancia 0.00 --ignorar-timestamps
python -m sr_backoffice.core.golden_master "app\examples\conciliaciones_mp\expected\2026_01 - Conciliacion Billetera MP.xlsx" "$tmp\02_Conciliaciones_MP\2_Resultados\billetera_mp\2026_01 - Conciliacion Billetera MP.xlsx" --tolerancia 0.00 --ignorar-timestamps

Remove-Item Env:\SR_DATA_DIR -ErrorAction SilentlyContinue
Remove-Item Env:\SR_NEGOCIO_FILE -ErrorAction SilentlyContinue
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
```
