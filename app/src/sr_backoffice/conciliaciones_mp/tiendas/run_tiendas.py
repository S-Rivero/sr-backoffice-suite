import os
import sys

from sr_backoffice.conciliaciones_mp.tiendas.in_pdf_externas import extraer_facturas_externas
from sr_backoffice.conciliaciones_mp.tiendas.in_pdf_facturasa import extraer_facturas_a
from sr_backoffice.conciliaciones_mp.tiendas.prep_comprobantes import unificar_comprobantes
from sr_backoffice.conciliaciones_mp.ingesta_mp.prep_movimientos import procesar_movimientos_mp
from sr_backoffice.conciliaciones_mp.tiendas.proc_tiendas import ejecutar_matcheo_tiendas_core
from sr_backoffice.conciliaciones_mp.tiendas.out_tiendas import generar_excel_tiendas
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def ejecutar_orquestador_tiendas(mes: str, anio: str, ignorar_facturas: str = "0", ignorar_movs: str = "0"):
    """
    Orquestador principal para la Conciliación de Tiendas E-Commerce vs Mercado Pago.
    """
    print("  - Parseando facturas externas PDF (si aplica)...")
    extraer_facturas_externas(mes, anio)

    print("  - Parseando Facturas A de Tiendas PDF...")
    extraer_facturas_a(mes, anio)

    print("  - Unificando comprobantes pendientes...")
    unificar_comprobantes(mes, anio, ignorar_facturas == "1")

    print("  - Clasificando y filtrando Mercado Pago...")
    procesar_movimientos_mp(mes, anio, ignorar_movs == "1")

    print("  - Ejecutando matcheo contable Tiendas vs MP...")
    datos_core = ejecutar_matcheo_tiendas_core(mes, anio)
    if datos_core:
        generar_excel_tiendas(datos_core, mes, anio)
        out_dir = obtener_ruta("matcheo_tiendas")
        print(
            f"  - Reporte generado en {os.path.join(out_dir, f'{anio}_{str(mes).zfill(2)} - Conciliacion Tiendas.xlsx')}"
        )
        return True

    print("[ERROR] Falló la conciliación de Tiendas.")
    return False


if __name__ == "__main__":
    mes_arg = sys.argv[1] if len(sys.argv) >= 2 else "07"
    anio_arg = sys.argv[2] if len(sys.argv) >= 3 else "2026"
    ign_f = sys.argv[3] if len(sys.argv) >= 4 else "0"
    ign_m = sys.argv[4] if len(sys.argv) >= 5 else "0"
    ejecutar_orquestador_tiendas(mes_arg, anio_arg, ign_f, ign_m)
