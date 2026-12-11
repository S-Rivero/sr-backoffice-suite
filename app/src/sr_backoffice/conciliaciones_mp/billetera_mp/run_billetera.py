import os
import sys

from sr_backoffice.conciliaciones_mp.billetera_mp.prep_carteras import procesar_carteras
from sr_backoffice.conciliaciones_mp.billetera_mp.proc_billetera import ejecutar_matcheo_billetera_core
from sr_backoffice.conciliaciones_mp.billetera_mp.out_billetera import generar_excel_matcheo_billetera
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def ejecutar_orquestador_billetera(mes: str, anio: str):
    """
    Orquestador principal para la Conciliación de Billetera MP / Carteras.
    """
    print("  - Clasificando carteras bancarias MP...")
    procesar_carteras(mes, anio)

    print("  - Ejecutando matcheo contable Carteras vs MP...")
    datos_core = ejecutar_matcheo_billetera_core(mes, anio)
    if datos_core:
        generar_excel_matcheo_billetera(datos_core, mes, anio)
        out_dir = obtener_ruta("matcheo_billetera")
        mes_str = str(mes).zfill(2)
        print(
            f"  - Reporte generado en {os.path.join(out_dir, f'{anio}_{mes_str} - Conciliacion Billetera MP.xlsx')}"
        )
        print(
            f"  - Plantilla independiente en {os.path.join(out_dir, f'{anio}_{mes_str} - Pendientes Billetera MP a Informar.xlsx')}"
        )
        return True

    print("[ERROR] Falló la orquestación Billetera MP.")
    return False


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        ejecutar_orquestador_billetera(sys.argv[1], sys.argv[2])
    elif len(sys.argv) == 2 and sys.argv[1] == "--test":
        ejecutar_orquestador_billetera("10", "2026")
    else:
        print("Uso: python run_billetera.py <MM> <AAAA>")
