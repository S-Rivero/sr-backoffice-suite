import os
import sys
from pathlib import Path

from sr_backoffice.conciliaciones_mp.ingesta_visa.prep_visa import procesar_preparacion_visa

def ejecutar_orquestador_visa(mes: str, anio: str):
    """
    Orquestador principal para la Preparación de resúmenes bancarios Visa (3.20.4 - Preparar Visa.bat).
    """
    print(f"\n====================================================")
    print(f"   ORQUESTADOR PREPARACION VISA ({mes}/{anio})")
    print(f"====================================================\n")

    return procesar_preparacion_visa(mes, anio)

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        ejecutar_orquestador_visa(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python run_preparar_visa.py <MM> <AAAA>")
