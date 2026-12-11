import os
import sys
from pathlib import Path

from sr_backoffice.conciliaciones_mp.visa_varios.proc_visa_varios import ejecutar_conciliacion_visa_varios

def ejecutar_orquestador_visa_varios(mes: str, anio: str):
    """
    Orquestador principal para Conciliación de Gastos Varios Visa (3.10.4 - Conciliar Visa Varios.bat).
    """
    print(f"\n====================================================")
    print(f"   ORQUESTADOR CONCILIACION VISA VARIOS ({mes}/{anio})")
    print(f"====================================================\n")

    return ejecutar_conciliacion_visa_varios(mes, anio)

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        ejecutar_orquestador_visa_varios(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python run_visa_varios.py <MM> <AAAA>")
