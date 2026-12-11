import os
import sys
import glob
from pathlib import Path

from sr_backoffice.core.paths import get_path
from sr_backoffice.analytics_ecommerce.proc_gastos_servicios import generar_analisis_gastos_servicios

def main():
    directorio_gastos = str(get_path("analytics_ecommerce", "1_Entrada/mayor_gastos"))
    archivo_salida_consolidado = os.path.join(directorio_gastos, "gastos_servicios_consolidado.xlsx")
    nombre_salida = os.path.basename(archivo_salida_consolidado).lower()

    print("====================================================")
    print("   SKILL: CONSOLIDACIÓN Y ANÁLISIS DE GASTOS DE SERVICIOS")
    print("====================================================")
    print(f"Carpeta origen: {directorio_gastos}")
    print(f"Archivo destino: {nombre_salida}")
    print("----------------------------------------------------")

    # Buscar todos los archivos .xls y .xlsx de entrada
    patron = os.path.join(directorio_gastos, "*.xls*")
    archivos_encontrados = glob.glob(patron)
    
    archivos_candidatos = []
    for f in archivos_encontrados:
        bname = os.path.basename(f).lower()
        # Ignorar archivo de salida, temporales y análisis previa individual
        if bname == nombre_salida:
            continue
        if bname.startswith("~$") or bname.startswith("_temp_") or bname.startswith("analisis_"):
            continue
        archivos_candidatos.append(f)

    if not archivos_candidatos:
        print(f"[ERROR] No se encontraron archivos de entrada '.xls/.xlsx' en: {directorio_gastos}")
        sys.exit(1)

    print(f"[INFO] Archivos de entrada encontrados: {len(archivos_candidatos)}")
    for a in archivos_candidatos:
        print(f"  - {os.path.basename(a)}")

    print(f"\n[PROCESANDO] Consolidando en {nombre_salida}...")
    try:
        ruta_resultado, total_movs = generar_analisis_gastos_servicios(
            ruta_archivo_entrada=archivos_candidatos,
            ruta_archivo_salida=archivo_salida_consolidado
        )
        print(f"\n====================================================")
        print(f"[OK] Consolidado generado con éxito: {os.path.basename(ruta_resultado)}")
        print(f"[OK] Movimientos únicos totales: {total_movs}")
        print("====================================================")
    except Exception as e:
        print(f"[ERROR] Error al generar el consolidado de gastos: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
