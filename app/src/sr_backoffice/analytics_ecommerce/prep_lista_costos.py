import os
import sys
from pathlib import Path

from sr_backoffice.core.paths import get_path
from sr_backoffice.analytics_ecommerce.in_extractor_costos import extraer_excel_a_json_mapeo

def main():
    directorio_costos = str(get_path("analytics_ecommerce", "3_Maestros/listas_de_costos"))
    ruta_json_salida = str(get_path("analytics_ecommerce", "3_Maestros/listas_de_costos/lista_de_costos.json"))
    
    col_clave = "Id de producto"
    col_valor = "costo directo"

    print("====================================================")
    print("   SKILL: PROCESAR LISTA DE COSTOS (EXCEL -> JSON)")
    print("====================================================")
    print(f"Carpeta origen: {directorio_costos}")
    print(f"Archivo JSON salida: {ruta_json_salida}")
    print(f"Columnas seleccionadas: '{col_clave}' -> '{col_valor}'")
    print("----------------------------------------------------")

    try:
        archivo_leido, total_registros = extraer_excel_a_json_mapeo(
            directorio_origen=directorio_costos,
            columna_clave=col_clave,
            columna_valor=col_valor,
            ruta_salida_json=ruta_json_salida
        )
        print("----------------------------------------------------")
        print(f"[OK] Proceso completado exitosamente.")
        print(f"[OK] Archivo procesado: {os.path.basename(archivo_leido)}")
        print(f"[OK] Total de productos procesados: {total_registros}")
        print("====================================================")
    except Exception as e:
        print(f"\n[ERROR] Ocurrio un error al procesar la lista de costos: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
