import os
import sys
import pandas as pd
from pathlib import Path

from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

def procesar_carteras(mes, anio):
    path_carteras_in = obtener_ruta('movs_carteras')
    path_carteras_out = obtener_ruta('carteras_procesadas')
    os.makedirs(path_carteras_out, exist_ok=True)
        
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()

    posibles_archivos = [
        os.path.join(path_carteras_in, f"{anio_str}_{mes_str} - Movimientos Carteras.xlsx"),
        os.path.join(path_carteras_in, f"MovCarteras-{anio_str}-{mes_str}.xlsx"),
        os.path.join(path_carteras_in, f"MovCarteras-{anio_str}-{mes}.xlsx")
    ]

    file_carteras_raw = next((p for p in posibles_archivos if os.path.exists(p)), None)
    file_carteras_out = os.path.join(path_carteras_out, f"ProcesadoCarteras-{anio_str}-{mes_str}.xlsx")
    
    if not file_carteras_raw:
        print(f"  [ERROR] No existe el archivo original de carteras para el período {mes_str}/{anio_str}")
        return False
        
    try:
        df_raw = pd.read_excel(file_carteras_raw)
        
        # Filtrar filas válidas (que tengan fecha en formato dd-mm-yyyy en la primera columna)
        col_fecha = df_raw.iloc[:, 0].astype(str).str.strip()
        valid_rows = df_raw[col_fecha.str.match(r'^\d{2}-\d{2}-\d{4}$') == True].copy()
        
        if valid_rows.empty:
            print("  [AVISO] No se encontraron filas de datos válidas en carteras.")
            return False
            
        # Armar el DataFrame limpio
        df_clean = pd.DataFrame()
        df_clean['Fecha'] = valid_rows.iloc[:, 0].astype(str).str.strip()
        df_clean['Descripcion'] = valid_rows.iloc[:, 4].fillna('').astype(str).str.strip()
        
        entrada = pd.to_numeric(valid_rows.iloc[:, 6], errors='coerce').fillna(0)
        salida = pd.to_numeric(valid_rows.iloc[:, 7], errors='coerce').fillna(0)
        df_clean['Neto'] = entrada - salida
        
        df_clean.to_excel(file_carteras_out, index=False)
        return True
    except Exception as e:
        print(f"  [ERROR] al procesar carteras: {str(e)}")
        return False

if __name__ == "__main__":
    if len(sys.argv) == 3:
        success = procesar_carteras(sys.argv[1], sys.argv[2])
        sys.exit(0 if success else 1)
    else:
        print("Uso: python clasificar_carteras.py <MM> <AAAA>")
        sys.exit(1)
