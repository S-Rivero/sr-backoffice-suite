import os
import sys
import re
import pandas as pd
from pathlib import Path

from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

COLUMNAS_PAGO_NUBE = [
    'Cliente', 'NumeroVenta', 'Fecha', 'MontoVenta',
    'TasaPagoNube', 'Impuestos', 'ValorNeto'
]

def leer_reporte_pagonube(mes: str, anio: str) -> pd.DataFrame:
    """
    Busca y lee el archivo CSV de Pago Nube para el mes y año indicados.
    Filtra únicamente las operaciones de 'Venta' (omite 'Retiro') y
    estandariza los tipos de datos y columnas.
    """
    path_pago_nube = obtener_ruta('pago_nube')
    if not path_pago_nube or not os.path.exists(path_pago_nube):
        print(f"  [AVISO] La carpeta de Pago Nube '{path_pago_nube}' no existe.")
        return pd.DataFrame(columns=COLUMNAS_PAGO_NUBE)

    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()

    posibles_archivos = [
        os.path.join(path_pago_nube, f"{anio_str}_{mes_str} - PagoNube.csv"),
        os.path.join(path_pago_nube, f"{anio_str}_{mes_str} - Pago Nube.csv"),
        os.path.join(path_pago_nube, f"PagoNube-{anio_str}-{mes_str}.csv"),
        os.path.join(path_pago_nube, f"PagoNube_{anio_str}_{mes_str}.csv"),
        os.path.join(path_pago_nube, f"{anio_str}_{mes} - PagoNube.csv"),
    ]

    archivo_csv = next((p for p in posibles_archivos if os.path.exists(p)), None)

    if not archivo_csv:
        print(f"  [AVISO] No se encontró reporte Pago Nube para {mes_str}/{anio_str}")
        return pd.DataFrame(columns=COLUMNAS_PAGO_NUBE)

    df_raw = None
    for enc in ['utf-8', 'latin-1', 'cp1252']:
        try:
            df_raw = pd.read_csv(archivo_csv, sep=';', encoding=enc)
            break
        except Exception:
            continue

    if df_raw is None or df_raw.empty:
        print(f"  [ERROR] No se pudo leer el archivo CSV {os.path.basename(archivo_csv)}")
        return pd.DataFrame(columns=COLUMNAS_PAGO_NUBE)

    col_desc = next((c for c in df_raw.columns if 'descrip' in c.lower()), None)
    if col_desc:
        df_ventas = df_raw[df_raw[col_desc].astype(str).str.strip().str.upper() == 'VENTA'].copy()
    else:
        df_ventas = df_raw.copy()

    if df_ventas.empty:
        print(f"  [AVISO] El reporte Pago Nube {os.path.basename(archivo_csv)} no contiene ventas.")
        return pd.DataFrame(columns=COLUMNAS_PAGO_NUBE)

    res = pd.DataFrame()
    res['Cliente'] = df_ventas['Cliente'].fillna('').astype(str).str.strip() if 'Cliente' in df_ventas.columns else ''

    col_nro = next((c for c in df_ventas.columns if 'venta' in c.lower() and ('n' in c.lower() or 'num' in c.lower())), None)
    if col_nro:
        res['NumeroVenta'] = df_ventas[col_nro].apply(
            lambda x: str(int(float(x))) if pd.notna(x) and str(x).strip() != '' and re.match(r'^\d+(\.0+)?$', str(x).strip()) else str(x).strip()
        )
    else:
        res['NumeroVenta'] = ''

    col_fecha = next((c for c in df_ventas.columns if 'creaci' in c.lower() or 'fecha' in c.lower()), None)
    if col_fecha:
        res['Fecha'] = pd.to_datetime(df_ventas[col_fecha], dayfirst=True, errors='coerce')
    else:
        res['Fecha'] = pd.NaT

    col_monto = next((c for c in df_ventas.columns if 'monto de la venta' in c.lower() or 'monto' in c.lower()), None)
    res['MontoVenta'] = pd.to_numeric(df_ventas[col_monto], errors='coerce').fillna(0) if col_monto else 0.0

    col_tasa = next((c for c in df_ventas.columns if 'tasa' in c.lower()), None)
    res['TasaPagoNube'] = pd.to_numeric(df_ventas[col_tasa], errors='coerce').fillna(0).abs() if col_tasa else 0.0

    cols_imp = [c for c in df_ventas.columns if 'impuesto' in c.lower() or 'iibb' in c.lower() or 'sirtac' in c.lower() or 'iva' in c.lower()]
    if cols_imp:
        res['Impuestos'] = df_ventas[cols_imp].apply(pd.to_numeric, errors='coerce').fillna(0).abs().sum(axis=1)
    else:
        res['Impuestos'] = 0.0

    col_neto = next((c for c in df_ventas.columns if 'neto' in c.lower()), None)
    res['ValorNeto'] = pd.to_numeric(df_ventas[col_neto], errors='coerce').fillna(0) if col_neto else 0.0

    return res[COLUMNAS_PAGO_NUBE].copy()

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        df_pn = leer_reporte_pagonube(sys.argv[1], sys.argv[2])
        print(f"Leídas {len(df_pn)} ventas de Pago Nube:")
        print(df_pn)
    else:
        print("Uso: python entrada_leer_pagonube.py <MM> <AAAA>")
