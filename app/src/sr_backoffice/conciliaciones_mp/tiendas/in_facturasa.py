import os
import sys
import pandas as pd
from pathlib import Path

from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

COLUMNAS_FINALES = ['Cliente', 'Fecha', 'Monto', 'NroFactura', 'Tienda', 'CodigoCliente', 'OR', 'Origen']

def cargar_facturas_a(mes: str, anio: str) -> pd.DataFrame:
    """
    Carga y estandariza las Facturas A de tiendas procesadas desde PDF
    (AAAA_MM - Pendientes FacturasA.xlsx).
    """
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    path_comp_pend = obtener_ruta('comprobantes_pendientes')

    posibles_archivos = [
        os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes FacturasA.xlsx"),
        os.path.join(path_comp_pend, f"PendFacturasA-{anio_str}-{mes_str}.xlsx"),
        os.path.join(path_comp_pend, f"PendFacturasA-{anio_str}-{mes}.xlsx")
    ]

    file_fa = next((p for p in posibles_archivos if os.path.exists(p)), None)

    if not file_fa:
        return pd.DataFrame(columns=COLUMNAS_FINALES)

    try:
        df_fa = pd.read_excel(file_fa)
        for col in COLUMNAS_FINALES:
            if col not in df_fa.columns:
                df_fa[col] = None
        df_fa['Origen'] = 'FacturasA'
        return df_fa[COLUMNAS_FINALES].copy()
    except Exception as e:
        print(f"[ERROR] Falló la lectura de Facturas A: {e}")
        return pd.DataFrame(columns=COLUMNAS_FINALES)
