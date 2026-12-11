import os
import sys
import pandas as pd
from pathlib import Path

from sr_backoffice.conciliaciones_mp.ingesta_visa.in_visa import procesar_visa_mp, guardar_reporte_filtrado
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

def procesar_preparacion_visa(mes: str, anio: str) -> bool:
    """
    Toma las clasificaciones en memoria de entrada_leer_visa y genera UN ÚNICO Excel consolidado
    (AAAA-MM-VISA_MP_Procesado.xlsx) conteniendo todas las transacciones: Normales, MP Varios y MP Envíos.
    """
    print(f"--- [PREPARADOR VISA] Procesando extractos bancarios para {mes}/{anio} ---")
    clasificados = procesar_visa_mp(mes, anio)

    df_envios = clasificados.get('df_envios', pd.DataFrame())
    df_varios = clasificados.get('df_varios', pd.DataFrame())
    df_normales = clasificados.get('df_normales', pd.DataFrame())
    df_completo = clasificados.get('df_completo', pd.DataFrame())

    if df_completo.empty and df_normales.empty:
        print(f"[ALERTA] No hay datos de Visa para el periodo {mes}/{anio}")
        return False

    clas_dir = obtener_ruta('visa_clasificados')
    os.makedirs(clas_dir, exist_ok=True)

    file_out = os.path.join(clas_dir, f"{anio}-{str(mes).zfill(2)}-VISA_MP_Procesado.xlsx")
    
    # También mantenemos la generación de los dos sub-archivos para compatibilidad previa
    file_envios = os.path.join(clas_dir, f"{anio}-{str(mes).zfill(2)}-VISA_MP_Envios.xlsx")
    file_varios = os.path.join(clas_dir, f"{anio}-{str(mes).zfill(2)}-VISA_MP_Varios.xlsx")
    
    if not df_envios.empty:
        guardar_reporte_filtrado(df_envios, file_envios, "DETALLE DE ENVÍOS MP (VISA)", sin_titulos=True)
    if not df_varios.empty:
        guardar_reporte_filtrado(df_varios, file_varios, "DETALLE DE GASTOS VARIOS MP (VISA)", sin_titulos=False)

    # Excel consolidado en un único libro con múltiples pestañas
    with pd.ExcelWriter(file_out, engine='openpyxl') as writer:
        wrote_any = False
        if not df_envios.empty:
            df_envios.to_excel(writer, sheet_name='MP Envios', index=False)
            wrote_any = True
        if not df_varios.empty:
            df_varios.to_excel(writer, sheet_name='MP Varios', index=False)
            wrote_any = True
        if not df_normales.empty:
            df_normales.to_excel(writer, sheet_name='Normales Banco', index=False)
            wrote_any = True

        if not wrote_any:
            pd.DataFrame({'Estado': ['Sin movimientos para el período']}).to_excel(writer, sheet_name='Resumen', index=False)

    print(f"¡Éxito! Resumen Visa consolidado guardado en: {os.path.basename(file_out)}")
    return True

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        procesar_preparacion_visa(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python preparador_visa.py <MM> <AAAA>")
