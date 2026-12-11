import os
import sys
import pandas as pd

from sr_backoffice.conciliaciones_mp.tiendas.in_externas import cargar_facturas_externas
from sr_backoffice.conciliaciones_mp.tiendas.in_facturasa import cargar_facturas_a
from sr_backoffice.conciliaciones_mp.tiendas.in_tiendas import cargar_comprobantes_tiendas
from sr_backoffice.conciliaciones_mp.ingesta_mp.in_proveedores import cargar_comprobantes_proveedores
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def unificar_comprobantes(mes: str, anio: str, ignorar_facturas: bool = False) -> bool:
    """
    Unifica las facturas y comprobantes pendientes de Facturas Externas, Facturas A,
    Tiendas y Proveedores para el período indicado y guarda `PendProcesados-AAAA-MM.xlsx`.
    """
    _ = ignorar_facturas
    df_ext = cargar_facturas_externas(mes, anio)
    df_fa = cargar_facturas_a(mes, anio)
    df_tien = cargar_comprobantes_tiendas(mes, anio)
    df_prov = cargar_comprobantes_proveedores(mes, anio)

    list_dfs = []
    if not df_ext.empty:
        list_dfs.append(df_ext)
    if not df_fa.empty:
        list_dfs.append(df_fa)
    if not df_tien.empty:
        list_dfs.append(df_tien)
    if not df_prov.empty:
        list_dfs.append(df_prov)

    if not list_dfs:
        print(f"  [ALERTA] No se encontraron comprobantes pendientes para {mes}/{anio}")
        return False

    df_unificado = pd.concat(list_dfs, ignore_index=True)
    out_dir = obtener_ruta("comprobantes_procesados")
    os.makedirs(out_dir, exist_ok=True)

    file_out = os.path.join(out_dir, f"PendProcesados-{anio}-{str(mes).zfill(2)}.xlsx")
    df_unificado.to_excel(file_out, index=False)
    return True


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        ign_f = sys.argv[3] == "1" if len(sys.argv) >= 4 else False
        unificar_comprobantes(sys.argv[1], sys.argv[2], ign_f)
    else:
        print("Uso: python prep_comprobantes.py <MM> <AAAA> [ignorar_facturas]")
