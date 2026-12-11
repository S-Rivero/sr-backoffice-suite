import os
import re
import pandas as pd

from sr_backoffice.core.config_negocio import get_tiendas
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

COLUMNAS_FINALES = ["Cliente", "Fecha", "Monto", "NroFactura", "Tienda", "CodigoCliente"]


def _obtener_tienda_externa() -> dict | None:
    for tienda in get_tiendas(solo_habilitadas=True):
        if str(tienda.get("plataforma", "")).strip().lower() == "custom_pdf":
            return tienda
    return None


def cargar_facturas_externas(mes: str, anio: str) -> pd.DataFrame:
    """
    Carga y estandariza las facturas externas procesadas desde PDF
    (`AAAA_MM - Pendientes Externas.xlsx`, con fallback a `AAAA_MM - Pendientes {nombre}.xlsx`).
    Si no hay tienda `custom_pdf` configurada ni archivo presente, retorna DataFrame vacío sin error.
    """
    tienda_ext = _obtener_tienda_externa()
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    path_comp_pend = obtener_ruta("comprobantes_pendientes")

    codigo_ext = str(tienda_ext.get("codigo", "EXT")).strip().upper() if tienda_ext else "EXT"
    nombre_ext = str(tienda_ext.get("nombre", "")).strip() if tienda_ext else ""
    nombre_compacto = re.sub(r"\s+", "", nombre_ext)

    posibles_archivos = [
        os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes Externas.xlsx"),
    ]
    if nombre_ext:
        posibles_archivos.append(
            os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes {nombre_ext}.xlsx")
        )
    if nombre_compacto and nombre_compacto != nombre_ext:
        posibles_archivos.append(
            os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes {nombre_compacto}.xlsx")
        )
    if tienda_ext is not None:
        posibles_archivos.extend(
            [
                os.path.join(path_comp_pend, f"Pend{codigo_ext}-{anio_str}-{mes_str}.xlsx"),
                os.path.join(path_comp_pend, f"Pend{codigo_ext}-{anio_str}-{mes}.xlsx"),
            ]
        )

    file_ext = next((p for p in posibles_archivos if os.path.exists(p)), None)

    if not file_ext:
        if tienda_ext is not None:
            print(
                f"[AVISO] No se encontró el archivo de facturas externas ({nombre_ext or codigo_ext}) "
                f"para el período {mes_str}/{anio_str}"
            )
        return pd.DataFrame(columns=COLUMNAS_FINALES)

    try:
        df_ext = pd.read_excel(file_ext)
        for col in COLUMNAS_FINALES:
            if col not in df_ext.columns:
                df_ext[col] = None
        df_ext["Tienda"] = codigo_ext
        return df_ext[COLUMNAS_FINALES].copy()
    except Exception as e:
        print(f"[ERROR] Falló la lectura de facturas externas: {e}")
        return pd.DataFrame(columns=COLUMNAS_FINALES)
