import os
import re
import pandas as pd

from sr_backoffice.core.config_negocio import get_logistica_mp
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

COLUMNAS_FINALES = ["Cliente", "Fecha", "Monto", "NroFactura", "Tienda", "CodigoCliente"]


def limpiar_nro_factura(texto):
    if pd.isna(texto):
        return texto
    texto_str = str(texto).strip()
    match = re.search(r"-(\d+)$", texto_str)
    if match:
        return str(int(match.group(1)))
    return texto_str


def limpiar_nombre_empresa(nombre, mapeo_keywords):
    nombre_raw = str(nombre).upper()
    for key, valor_final in mapeo_keywords.items():
        if key.upper() in nombre_raw:
            return valor_final
    return nombre


def _construir_reglas_proveedores_logistica() -> tuple[list[str], dict[str, str]]:
    """Construye códigos y mapeo de proveedores logísticos desde `logistica_y_otros_mp`."""
    logistica = get_logistica_mp()
    codigos: list[str] = []
    mapeo: dict[str, str] = {}

    for item in logistica:
        cod = str(item.get("codigo", "")).strip().upper()
        if not cod:
            continue
        if cod not in codigos:
            codigos.append(cod)
        nombre_erp = str(item.get("nombre_erp", "")).strip()
        if nombre_erp:
            mapeo[cod] = nombre_erp
        elif cod == "ANDREANI":
            mapeo[cod] = "CORREO ANDREANI S.A."
        else:
            mapeo[cod] = cod

    if not codigos:
        codigos = ["ANDREANI"]
        mapeo = {"ANDREANI": "CORREO ANDREANI S.A."}

    return codigos, mapeo


def _resolver_codigo_tienda(texto: str, codigos: list[str]) -> str:
    txt_u = str(texto).upper()
    for cod in codigos:
        if cod in txt_u:
            return cod
    return codigos[0] if codigos else "LOGISTICA"


def cargar_comprobantes_proveedores(mes: str, anio: str) -> pd.DataFrame:
    """Carga y estandariza comprobantes pendientes de proveedores (AAAA_MM - Pendientes Proveedores.xlsx con fallback a PendProv-AAAA-MM.xlsx)."""
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    path_comp_pend = obtener_ruta("comprobantes_pendientes")

    posibles_archivos = [
        os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes Proveedores.xlsx"),
        os.path.join(path_comp_pend, f"PendProv-{anio_str}-{mes_str}.xlsx"),
        os.path.join(path_comp_pend, f"PendProv-{anio_str}-{mes}.xlsx"),
    ]

    file_prov = next((p for p in posibles_archivos if os.path.exists(p)), None)

    if not file_prov:
        print(f"[AVISO] No se encontró el archivo de comprobantes Proveedores para el período {mes_str}/{anio_str}")
        return pd.DataFrame(columns=COLUMNAS_FINALES)

    try:
        codigos_log, mapeo_prov = _construir_reglas_proveedores_logistica()
        patron_prov = "|".join(re.escape(c) for c in codigos_log)

        df_prov = pd.read_excel(file_prov, header=None)
        df_prov_filtered = df_prov[[1, 3, 5, 4]].copy()
        df_prov_filtered.columns = ["RawName", "Fecha", "Monto", "RawNro"]

        df_prov_final = df_prov_filtered[
            df_prov_filtered["RawName"].astype(str).str.contains(patron_prov, case=False, na=False)
        ].copy()

        df_prov_final["Cliente"] = df_prov_final["RawName"].apply(
            lambda x: limpiar_nombre_empresa(x, mapeo_prov)
        )
        df_prov_final["NroFactura"] = df_prov_final["RawNro"].apply(limpiar_nro_factura)
        df_prov_final["Tienda"] = df_prov_final["RawName"].apply(
            lambda x: _resolver_codigo_tienda(x, codigos_log)
        )
        df_prov_final["CodigoCliente"] = df_prov_final["Cliente"]

        return df_prov_final[COLUMNAS_FINALES].copy()
    except Exception as e:
        print(f"[ERROR] Falló la lectura de comprobantes Proveedores: {e}")
        return pd.DataFrame(columns=COLUMNAS_FINALES)
