import os
import pandas as pd

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def obtener_cuentas_billetera() -> tuple[str, str, str]:
    """Devuelve `(col_neto, col_retenciones, col_comisiones)` desde `erp.cuentas_billetera_mp`."""
    cuentas = (get_erp_config().get("cuentas_billetera_mp") or {})
    col_neto = str(cuentas.get("neto", "MP_NETO")).strip() or "MP_NETO"
    col_ret = str(cuentas.get("retenciones", "MP_RET")).strip() or "MP_RET"
    col_com = str(cuentas.get("comisiones", "MP_COM")).strip() or "MP_COM"
    return col_neto, col_ret, col_com


def obtener_columnas_entrada() -> list[str]:
    col_neto, col_ret, col_com = obtener_cuentas_billetera()
    return [
        "ID",
        "ID_MP",
        "CanalVta",
        "Detalle",
        "Fecha",
        "Bruto_MP",
        col_neto,
        col_ret,
        col_com,
        "Cargos_MP",
        "Envios",
        "Cupones",
    ]


def leer_reporte_mp_crudo(mes: str, anio: str) -> pd.DataFrame:
    """
    Busca y lee el archivo de reporte crudo de Mercado Pago (AAAA_MM - Reporte MP.xlsx).
    Normaliza nombres de columnas usando `erp.cuentas_billetera_mp` y convierte tipos iniciales.
    """
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    path_movs_mp = obtener_ruta("movs_mp")

    posibles_archivos = [
        os.path.join(path_movs_mp, f"{anio_str}_{mes_str} - Reporte MP.xlsx"),
        os.path.join(path_movs_mp, f"reporte-MP-{anio_str}-{mes_str}.xlsx"),
        os.path.join(path_movs_mp, f"reporte-MP-{anio_str}_{mes_str}.xlsx"),
        os.path.join(path_movs_mp, f"reporte-MP-{anio_str}-{mes}.xlsx"),
        os.path.join(path_movs_mp, f"reporte-MP-{anio_str}_{mes}.xlsx"),
    ]

    file_entrada = next((p for p in posibles_archivos if os.path.exists(p)), None)

    if not file_entrada:
        print(f"[AVISO] No se encontró reporte MP en {path_movs_mp} para {mes_str}/{anio_str}")
        return pd.DataFrame()

    try:
        col_neto, col_ret, col_com = obtener_cuentas_billetera()
        cols_entrada = [
            "ID",
            "ID_MP",
            "CanalVta",
            "Detalle",
            "Fecha",
            "Bruto_MP",
            col_neto,
            col_ret,
            col_com,
            "Cargos_MP",
            "Envios",
            "Cupones",
        ]

        df = pd.read_excel(file_entrada)
        df.columns = cols_entrada[: len(df.columns)]

        for c in cols_entrada:
            if c not in df.columns:
                df[c] = None

        df_final = df[cols_entrada].copy()

        # Limpieza numérica básica
        df_final["Bruto_MP"] = pd.to_numeric(df_final["Bruto_MP"], errors="coerce").fillna(0)
        df_final[col_neto] = pd.to_numeric(df_final[col_neto], errors="coerce").fillna(0)
        df_final[col_ret] = pd.to_numeric(df_final[col_ret], errors="coerce").fillna(0).abs()
        df_final[col_com] = pd.to_numeric(df_final[col_com], errors="coerce").fillna(0).abs()
        df_final["Envios"] = pd.to_numeric(df_final["Envios"], errors="coerce").fillna(0).abs()
        df_final["Cupones"] = pd.to_numeric(df_final["Cupones"], errors="coerce").fillna(0).abs()
        df_final["Cargos_MP"] = pd.to_numeric(df_final["Cargos_MP"], errors="coerce").fillna(0).abs()

        # Regla de dominancia del signo de Bruto MP
        for col in [col_neto, col_ret, col_com, "Envios", "Cupones", "Cargos_MP"]:
            df_final[col] = df_final[col].abs() * df_final["Bruto_MP"].apply(lambda x: -1 if x <= 0 else 1)

        df_final["Fecha"] = pd.to_datetime(df_final["Fecha"], errors="coerce").dt.tz_localize(None)

        return df_final
    except Exception as e:
        print(f"[ERROR] Falló la lectura del reporte MP crudo: {e}")
        return pd.DataFrame()
