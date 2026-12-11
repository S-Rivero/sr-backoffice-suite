import os
import sys
import numpy as np
import pandas as pd

from sr_backoffice.core.config_negocio import get_erp_config, get_tiendas
from sr_backoffice.conciliaciones_mp.ingesta_mp.in_movimientos import obtener_cuentas_billetera
from sr_backoffice.conciliaciones_mp.billetera_mp import prep_carteras as preparador_carteras
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def limpiar_detalle(txt) -> str:
    if pd.isna(txt):
        return ""
    s = str(txt).strip()
    return s.strip('"').strip("'").strip()


def clasificar_tipo_mov(grp: str, cod_ml: str = "ML") -> str:
    g = str(grp).strip().upper()
    if g == "TRANSFERENCIAS":
        return "Transferencia"
    if g == "VARIOS":
        return "VARIOS"
    if g == f"{cod_ml.upper()}NE":
        return f"Compra {cod_ml}"
    return str(grp).strip()


def ejecutar_matcheo_billetera_core(mes: str, anio: str) -> dict:
    """
    Motor contable completo de matcheo Billetera MP (Carteras vs Mercado Pago).
    Parametrizado con `config_negocio` (`cuentas_billetera_mp`, `tiendas[]`, `erp.nombre`).
    """
    preparador_carteras.procesar_carteras(mes, anio)

    erp_cfg = get_erp_config()
    erp_nombre = str(erp_cfg.get("nombre", "ERP")).strip() or "ERP"
    col_neto, col_ret, col_com = obtener_cuentas_billetera()
    tiendas = get_tiendas(solo_habilitadas=True)

    cod_ml = "ML"
    for t in tiendas:
        if str(t.get("plataforma", "")).strip().lower() == "mercadolibre" and t.get("codigo"):
            cod_ml = str(t["codigo"]).strip().upper()
            break

    path_carteras_proc = obtener_ruta("carteras_procesadas")
    path_movs_carteras = obtener_ruta("movs_carteras")
    path_movs_mp_clas = obtener_ruta("movs_mp_clasificados")

    file_carteras = os.path.join(path_carteras_proc, f"ProcesadoCarteras-{anio}-{mes}.xlsx")
    if not os.path.exists(file_carteras):
        file_carteras_fb = os.path.join(path_movs_carteras, f"ProcesadoCarteras-{anio}-{mes}.xlsx")
        if os.path.exists(file_carteras_fb):
            file_carteras = file_carteras_fb

    file_mp = os.path.join(path_movs_mp_clas, f"MP_Leido-{anio}-{mes}.xlsx")

    if not os.path.exists(file_carteras) or not os.path.exists(file_mp):
        print(f"[ERROR] Archivos de entrada incompletos para Billetera MP en {mes}/{anio}")
        return {}

    df_cart = pd.read_excel(file_carteras)
    df_mp = pd.read_excel(file_mp)

    df_cart["Fecha"] = pd.to_datetime(df_cart["Fecha"], format="%d-%m-%Y", errors="coerce").dt.date
    df_mp["Fecha_dt"] = pd.to_datetime(df_mp["Fecha"], errors="coerce").dt.date

    df_cart["Neto"] = pd.to_numeric(df_cart["Neto"], errors="coerce").fillna(0)
    for col in [col_neto, "Bruto_MP", col_ret, col_com, "Envios", "Cupones", "Cargos_MP"]:
        if col in df_mp.columns:
            df_mp[col] = pd.to_numeric(df_mp[col], errors="coerce").fillna(0)

    cart_unmatched = df_cart.copy()
    mp_unmatched = df_mp.copy()
    cart_matches = {}

    grupos_sum = [
        str(t["codigo"]).strip().upper()
        for t in tiendas
        if str(t.get("plataforma", "")).strip().lower() != "mercadolibre" and t.get("codigo")
    ] + ["LINKS"]
    grupos_sum = list(dict.fromkeys(grupos_sum))

    grp_ml_juntado = f"{cod_ml} [Juntado]"

    # --- PASO 1: Matcheo de sumas de grupos ---
    for idx_c, row_c in cart_unmatched.iterrows():
        if row_c["Neto"] <= 0:
            continue
        val = row_c["Neto"]

        group_sums = mp_unmatched.groupby("Grupo")[col_neto].sum()
        matched_grp = None
        for grp in group_sums.index:
            if grp in grupos_sum and np.isclose(group_sums[grp], val, atol=0.05):
                matched_grp = grp
                break

        if matched_grp:
            matched_mp_rows = mp_unmatched[mp_unmatched["Grupo"] == matched_grp]
            cart_matches[idx_c] = {
                "Estado": "CONCILIADO (GRUPO)",
                "Grupo_MP": matched_grp,
                "Diferencia": 0.0,
                "Fecha_MP": "Suma de Grupo",
                "ID_MP": f"Grupo {matched_grp}",
                "Detalle_MP": f"Liquidación de {len(matched_mp_rows)} ventas",
                col_neto: val,
                "Bruto_MP": matched_mp_rows["Bruto_MP"].sum(),
                col_ret: matched_mp_rows[col_ret].sum(),
                col_com: matched_mp_rows[col_com].sum(),
                "Cargos_MP": matched_mp_rows["Cargos_MP"].sum() if "Cargos_MP" in matched_mp_rows.columns else 0,
                "Envios": matched_mp_rows["Envios"].sum() if "Envios" in matched_mp_rows.columns else 0,
                "Detail_Rows": matched_mp_rows.index.tolist(),
            }
            cart_unmatched = cart_unmatched.drop(idx_c)
            mp_unmatched = mp_unmatched.drop(matched_mp_rows.index)
            continue

        ml_rows = mp_unmatched[mp_unmatched["Grupo"].isin([cod_ml, grp_ml_juntado])]
        ml_sum = ml_rows[col_neto].sum()
        if np.isclose(ml_sum, val, atol=0.05):
            cart_matches[idx_c] = {
                "Estado": "CONCILIADO (GRUPO)",
                "Grupo_MP": cod_ml,
                "Diferencia": 0.0,
                "Fecha_MP": "Suma de Grupo",
                "ID_MP": f"Grupo {cod_ml} + {grp_ml_juntado}",
                "Detalle_MP": f"Liquidación de {len(ml_rows)} ventas {cod_ml}",
                col_neto: val,
                "Bruto_MP": ml_rows["Bruto_MP"].sum(),
                col_ret: ml_rows[col_ret].sum(),
                col_com: ml_rows[col_com].sum(),
                "Cargos_MP": ml_rows["Cargos_MP"].sum() if "Cargos_MP" in ml_rows.columns else 0,
                "Envios": ml_rows["Envios"].sum() if "Envios" in ml_rows.columns else 0,
                "Detail_Rows": ml_rows.index.tolist(),
            }
            cart_unmatched = cart_unmatched.drop(idx_c)
            mp_unmatched = mp_unmatched.drop(ml_rows.index)
            continue

    # --- PASO 2: Matcheo Individual Directo ---
    mp_indices_to_drop = []
    for idx_m, row_m in mp_unmatched.iterrows():
        val_m = row_m[col_neto]
        cart_match = cart_unmatched[np.isclose(cart_unmatched["Neto"], val_m, atol=40.0)]
        if not cart_match.empty:
            idx_c = cart_match.index[0]
            diff_val = round(cart_unmatched.loc[idx_c, "Neto"] - val_m, 2)
            cart_matches[idx_c] = {
                "Estado": "CONCILIADO",
                "Grupo_MP": row_m["Grupo"],
                "Diferencia": diff_val,
                "Fecha_MP": row_m["Fecha_dt"],
                "ID_MP": row_m["ID_MP"],
                "Detalle_MP": row_m["Detalle"],
                col_neto: row_m[col_neto],
                "Bruto_MP": row_m["Bruto_MP"],
                col_ret: row_m[col_ret],
                col_com: row_m[col_com],
                "Cargos_MP": row_m.get("Cargos_MP", 0),
                "Envios": row_m.get("Envios", 0),
                "Detail_Rows": [idx_m],
            }
            cart_unmatched = cart_unmatched.drop(idx_c)
            mp_indices_to_drop.append(idx_m)

    mp_unmatched = mp_unmatched.drop(mp_indices_to_drop)

    # --- PASO 3: Matcheo Individual Split (Bruto + Retenciones) ---
    mp_indices_to_drop = []
    partial_bruto_matches = []
    for idx_m, row_m in mp_unmatched.iterrows():
        b_val = row_m["Bruto_MP"]
        s_val = row_m[col_ret]
        if np.isclose(b_val, 0) or np.isclose(s_val, 0):
            continue

        cart_b_match = cart_unmatched[np.isclose(cart_unmatched["Neto"], b_val, atol=0.05)]
        if not cart_b_match.empty:
            idx_b = cart_b_match.index[0]
            temp_cart = cart_unmatched.drop(idx_b)
            cart_s_match = temp_cart[np.isclose(temp_cart["Neto"], s_val, atol=1.00)]

            if not cart_s_match.empty:
                idx_s = cart_s_match.index[0]
                row_b = cart_unmatched.loc[idx_b]
                row_s = cart_unmatched.loc[idx_s]
                diff_s = round(float(row_s["Neto"]) - float(s_val), 2)

                cart_matches[idx_b] = {
                    "Estado": "CONCILIADO (BRUTO)",
                    "Grupo_MP": row_m["Grupo"],
                    "Diferencia": 0.0,
                    "Fecha_MP": row_m["Fecha_dt"],
                    "ID_MP": row_m["ID_MP"],
                    "Detalle_MP": f"Parte Bruto. Asociado a {row_s['Descripcion']} ({row_s['Neto']})",
                    col_neto: row_m[col_neto],
                    "Bruto_MP": row_m["Bruto_MP"],
                    col_ret: 0.0,
                    col_com: row_m[col_com],
                    "Cargos_MP": row_m.get("Cargos_MP", 0),
                    "Envios": row_m.get("Envios", 0),
                    "Detail_Rows": [idx_m],
                }
                cart_matches[idx_s] = {
                    "Estado": "CONCILIADO (RETENCION)",
                    "Grupo_MP": row_m["Grupo"],
                    "Diferencia": diff_s,
                    "Fecha_MP": row_m["Fecha_dt"],
                    "ID_MP": row_m["ID_MP"],
                    "Detalle_MP": f"Parte Retención. Asociado a {row_b['Descripcion']} ({row_b['Neto']})",
                    col_neto: 0.0,
                    "Bruto_MP": 0.0,
                    col_ret: row_m[col_ret],
                    col_com: 0.0,
                    "Cargos_MP": 0.0,
                    "Envios": 0.0,
                    "Detail_Rows": [idx_m],
                }

                cart_unmatched = cart_unmatched.drop([idx_b, idx_s])
                mp_indices_to_drop.append(idx_m)
            else:
                partial_bruto_matches.append(
                    {
                        "idx_c": idx_b,
                        "idx_m": idx_m,
                        "row_c": cart_unmatched.loc[idx_b],
                        "row_m": row_m,
                    }
                )

    mp_unmatched = mp_unmatched.drop(mp_indices_to_drop)

    # Procesar coincidencias parciales de bruto (splits incompletos en ERP)
    for p in partial_bruto_matches:
        idx_b = p["idx_c"]
        idx_m = p["idx_m"]
        rm = p["row_m"]
        rc = p["row_c"]
        diff_val = round(float(rc["Neto"]) - float(rm[col_neto]), 2)
        cart_matches[idx_b] = {
            "Estado": "PENDIENTE (SOLO BRUTO)",
            "Grupo_MP": rm["Grupo"],
            "Diferencia": diff_val,
            "Fecha_MP": rm["Fecha_dt"],
            "ID_MP": rm["ID_MP"],
            "Detalle_MP": f"Coincide Bruto en MP ID {rm['ID_MP']}, NO están los impuestos ({rm[col_ret]})",
            col_neto: rm[col_neto],
            "Bruto_MP": rm["Bruto_MP"],
            col_ret: rm[col_ret],
            col_com: rm.get(col_com, 0),
            "Cargos_MP": rm.get("Cargos_MP", 0),
            "Envios": rm.get("Envios", 0),
            "Detail_Rows": [idx_m],
        }
        cart_unmatched = cart_unmatched.drop(idx_b)
        mp_unmatched = mp_unmatched.drop(idx_m)

    # --- PASO 4: Pendientes ---
    for idx_c, row_c in cart_unmatched.iterrows():
        cart_matches[idx_c] = {
            "Estado": "PENDIENTE",
            "Grupo_MP": "-",
            "Diferencia": row_c["Neto"],
            "Fecha_MP": "-",
            "ID_MP": "-",
            "Detalle_MP": "Sin coincidencia encontrada en Mercado Pago",
            col_neto: 0.0,
            "Bruto_MP": 0.0,
            col_ret: 0.0,
            col_com: 0.0,
            "Cargos_MP": 0.0,
            "Envios": 0.0,
            "Detail_Rows": [],
        }

    resumen_data = []
    for idx in sorted(df_cart.index):
        row_c = df_cart.loc[idx]
        match_info = cart_matches[idx]
        resumen_data.append(
            {
                "Fecha Carteras": row_c["Fecha"],
                "Descripción Carteras": row_c["Descripcion"],
                "Monto Carteras": row_c["Neto"],
                "Estado Match": match_info["Estado"],
                "Grupo MP": match_info["Grupo_MP"],
                "Diferencia": match_info["Diferencia"],
                "Fecha MP": match_info["Fecha_MP"],
                "ID MP": match_info["ID_MP"],
                "Detalle MP": match_info["Detalle_MP"],
                f"Neto MP ({col_neto})": match_info[col_neto],
                "Bruto MP": match_info["Bruto_MP"],
                f"Retenciones ({col_ret})": match_info[col_ret],
                f"Comisiones ({col_com})": match_info[col_com],
                "Cargos MP": match_info["Cargos_MP"],
                "Envíos": match_info["Envios"],
            }
        )
    df_resumen = pd.DataFrame(resumen_data)

    df_mp_orig = df_mp.copy()
    detalle_sheets = {}
    cols_detalle_base = ["Fecha_dt", "ID", "ID_MP", "Detalle", "Bruto_MP", col_neto, col_ret, col_com, "Envios", "Cargos_MP"]
    for grp in list(dict.fromkeys(grupos_sum + [cod_ml])):
        grp_rows = (
            df_mp_orig[df_mp_orig["Grupo"].isin([cod_ml, grp_ml_juntado])]
            if grp == cod_ml
            else df_mp_orig[df_mp_orig["Grupo"] == grp]
        )
        if not grp_rows.empty:
            cols_to_keep = [c for c in cols_detalle_base if c in grp_rows.columns]
            df_grp_sheet = grp_rows[cols_to_keep].copy()
            df_grp_sheet.rename(columns={"Fecha_dt": "Fecha"}, inplace=True)
            detalle_sheets[grp] = df_grp_sheet

    # --- Construir DataFrame de Plantilla de Pendientes ---
    col_caja_neto = f"Monto en Caja {col_neto}"
    filas_plantilla = []

    for p in partial_bruto_matches:
        rm = p["row_m"]
        rc = p["row_c"]
        filas_plantilla.append(
            {
                "ID_MP": str(rm["ID_MP"]),
                "Fecha": rm["Fecha_dt"],
                "Tipo de Mov": clasificar_tipo_mov(rm["Grupo"], cod_ml=cod_ml),
                "Descripción": str(rc["Descripcion"]).strip(),
                "Monto": float(rm["Bruto_MP"]),
                "Impuestos": float(rm[col_ret]),
                col_caja_neto: float(rm[col_neto]),
                "Situacion": f"Monto Bruto registrado en {erp_nombre}, NO estan los impuestos",
            }
        )

    grp_ml_ne_upper = f"{cod_ml}NE"
    cond_pend = (
        mp_unmatched["Grupo"].fillna("").str.upper().isin(["TRANSFERENCIAS", "VARIOS", grp_ml_ne_upper])
        & (mp_unmatched["Bruto_MP"] < 0)
        & (mp_unmatched[col_com] == 0)
        & (pd.to_datetime(mp_unmatched["Fecha"]).dt.month == int(mes))
    )
    df_operativos_pend = mp_unmatched[cond_pend].copy()

    tipo_order = {"Transferencia": 1, "VARIOS": 2, f"Compra {cod_ml}": 3}
    filas_resto = []
    for _, rm in df_operativos_pend.iterrows():
        tipo_clean = clasificar_tipo_mov(rm["Grupo"], cod_ml=cod_ml)
        filas_resto.append(
            {
                "ID_MP": str(rm["ID_MP"]),
                "Fecha": rm["Fecha_dt"],
                "Tipo de Mov": tipo_clean,
                "Descripción": limpiar_detalle(rm["Detalle"]),
                "Monto": float(rm["Bruto_MP"]),
                "Impuestos": float(rm[col_ret]),
                col_caja_neto: float(rm[col_neto]),
                "Situacion": "",
                "_sort_tipo": tipo_order.get(tipo_clean, 99),
                "_sort_fecha": rm["Fecha_dt"],
            }
        )

    df_resto = pd.DataFrame(filas_resto)
    if not df_resto.empty:
        df_resto.sort_values(by=["_sort_tipo", "_sort_fecha"], inplace=True)
        df_resto.drop(columns=["_sort_tipo", "_sort_fecha"], inplace=True)
        filas_plantilla.extend(df_resto.to_dict(orient="records"))

    cols_plantilla = ["ID_MP", "Fecha", "Tipo de Mov", "Descripción", "Monto", "Impuestos", col_caja_neto, "Situacion"]
    df_plantilla_pendientes = pd.DataFrame(filas_plantilla)
    if df_plantilla_pendientes.empty:
        df_plantilla_pendientes = pd.DataFrame(columns=cols_plantilla)

    grupos_tiendas_cf = {str(t["codigo"]).strip().upper() for t in tiendas if t.get("codigo")} | {
        f"{cod_ml} [JUNTADO]",
        f"{cod_ml} [ORIGINAL]",
        f"{cod_ml} (45)",
    }

    cols_mp_out = ["Grupo", "Fecha", "ID", "ID_MP", "Detalle", "Bruto_MP", col_neto, col_ret, col_com, "Envios", "Cargos_MP"]
    cols_mp_src = ["Grupo", "Fecha_dt", "ID", "ID_MP", "Detalle", "Bruto_MP", col_neto, col_ret, col_com, "Envios", "Cargos_MP"]

    df_pendientes_mp = mp_unmatched[
        ~mp_unmatched["Grupo"].fillna("").str.upper().isin(grupos_tiendas_cf)
    ].copy()
    if not df_pendientes_mp.empty:
        cols_to_keep = [c for c in cols_mp_src if c in df_pendientes_mp.columns]
        df_pendientes_mp = df_pendientes_mp[cols_to_keep]
        df_pendientes_mp.rename(columns={"Fecha_dt": "Fecha"}, inplace=True)
    else:
        df_pendientes_mp = pd.DataFrame(columns=cols_mp_out)

    df_pendientes_cart = df_resumen[
        (df_resumen["Estado Match"].str.startswith("PENDIENTE"))
        & (df_resumen["Descripción Carteras"].fillna("").str.upper().str.strip() != "CONSUMIDOR FINAL")
    ][["Fecha Carteras", "Descripción Carteras", "Monto Carteras"]].copy()
    df_pendientes_cart.rename(
        columns={"Fecha Carteras": "Fecha", "Descripción Carteras": "Descripción", "Monto Carteras": "Monto"},
        inplace=True,
    )
    if df_pendientes_cart.empty:
        df_pendientes_cart = pd.DataFrame(columns=["Fecha", "Descripción", "Monto"])

    df_cart_cf = df_cart[df_cart["Descripcion"].str.upper().str.strip() == "CONSUMIDOR FINAL"].copy()
    df_cart_cf.rename(columns={"Descripcion": "Descripción", "Neto": "Monto"}, inplace=True)
    df_cart_cf = df_cart_cf[["Fecha", "Descripción", "Monto"]]
    if df_cart_cf.empty:
        df_cart_cf = pd.DataFrame(columns=["Fecha", "Descripción", "Monto"])

    df_mp_cf = df_mp_orig[df_mp_orig["Grupo"].fillna("").str.upper().isin(grupos_tiendas_cf)].copy()
    if not df_mp_cf.empty:
        cols_to_keep = [c for c in cols_mp_src if c in df_mp_cf.columns]
        df_mp_cf = df_mp_cf[cols_to_keep]
        df_mp_cf.rename(columns={"Fecha_dt": "Fecha"}, inplace=True)
    else:
        df_mp_cf = pd.DataFrame(columns=cols_mp_out)

    return {
        "df_resumen": df_resumen,
        "detalle_sheets": detalle_sheets,
        "df_cart_cf": df_cart_cf,
        "df_mp_cf": df_mp_cf,
        "df_pendientes_cart": df_pendientes_cart,
        "df_pendientes_mp": df_pendientes_mp,
        "df_plantilla_pendientes": df_plantilla_pendientes,
        "col_neto": col_neto,
        "col_ret": col_ret,
        "col_com": col_com,
        "erp_nombre": erp_nombre,
        "codigos_tiendas": [str(t["codigo"]).strip().upper() for t in tiendas if t.get("codigo")],
    }


if __name__ == "__main__":
    mes_t = sys.argv[1] if len(sys.argv) >= 2 and sys.argv[1] != "--test" else "10"
    anio_t = sys.argv[2] if len(sys.argv) >= 3 else "2026"
    print(f"[TEST] Ejecutando matcheo Billetera MP core para {mes_t}/{anio_t}...")
    res = ejecutar_matcheo_billetera_core(mes_t, anio_t)
    if res and "df_plantilla_pendientes" in res:
        df_p = res["df_plantilla_pendientes"]
        print(f"  -> df_plantilla_pendientes generado con {len(df_p)} registros.")
        print(df_p.to_string())
    else:
        print("[ERROR] No se pudo generar df_plantilla_pendientes.")
