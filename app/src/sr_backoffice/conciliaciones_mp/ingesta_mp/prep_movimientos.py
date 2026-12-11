import os
import json
import pandas as pd

from sr_backoffice.core.config_negocio import get_logistica_mp, get_tiendas
from sr_backoffice.conciliaciones_mp.ingesta_mp.in_movimientos import (
    leer_reporte_mp_crudo,
    obtener_cuentas_billetera,
)
from sr_backoffice.conciliaciones_mp.ingesta_mp.prep_cancelados import procesar_cancelados
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def _normalizar_lista_upper(valor) -> list[str]:
    if not valor:
        return []
    if isinstance(valor, str):
        s = valor.strip().upper()
        return [s] if s else []
    return [str(v).strip().upper() for v in valor if str(v).strip()]


def _obtener_config_ml(tiendas: list[dict]) -> tuple[str, dict]:
    for t in tiendas:
        if str(t.get("plataforma", "")).strip().lower() == "mercadolibre":
            cod = str(t.get("codigo", "ML")).strip().upper() or "ML"
            return cod, (t.get("mp") or {})
    return "ML", {}


def categorizar_fila(row, tiendas=None, logistica=None):
    if tiendas is None:
        tiendas = get_tiendas(solo_habilitadas=True)
    if logistica is None:
        logistica = get_logistica_mp()

    id_val = str(row["ID"]).strip() if not pd.isna(row["ID"]) else ""
    id_upper = id_val.upper()
    detalle = str(row["Detalle"]).upper() if not pd.isna(row["Detalle"]) else ""
    canal = str(row["CanalVta"]).upper() if not pd.isna(row["CanalVta"]) else ""
    bruto = row["Bruto_MP"]
    id_mp = str(row["ID_MP"]).strip() if not pd.isna(row["ID_MP"]) else ""

    tiendas_especificas = []
    tiendas_rango = []
    tiendas_ml = []

    for t in tiendas:
        plat = str(t.get("plataforma", "")).strip().lower()
        clas = (t.get("mp") or {}).get("clasificar") or {}
        if plat == "mercadolibre":
            tiendas_ml.append(t)
            continue
        tiene_especifica = bool(
            clas.get("id_prefijo")
            or clas.get("detalle_contiene")
            or clas.get("canal_contiene")
            or plat == "custom_pdf"
        )
        if tiene_especifica:
            tiendas_especificas.append(t)
        if clas.get("id_rango_numerico"):
            tiendas_rango.append(t)

    # 1. Reglas específicas (id_prefijo, detalle_contiene, canal_contiene o plataforma custom_pdf)
    for t in tiendas_especificas:
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod:
            continue
        clas = (t.get("mp") or {}).get("clasificar") or {}
        prefijos = _normalizar_lista_upper(clas.get("id_prefijo"))
        if prefijos and any(id_upper.startswith(p) for p in prefijos):
            return cod
        det_tokens = _normalizar_lista_upper(clas.get("detalle_contiene"))
        if det_tokens and any(tok in detalle for tok in det_tokens):
            return cod
        canal_tokens = _normalizar_lista_upper(clas.get("canal_contiene"))
        if canal_tokens and any(
            (tok in canal) or (tok in detalle) or (tok in id_upper) for tok in canal_tokens
        ):
            return cod

    # 2. Reglas por rango numérico de ID (ej. Tienda Nube)
    if tiendas_rango and id_val:
        try:
            num_id = float(id_val)
            for t in tiendas_rango:
                cod = str(t.get("codigo", "")).strip().upper()
                rango = ((t.get("mp") or {}).get("clasificar") or {}).get("id_rango_numerico")
                if isinstance(rango, (list, tuple)) and len(rango) == 2:
                    if float(rango[0]) <= num_id <= float(rango[1]):
                        return cod
        except (TypeError, ValueError):
            pass

    # 3. Tiendas Mercado Libre (canal + prefijo ID + cancelaciones negativas)
    for t in tiendas_ml:
        cod = str(t.get("codigo", "ML")).strip().upper() or "ML"
        mp_cfg = t.get("mp") or {}
        clas = mp_cfg.get("clasificar") or {}
        canales = _normalizar_lista_upper(clas.get("canal_contiene")) or ["MERCADO LIBRE", "MERCADOLIBRE"]
        if any(c in canal for c in canales):
            prefijos = _normalizar_lista_upper(clas.get("id_prefijo")) or ["200"]
            if any(id_upper.startswith(p) for p in prefijos):
                if bool(mp_cfg.get("cancelaciones_negativas", True)) and bruto <= 0:
                    return f"{cod}Ne"
                return cod
            if bruto < 0:
                return "VARIOS"
            return f"{cod} (45)"

    # 4. Logística y otros movimientos declarados en config_negocio
    for item in logistica:
        cod_log = str(item.get("codigo", "")).strip().upper()
        if not cod_log:
            continue
        tokens = _normalizar_lista_upper(item.get("detalle_contiene"))
        if tokens and any(tok in detalle for tok in tokens):
            return cod_log

    # 5. Categorías genéricas de Mercado Pago
    if "LINK DE PAGO" in detalle:
        return "LINKS"
    if bruto < 0 and id_val == "" and (detalle == "" or "VARIOS" in detalle) and id_mp != "":
        return "TRANSFERENCIAS"

    return "VARIOS"


def comprimir_movimientos_ml(
    df,
    col_neto=None,
    col_ret=None,
    col_com=None,
    cod_ml=None,
    ventana_seg=None,
):
    if df.empty:
        return pd.DataFrame(), pd.DataFrame()

    if col_neto is None or col_ret is None or col_com is None:
        col_neto, col_ret, col_com = obtener_cuentas_billetera()
    if cod_ml is None or ventana_seg is None:
        tiendas = get_tiendas(solo_habilitadas=True)
        cod_ml_cfg, mp_ml_cfg = _obtener_config_ml(tiendas)
        if cod_ml is None:
            cod_ml = cod_ml_cfg
        if ventana_seg is None:
            ventana_seg = float(mp_ml_cfg.get("comprimir_ventana_seg", 3))

    df = df.sort_values("Fecha").reset_index(drop=True)
    df["diff"] = df["Fecha"].diff().dt.total_seconds().fillna(0)
    df["group_id"] = (df["diff"] > ventana_seg).cumsum()

    rows_juntados_solo = []
    rows_auditoria = []

    cols_sum = ["Bruto_MP", col_neto, col_ret, col_com, "Envios", "Cupones", "Cargos_MP", "Cupon", "DIF"]

    for _, group in df.groupby("group_id"):
        juntado = group.iloc[0].copy()
        for col in cols_sum:
            if col in group.columns:
                juntado[col] = group[col].sum()

        try:
            b_j = round(float(juntado["Bruto_MP"]), 2)
            n_j = round(float(juntado[col_neto]), 2)
            i_j = round(float(juntado[col_ret]), 2)
            c_j = round(float(juntado[col_com]), 2)
            if "Cupon" in juntado:
                juntado["Cupon"] = 0
            if "Observaciones" in juntado:
                juntado["Observaciones"] = ""
            juntado["DIF"] = round(b_j - (n_j + i_j + c_j), 2)
            if len(group) > 1:
                juntado["Detalle"] = f"{len(group)} Productos"
        except Exception:
            pass

        if len(group) > 1:
            juntado_w = juntado.copy()
            juntado_w["Grupo"] = f"{cod_ml} [Juntado]"
            juntado_w["Rol"] = "Juntado"
            rows_auditoria.append(juntado_w)
            for _, orig_row in group.iterrows():
                orig = orig_row.copy()
                orig["Grupo"] = f"{cod_ml} [Original]"
                orig["Rol"] = "Original"
                rows_auditoria.append(orig)
        else:
            rows_juntados_solo.append(juntado)

    df_solo_juntados = pd.DataFrame(rows_juntados_solo).drop(columns=["diff", "group_id"], errors="ignore")
    df_auditoria = pd.DataFrame(rows_auditoria).drop(columns=["diff", "group_id"], errors="ignore")
    return df_solo_juntados, df_auditoria


def emparejar_cancelaciones_mlne(df, etapa="Pre-compresión", cod_ml="ML"):
    if df.empty:
        return df, pd.DataFrame()
    df_copy = df.copy()
    df_copy["Fecha_dt"] = pd.to_datetime(df_copy["Fecha"], errors="coerce").dt.date

    grp_ne = f"{cod_ml}Ne"
    grp_juntado = f"{cod_ml} [Juntado]"

    mask_ne = (df_copy["Grupo"] == grp_ne) | (
        df_copy["Grupo"].isin([cod_ml, grp_juntado]) & (df_copy["Bruto_MP"] < 0)
    )
    mask_pos = df_copy["Grupo"].isin([cod_ml, grp_juntado]) & (df_copy["Bruto_MP"] > 0)

    df_ne = df_copy[mask_ne].sort_values("Fecha_dt").copy()
    df_pos = df_copy[mask_pos].copy()

    if df_ne.empty or df_pos.empty:
        return df, pd.DataFrame()

    matched_ne_idx, matched_pos_idx, pairs_cancelados = [], [], []
    pos_indices_libres = df_pos.index.tolist()

    for idx_ne, row_ne in df_ne.iterrows():
        bruto_ne_abs = abs(round(float(row_ne["Bruto_MP"]), 2))
        f_ne = row_ne["Fecha_dt"]
        if pd.isna(f_ne):
            continue

        candidatos = []
        for idx_pos in pos_indices_libres:
            row_pos = df_pos.loc[idx_pos]
            bruto_pos = round(float(row_pos["Bruto_MP"]), 2)
            f_pos = row_pos["Fecha_dt"]
            if pd.isna(f_pos):
                continue

            if abs(bruto_pos - bruto_ne_abs) <= 0.5 and f_pos <= f_ne:
                dias_diff = (f_ne - f_pos).days
                candidatos.append((dias_diff, idx_pos))

        if candidatos:
            candidatos.sort(key=lambda x: x[0])
            best_match_idx = candidatos[0][1]
            row_pos_match = df_pos.loc[best_match_idx]

            r_pos_dict = row_pos_match.drop(labels=["Fecha_dt"], errors="ignore").to_dict()
            r_pos_dict["Rol_Cancelacion"] = f"{cod_ml} (Positivo Cancelado)"
            r_pos_dict["Etapa_Emparejamiento"] = etapa

            r_ne_dict = row_ne.drop(labels=["Fecha_dt"], errors="ignore").to_dict()
            r_ne_dict["Rol_Cancelacion"] = f"{grp_ne} (Negativo)"
            r_ne_dict["Etapa_Emparejamiento"] = etapa

            pairs_cancelados.extend([r_pos_dict, r_ne_dict])
            matched_ne_idx.append(idx_ne)
            matched_pos_idx.append(best_match_idx)
            pos_indices_libres.remove(best_match_idx)

    if pairs_cancelados:
        all_matched_indices = set(matched_ne_idx + matched_pos_idx)
        df_restante = df.drop(index=list(all_matched_indices)).reset_index(drop=True)
        df_cancelados = pd.DataFrame(pairs_cancelados)
        return df_restante, df_cancelados
    return df, pd.DataFrame()


def comprimir_movimientos_varios(
    df,
    col_neto=None,
    col_ret=None,
    col_com=None,
    grupos_core=None,
):
    if df.empty:
        return pd.DataFrame()

    if col_neto is None or col_ret is None or col_com is None:
        col_neto, col_ret, col_com = obtener_cuentas_billetera()
    if grupos_core is None:
        tiendas = get_tiendas(solo_habilitadas=True)
        cod_ml, _ = _obtener_config_ml(tiendas)
        grupos_core = [
            str(t.get("codigo", "")).strip().upper()
            for t in tiendas
            if str(t.get("plataforma", "")).strip().lower() != "custom_pdf" and t.get("codigo")
        ] + [f"{cod_ml}Ne"]

    df["ID_MP"] = df["ID_MP"].astype(str).replace(["nan", "None", "0", "0.0"], "")

    mask_has_id = df["ID_MP"] != ""
    df_con_id = df[mask_has_id].copy()
    df_sin_id = df[~mask_has_id].copy()

    mask_core = df_con_id["Grupo"].isin(grupos_core)
    df_core = df_con_id[mask_core].copy()
    df_satelites = df_con_id[~mask_core].copy()

    df_res_sat = []
    for _, group in df_satelites.groupby("ID_MP"):
        if len(group) > 1:
            group = group.assign(abs_neto=group[col_neto].abs()).sort_values("abs_neto", ascending=False)
            juntado = group.iloc[0].copy()
            cols_to_sum = ["Bruto_MP", col_com, "Envios", "Cupones", "Cargos_MP"]
            if "Cupon" in group.columns:
                cols_to_sum.append("Cupon")
            for col in cols_to_sum:
                if col in group.columns:
                    juntado[col] = group[col].sum()
            juntado[col_neto] = group.iloc[0][col_neto]
            juntado[col_ret] = group[col_ret].sum() + group.iloc[1:][col_neto].sum()
            juntado["DIF"] = round(
                juntado["Bruto_MP"] - (juntado[col_neto] + juntado[col_ret] + juntado[col_com]),
                2,
            )
            df_res_sat.append(juntado)
        else:
            df_res_sat.append(group.iloc[0])

    final_df = pd.concat([df_core, pd.DataFrame(df_res_sat), df_sin_id], ignore_index=True)
    if "abs_neto" in final_df.columns:
        final_df = final_df.drop(columns=["abs_neto"])
    return final_df


def filtrar_movimientos_cancelados(df_final, df_mlne_cancelados_totales, mes, anio, ignorar_cancelados="1"):
    es_ignorar = str(ignorar_cancelados).strip().upper() in ["1", "S", "Y", "TRUE"]
    if not es_ignorar:
        return df_final, df_mlne_cancelados_totales

    try:
        procesar_cancelados(mes, anio)
    except Exception:
        pass

    canc_ids, canc_id_mps, canc_facts = set(), set(), set()
    dir_canc_proc = obtener_ruta("cancelados_procesados")

    file_movs_candidates = [
        os.path.join(dir_canc_proc, f"Movs_Cancelados_{mes}_{anio}.json"),
    ]
    file_movs_json = next((p for p in file_movs_candidates if os.path.exists(p)), None)
    if file_movs_json:
        try:
            with open(file_movs_json, "r", encoding="utf-8") as f:
                canc_data = json.load(f)
            for item in canc_data:
                if item.get("ID"):
                    canc_ids.add(str(item.get("ID")).strip().upper())
                if item.get("ID_MP"):
                    canc_id_mps.add(str(item.get("ID_MP")).strip().upper())
        except Exception as e:
            print(f"  [AVISO] Error en {os.path.basename(file_movs_json)}: {e}")

    file_fact_candidates = [
        os.path.join(dir_canc_proc, f"Facturas_Canceladas_{mes}_{anio}.json"),
    ]
    file_fact_json = next((p for p in file_fact_candidates if os.path.exists(p)), None)
    if file_fact_json:
        try:
            with open(file_fact_json, "r", encoding="utf-8") as f:
                fact_data = json.load(f)
            for item in fact_data:
                if item.get("Factura"):
                    canc_facts.add(str(item.get("Factura")).strip().upper())
        except Exception as e:
            print(f"  [AVISO] Error en {os.path.basename(file_fact_json)}: {e}")

    if not (canc_ids or canc_id_mps or canc_facts):
        return df_final, df_mlne_cancelados_totales

    todos_los_cancelados = canc_ids | canc_id_mps | canc_facts

    id_series = df_final["ID"].astype(str).str.strip().str.upper()
    id_mp_series = (
        df_final["ID_MP"].astype(str).str.strip().str.upper()
        if "ID_MP" in df_final.columns
        else pd.Series([""] * len(df_final))
    )
    detalle_series = (
        df_final["Detalle"].astype(str).str.strip().str.upper()
        if "Detalle" in df_final.columns
        else pd.Series([""] * len(df_final))
    )

    mask_total = (
        id_series.isin(todos_los_cancelados)
        | id_mp_series.isin(todos_los_cancelados)
        | detalle_series.isin(todos_los_cancelados)
    )
    df_final = df_final[~mask_total].copy()

    if not df_mlne_cancelados_totales.empty:
        id_canc_series = df_mlne_cancelados_totales["ID"].astype(str).str.strip().str.upper()
        id_mp_canc_series = (
            df_mlne_cancelados_totales["ID_MP"].astype(str).str.strip().str.upper()
            if "ID_MP" in df_mlne_cancelados_totales.columns
            else pd.Series([""] * len(df_mlne_cancelados_totales))
        )
        mask_c = id_canc_series.isin(todos_los_cancelados) | id_mp_canc_series.isin(todos_los_cancelados)
        df_mlne_cancelados_totales = df_mlne_cancelados_totales[~mask_c].copy()

    return df_final, df_mlne_cancelados_totales


def clasificar_movimientos_mp(df_raw: pd.DataFrame, mes: str, anio: str, ignorar_cancelados: str = "1"):
    """
    Procesa, clasifica y comprime el DataFrame limpio de MP de forma data-driven
    usando `config_negocio` (cuentas de billetera, tiendas y logística).
    Retorna `(df_final, df_mlne_cancelados_totales)`.
    """
    if df_raw.empty:
        return pd.DataFrame(), pd.DataFrame()

    col_neto, col_ret, col_com = obtener_cuentas_billetera()
    tiendas = get_tiendas(solo_habilitadas=True)
    logistica = get_logistica_mp()
    cod_ml, mp_ml_cfg = _obtener_config_ml(tiendas)
    ventana_ml = float(mp_ml_cfg.get("comprimir_ventana_seg", 3))
    grp_ml_ne = f"{cod_ml}Ne"

    df_final = df_raw.copy()
    df_final["Grupo"] = df_final.apply(lambda r: categorizar_fila(r, tiendas=tiendas, logistica=logistica), axis=1)
    df_final.loc[~df_final["Grupo"].astype(str).str.contains(cod_ml, regex=False), "Cupones"] = 0

    mask_ml_corr = (df_final["Grupo"].astype(str).str.contains(cod_ml, regex=False)) & (
        df_final[col_com].abs() > df_final[col_neto].abs()
    )
    if mask_ml_corr.any():
        df_final.loc[mask_ml_corr, "Bruto_MP"] -= df_final.loc[mask_ml_corr, "Envios"]
        df_final.loc[mask_ml_corr, col_com] -= df_final.loc[mask_ml_corr, "Envios"]

    df_final["DIF"] = (
        df_final["Bruto_MP"] - (df_final[col_neto] + df_final[col_ret] + df_final[col_com])
    ).round(2)

    grupos_resta_ret = {
        str(item.get("codigo", "")).strip().upper()
        for item in logistica
        if str(item.get("formula_neto", "")).strip().lower() == "resta_ret"
    }
    if grupos_resta_ret:
        mask_rr = df_final["Grupo"].astype(str).str.upper().isin(grupos_resta_ret)
        if mask_rr.any():
            df_final.loc[mask_rr, "DIF"] = (
                df_final.loc[mask_rr, "Bruto_MP"]
                - (df_final.loc[mask_rr, col_neto] - df_final.loc[mask_rr, col_ret] + df_final.loc[mask_rr, col_com])
            ).round(2)

    cols = [
        "Grupo",
        "ID",
        "ID_MP",
        "Detalle",
        "Fecha",
        "Bruto_MP",
        col_neto,
        col_ret,
        col_com,
        "Envios",
        "Cupones",
        "Cargos_MP",
        "Cupon",
        "DIF",
        "Observaciones",
    ]
    cols = [c for c in cols if c in df_final.columns]
    df_final = df_final[cols]

    grupos_core = [
        str(t.get("codigo", "")).strip().upper()
        for t in tiendas
        if str(t.get("plataforma", "")).strip().lower() != "custom_pdf" and t.get("codigo")
    ] + [grp_ml_ne]

    df_final = comprimir_movimientos_varios(
        df_final,
        col_neto=col_neto,
        col_ret=col_ret,
        col_com=col_com,
        grupos_core=grupos_core,
    )

    df_ml_all = df_final[df_final["Grupo"].isin([cod_ml, grp_ml_ne])].copy()
    df_mlne_canc_p1, df_mlne_canc_p2 = pd.DataFrame(), pd.DataFrame()

    if not df_ml_all.empty:
        df_ml_p1_restante, df_mlne_canc_p1 = emparejar_cancelaciones_mlne(
            df_ml_all, etapa="Pre-compresión", cod_ml=cod_ml
        )

        df_ml_pos_restante = df_ml_p1_restante[df_ml_p1_restante["Grupo"] == cod_ml].copy()
        df_ml_ready, df_ml_auditoria = pd.DataFrame(), pd.DataFrame()
        if not df_ml_pos_restante.empty:
            df_ml_ready, df_ml_auditoria = comprimir_movimientos_ml(
                df_ml_pos_restante,
                col_neto=col_neto,
                col_ret=col_ret,
                col_com=col_com,
                cod_ml=cod_ml,
                ventana_seg=ventana_ml,
            )

        df_mlne_rem = df_ml_p1_restante[df_ml_p1_restante["Grupo"] == grp_ml_ne].copy()
        if not df_mlne_rem.empty and not df_ml_ready.empty:
            df_ml_post_pool = pd.concat([df_ml_ready, df_mlne_rem], ignore_index=True)
            df_ml_ready, df_mlne_canc_p2 = emparejar_cancelaciones_mlne(
                df_ml_post_pool, etapa="Post-compresión", cod_ml=cod_ml
            )

        df_otros = df_final[~df_final["Grupo"].isin([cod_ml, grp_ml_ne])].copy()
        df_final = pd.concat([df_otros, df_ml_ready, df_ml_auditoria], ignore_index=True)

    df_mlne_cancelados_totales = pd.concat([df_mlne_canc_p1, df_mlne_canc_p2], ignore_index=True)

    df_final, df_mlne_cancelados_totales = filtrar_movimientos_cancelados(
        df_final, df_mlne_cancelados_totales, mes, anio, ignorar_cancelados
    )

    tiendas_no_ml_no_ext = [
        str(t["codigo"]).strip().upper()
        for t in tiendas
        if str(t.get("plataforma", "")).strip().lower() not in ("mercadolibre", "custom_pdf")
        and t.get("codigo")
    ]
    tiendas_ext = [
        str(t["codigo"]).strip().upper()
        for t in tiendas
        if str(t.get("plataforma", "")).strip().lower() == "custom_pdf" and t.get("codigo")
    ]
    cods_log = [str(item["codigo"]).strip().upper() for item in logistica if item.get("codigo")]

    orden_grupos_final = list(
        dict.fromkeys(
            tiendas_no_ml_no_ext
            + [cod_ml, f"{cod_ml} [Juntado]", f"{cod_ml} [Original]", grp_ml_ne]
            + cods_log
            + ["LINKS"]
            + tiendas_ext
            + [f"{cod_ml} (45)", "TRANSFERENCIAS", "VARIOS"]
        )
    )
    presentes = list(df_final["Grupo"].unique())
    categorias = [g for g in orden_grupos_final if g in presentes] + [
        g for g in presentes if g not in orden_grupos_final
    ]
    df_final["Grupo"] = pd.Categorical(df_final["Grupo"], categories=categorias, ordered=True)
    df_final = df_final.sort_values(["Grupo", "Fecha"], ascending=[True, True])

    return df_final, df_mlne_cancelados_totales


def procesar_movimientos_mp(mes: str, anio: str, ignorar_cancelados: bool = True) -> bool:
    """
    Lee el reporte crudo de MP mediante `in_movimientos`, aplica clasificación,
    filtrado y compresión, y guarda `MP_Leido-AAAA-MM.xlsx`.
    """
    path_movs_mp_clasificados = obtener_ruta("movs_mp_clasificados")

    df_raw = leer_reporte_mp_crudo(mes, anio)
    if df_raw.empty:
        print(f"  [AVISO] No hay datos de MP para procesar en {mes}/{anio}")
        return False

    ign_flag = "1" if ignorar_cancelados else "0"
    df_final, df_mlne_canc = clasificar_movimientos_mp(df_raw, mes, anio, ign_flag)

    os.makedirs(path_movs_mp_clasificados, exist_ok=True)
    file_out = os.path.join(path_movs_mp_clasificados, f"MP_Leido-{anio}-{mes}.xlsx")

    with pd.ExcelWriter(file_out, engine="openpyxl") as writer:
        df_final.to_excel(writer, sheet_name="MP_Leido", index=False)
        if not df_mlne_canc.empty:
            df_mlne_canc.to_excel(writer, sheet_name="MLNe Cancelados", index=False)

    return True
