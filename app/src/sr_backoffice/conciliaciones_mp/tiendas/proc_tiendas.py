import os
import json
import calendar
from datetime import date

import pandas as pd

from sr_backoffice.core.config_negocio import get_erp_config, get_logistica_mp, get_tiendas
from sr_backoffice.conciliaciones_mp.ingesta_mp.in_movimientos import obtener_cuentas_billetera
from sr_backoffice.conciliaciones_mp.tiendas.in_pagonube import leer_reporte_pagonube
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def _obtener_contexto_tiendas():
    erp_cfg = get_erp_config()
    col_neto, col_ret, col_com = obtener_cuentas_billetera()
    cliente_cf = str(erp_cfg.get("cliente_consumidor_final", "CF_GENERAL")).strip() or "CF_GENERAL"
    tiendas = get_tiendas(solo_habilitadas=True)
    logistica = get_logistica_mp()

    cod_ml = "ML"
    cod_tn = "TN"
    codigos_custom_pdf: set[str] = set()
    tiendas_por_codigo: dict[str, dict] = {}

    for t in tiendas:
        cod = str(t.get("codigo", "")).strip().upper()
        plat = str(t.get("plataforma", "")).strip().lower()
        if not cod:
            continue
        tiendas_por_codigo[cod] = t
        if plat == "mercadolibre":
            cod_ml = cod
        elif plat == "tiendanube":
            cod_tn = cod
        elif plat == "custom_pdf":
            codigos_custom_pdf.add(cod)

    grupos_abs = {
        str(item.get("codigo", "")).strip().upper()
        for item in logistica
        if item.get("codigo") and bool(item.get("comparar_abs", True))
    }
    grupos_resta_ret = {
        str(item.get("codigo", "")).strip().upper()
        for item in logistica
        if item.get("codigo") and str(item.get("formula_neto", "")).strip().lower() == "resta_ret"
    }

    return {
        "col_neto": col_neto,
        "col_ret": col_ret,
        "col_com": col_com,
        "cliente_cf": cliente_cf,
        "tiendas": tiendas,
        "tiendas_por_codigo": tiendas_por_codigo,
        "logistica": logistica,
        "cod_ml": cod_ml,
        "cod_tn": cod_tn,
        "codigos_custom_pdf": codigos_custom_pdf,
        "grupos_abs": grupos_abs,
        "grupos_resta_ret": grupos_resta_ret,
    }


def aplicar_logica_matcheo_separado(df_mp, df_comp, nombre_grupo=""):
    """
    Realiza el matcheo por montos y busca la mejor coincidencia por cercanía de fecha.
    """
    if df_mp.empty or df_comp.empty:
        return df_mp.copy(), df_comp.copy(), pd.DataFrame()

    ctx = _obtener_contexto_tiendas()
    col_neto = ctx["col_neto"]
    col_ret = ctx["col_ret"]
    col_com = ctx["col_com"]

    mp, cp = df_mp.copy(), df_comp.copy()
    mp["Fecha_dt"] = pd.to_datetime(mp["Fecha"], errors="coerce").dt.date
    cp["Fecha_dt"] = pd.to_datetime(cp["Fecha"], errors="coerce").dt.date

    for col in ["Bruto_MP", col_neto, col_ret, col_com, "Cupones"]:
        if col in mp.columns:
            mp[col] = pd.to_numeric(mp[col], errors="coerce").fillna(0)
    cp["Monto"] = pd.to_numeric(cp["Monto"], errors="coerce").fillna(0)

    mp_idx_match, cp_idx_match = set(), set()
    matched_data = []
    tolerance = 20

    grupo_u = str(nombre_grupo).strip().upper()
    tienda_cfg = ctx["tiendas_por_codigo"].get(grupo_u)
    mp_cfg = (tienda_cfg.get("mp") or {}) if tienda_cfg else {}
    pasadas = [str(p).strip().upper() for p in mp_cfg.get("pasadas", ["NETO", "BRUTO"])]
    ajustes_envio_fijos = [float(x) for x in (mp_cfg.get("ajustes_envio_fijos") or [])]

    es_especial = grupo_u in ctx["grupos_abs"]
    usa_resta_ret = grupo_u in ctx["grupos_resta_ret"]
    tiene_col_cliente = (grupo_u in ctx["codigos_custom_pdf"]) or (grupo_u == "FACTURAS A")

    for pasada in pasadas:
        candidatos_pasada = []

        for idx_m, row_m in mp.iterrows():
            if idx_m in mp_idx_match:
                continue

            f_m = row_m["Fecha_dt"]
            if pd.isna(f_m):
                continue

            m_m = float(row_m["Bruto_MP"])
            if usa_resta_ret:
                m_sum = float(row_m[col_neto] - row_m[col_ret] + row_m[col_com])
            else:
                m_sum = float(row_m[col_neto] + row_m[col_ret] + row_m[col_com])

            for idx_c, row_cp in cp.iterrows():
                if idx_c in cp_idx_match:
                    continue

                f_c = row_cp["Fecha_dt"]
                if pd.isna(f_c):
                    continue

                m_c = float(row_cp["Monto"])
                match_ok = False
                com_val = float(row_m[col_com])

                if pasada == "NETO":
                    match_ok = (
                        (abs(abs(m_sum) - abs(m_c)) <= tolerance)
                        if es_especial
                        else (abs(m_sum - m_c) <= tolerance)
                    )
                elif pasada == "BRUTO":
                    match_ok = (
                        (abs(abs(m_m) - abs(m_c)) <= tolerance)
                        if es_especial
                        else (abs(m_m - m_c) <= tolerance)
                    )
                elif pasada in ("NETO_ENVIO", "NETO_SPECIAL") and ajustes_envio_fijos:
                    cargos_val = float(row_m.get("Cargos_MP", 0))
                    for ajuste in ajustes_envio_fijos:
                        m_sum_aj = float(row_m[col_neto] + row_m[col_ret] + cargos_val + ajuste)
                        if abs(m_sum_aj - m_c) <= tolerance:
                            match_ok = True
                            com_val = cargos_val + ajuste
                            break

                if match_ok and f_m <= f_c:
                    dias_diff = (f_c - f_m).days
                    candidatos_pasada.append((dias_diff, idx_m, idx_c, com_val))

        candidatos_pasada.sort(key=lambda x: x[0])

        for _, idx_m, idx_c, com_val in candidatos_pasada:
            if idx_m in mp_idx_match or idx_c in cp_idx_match:
                continue

            row_m = mp.loc[idx_m]
            row_cp = cp.loc[idx_c]

            m_comp = float(row_cp["Monto"])
            if usa_resta_ret:
                m_mp_neto = float(row_m[col_neto] - row_m[col_ret] + com_val)
            else:
                m_mp_neto = float(row_m[col_neto] + row_m[col_ret] + com_val)

            id_m = row_m.get("ID", "")
            if pd.isna(id_m):
                id_m = ""
            id_mp_val = row_m.get("ID_MP", "")
            if pd.isna(id_mp_val):
                id_mp_val = ""

            item = {
                "Fecha Fact": row_cp["Fecha"],
                "Monto Bruto": row_cp["Monto"],
                "Factura": row_cp["NroFactura"],
                "Fecha dep": row_m["Fecha"],
                col_neto: row_m[col_neto],
                col_ret: row_m[col_ret],
                col_com: com_val,
                "Diff": round(m_comp - m_mp_neto, 2),
                "Cupones": row_m.get("Cupones", 0),
                "ID": str(id_m),
                "ID_MP": str(id_mp_val),
            }
            if tiene_col_cliente and "CodigoCliente" in row_cp:
                item = {"Cliente": row_cp["CodigoCliente"], **item}

            matched_data.append(item)
            mp_idx_match.add(idx_m)
            cp_idx_match.add(idx_c)

    mp_p = mp.drop(index=list(mp_idx_match)).drop(columns=["Fecha_dt"], errors="ignore").reset_index(drop=True)
    cp_p = cp.drop(index=list(cp_idx_match)).drop(columns=["Fecha_dt"], errors="ignore").reset_index(drop=True)

    return mp_p, cp_p, pd.DataFrame(matched_data)


def matchear_grupo_individual(grupo, df_m, df_cp, cutoff_date):
    _ = cutoff_date
    ctx = _obtener_contexto_tiendas()
    col_neto = ctx["col_neto"]
    col_ret = ctx["col_ret"]
    col_com = ctx["col_com"]

    grupo_u = str(grupo).strip().upper()
    tienda_cfg = ctx["tiendas_por_codigo"].get(grupo_u)
    es_ml = bool(tienda_cfg and str(tienda_cfg.get("plataforma", "")).strip().lower() == "mercadolibre")
    tiene_col_cliente = (grupo_u in ctx["codigos_custom_pdf"]) or (grupo_u == "FACTURAS A")

    mp_p, cp_p, matched = aplicar_logica_matcheo_separado(df_m, df_cp, grupo)
    if es_ml and not mp_p.empty and not cp_p.empty:
        mp_p_corr = mp_p.copy()
        if "Envios" in mp_p_corr.columns:
            cargos_val = mp_p_corr["Cargos_MP"] if "Cargos_MP" in mp_p_corr.columns else 0
            mp_p_corr[col_com] = (cargos_val + mp_p_corr["Envios"]).round(2)
        mp_p_final, cp_p_final, matched_extra = aplicar_logica_matcheo_separado(mp_p_corr, cp_p, grupo)
        if not matched_extra.empty:
            matched = pd.concat([matched, matched_extra], ignore_index=True)
            mp_p, cp_p = mp_p_final, cp_p_final

    if not matched.empty and not cp_p.empty:
        nuevos_matches_nceb = []
        cp_indices_a_quitar = []
        for idx_m, row_m in matched.iterrows():
            diff_m = float(row_m["Diff"])
            if abs(diff_m) > 0:
                for idx_c, row_c in cp_p.iterrows():
                    if idx_c in cp_indices_a_quitar:
                        continue
                    monto_c = float(row_c["Monto"])
                    fact_c = str(row_c["NroFactura"]).upper()
                    if abs(monto_c + diff_m) < 1 and "NCEB" in fact_c:
                        nceb_row = {
                            "Fecha Fact": row_c["Fecha"],
                            "Monto Bruto": row_c["Monto"],
                            "Factura": row_c["NroFactura"],
                            "Fecha dep": "-",
                            col_neto: "Cancela el diff",
                            col_ret: "de arriba",
                            col_com: "-",
                            "Diff": round(monto_c, 2),
                            "Cupones": "-",
                        }
                        if tiene_col_cliente and "CodigoCliente" in row_c:
                            nceb_row = {"Cliente": row_c["CodigoCliente"], **nceb_row}
                        nuevos_matches_nceb.append((idx_m, nceb_row))
                        cp_indices_a_quitar.append(idx_c)
                        break
        if nuevos_matches_nceb:
            res_list = []
            nceb_dict = {idx: row for idx, row in nuevos_matches_nceb}
            for idx, row in matched.iterrows():
                res_list.append(row.to_dict())
                if idx in nceb_dict:
                    res_list.append(nceb_dict[idx])
            matched = pd.DataFrame(res_list)
            cp_p = cp_p.drop(cp_indices_a_quitar).reset_index(drop=True)

    if not cp_p.empty:
        matches_cp_internos = []
        quitar_de_cp = []
        df_febs = cp_p[cp_p["NroFactura"].str.contains("FEB", na=False, case=False)].copy()
        df_ncs = cp_p[cp_p["NroFactura"].str.contains("NCEB", na=False, case=False)].copy()
        for idx_f, row_f in df_febs.iterrows():
            if idx_f in quitar_de_cp:
                continue
            m_f = float(row_f["Monto"])
            f_f = row_f["Fecha"]
            for idx_n, row_n in df_ncs.iterrows():
                if idx_n in quitar_de_cp:
                    continue
                m_n = float(row_n["Monto"])
                f_n = row_n["Fecha"]
                if abs(m_f + m_n) < 1 and f_n >= f_f:
                    quitar_de_cp.extend([idx_f, idx_n])
                    item_f = {
                        "Fecha Fact": row_f["Fecha"],
                        "Monto Bruto": row_f["Monto"],
                        "Factura": row_f["NroFactura"],
                        "Fecha dep": "-",
                        col_neto: "Cancela con NC",
                        col_ret: row_n["NroFactura"],
                        col_com: "-",
                        "Diff": round(m_f, 2),
                        "Cupones": "-",
                    }
                    item_n = {
                        "Fecha Fact": row_n["Fecha"],
                        "Monto Bruto": row_n["Monto"],
                        "Factura": row_n["NroFactura"],
                        "Fecha dep": "-",
                        col_neto: "Cancela Factura",
                        col_ret: row_f["NroFactura"],
                        col_com: "-",
                        "Diff": round(m_n, 2),
                        "Cupones": "-",
                    }
                    if tiene_col_cliente:
                        if "CodigoCliente" in row_f:
                            item_f = {"Cliente": row_f["CodigoCliente"], **item_f}
                        if "CodigoCliente" in row_n:
                            item_n = {"Cliente": row_n["CodigoCliente"], **item_n}
                    matches_cp_internos.append(item_f)
                    matches_cp_internos.append(item_n)
                    break
        if matches_cp_internos:
            matched = pd.concat([matched, pd.DataFrame(matches_cp_internos)], ignore_index=True)
            cp_p = cp_p.drop(quitar_de_cp).reset_index(drop=True)

    return matched, mp_p, cp_p


def alinear_tiendas_pendientes(*args):
    mp_list, cp_list = [], []
    for i in range(0, len(args), 2):
        mp_sub, cp_sub = args[i], args[i + 1]
        if not mp_sub.empty:
            mp_list.append(mp_sub)
        if not cp_sub.empty:
            cp_list.append(cp_sub)
    mp_p = pd.concat(mp_list, ignore_index=True) if mp_list else pd.DataFrame()
    cp_p = pd.concat(cp_list, ignore_index=True) if cp_list else pd.DataFrame()
    return mp_p, cp_p


def matchear_facturas_a(df_mp_all, df_cp_all, cutoff_date):
    """
    Matchea Facturas A (FACPA) contra movimientos de Mercado Pago según las tiendas
    habilitadas en `config_negocio` por coincidencia con el monto bruto.
    """
    _ = cutoff_date
    ctx = _obtener_contexto_tiendas()
    tiendas_fa = [
        t for t in ctx["tiendas"] if str(t.get("plataforma", "")).strip().lower() != "custom_pdf" and t.get("codigo")
    ]
    codigos_fa = [str(t["codigo"]).strip().upper() for t in tiendas_fa]

    origen_series = (
        df_cp_all["Origen"] if "Origen" in df_cp_all.columns else pd.Series([""] * len(df_cp_all), index=df_cp_all.index)
    )
    mask_fa = (origen_series == "FacturasA") | (
        df_cp_all["NroFactura"].astype(str).str.contains("FACPA", case=False, na=False)
        & df_cp_all["Tienda"].astype(str).str.upper().isin(codigos_fa)
    )
    cp_fa = df_cp_all[mask_fa].copy()
    if cp_fa.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), df_mp_all, df_cp_all

    df_cp_restante = df_cp_all[~mask_fa].copy()

    matched_parts = []
    cp_p_parts = []
    mp_ids_matched = set()

    for t in tiendas_fa:
        cod = str(t["codigo"]).strip().upper()
        plat = str(t.get("plataforma", "")).strip().lower()
        cp_sub = cp_fa[cp_fa["Tienda"].astype(str).str.upper() == cod].copy()
        if cp_sub.empty:
            continue
        if plat == "mercadolibre":
            mp_sub = df_mp_all[df_mp_all["Grupo"].isin([cod, f"{cod} [Juntado]"])].copy()
        else:
            mp_sub = df_mp_all[df_mp_all["Grupo"] == cod].copy()

        _, cp_p_sub, matched_sub = aplicar_logica_matcheo_separado(mp_sub, cp_sub, "Facturas A")
        if not matched_sub.empty:
            matched_parts.append(matched_sub)
            for _, r in matched_sub.iterrows():
                id_val = str(r.get("ID_MP", "")).strip()
                if id_val and id_val != "nan":
                    mp_ids_matched.add(id_val)
                id_m = str(r.get("ID", "")).strip()
                if id_m and id_m != "nan":
                    mp_ids_matched.add(id_m)
        if not cp_p_sub.empty:
            cp_p_parts.append(cp_p_sub)

    matched_fa = pd.concat(matched_parts, ignore_index=True) if matched_parts else pd.DataFrame()
    cp_p_fa = pd.concat(cp_p_parts, ignore_index=True) if cp_p_parts else pd.DataFrame()
    mp_p_fa = pd.DataFrame()

    if not matched_fa.empty:
        matched_fa = matched_fa.drop(columns=[" ", "ID", "ID_MP"], errors="ignore")

    if mp_ids_matched:
        mask_mp_matched = (
            df_mp_all["ID_MP"].astype(str).str.strip().isin(mp_ids_matched)
            | df_mp_all["ID"].astype(str).str.strip().isin(mp_ids_matched)
        )
        df_mp_all_restante = df_mp_all[~mask_mp_matched].copy()
    else:
        df_mp_all_restante = df_mp_all.copy()

    return matched_fa, mp_p_fa, cp_p_fa, df_mp_all_restante, df_cp_restante


def procesar_pago_nube(df_cp_all, mes, anio):
    """
    Cruza las ventas de Pago Nube con los comprobantes pendientes de la tienda Tienda Nube / CFINAL.
    Retira los comprobantes coincidentes de `df_cp_all` para que no pasen a MP.
    Retorna `(df_res_pn, df_cp_all_restante)`.
    """
    try:
        df_pn = leer_reporte_pagonube(mes, anio)
    except Exception as e:
        print(f"  [AVISO] No se pudo leer Pago Nube: {e}")
        df_pn = pd.DataFrame()

    if df_pn.empty:
        return pd.DataFrame(), df_cp_all

    ctx = _obtener_contexto_tiendas()
    cod_tn = ctx["cod_tn"]
    tn_cfg = ctx["tiendas_por_codigo"].get(cod_tn) or {}
    tn_legacy = [str(c).strip().upper() for c in ((tn_cfg.get("mp") or {}).get("clientes_erp_legacy") or []) if str(c).strip()]
    clientes_tn = {ctx["cliente_cf"].upper()} | set(tn_legacy)

    df_cp = df_cp_all.copy()
    mask_tn = df_cp["Tienda"].astype(str).str.upper().isin([cod_tn, "CFINAL"]) | df_cp["Cliente"].astype(str).str.strip().str.upper().isin(clientes_tn)
    cp_tn = df_cp[mask_tn].copy()

    matched_pn = []
    cp_matched_idx = set()

    for _, row_pn in df_pn.iterrows():
        nro_venta = str(row_pn["NumeroVenta"]).strip()
        monto_pn = float(row_pn["MontoVenta"])
        fecha_pn = row_pn["Fecha"]

        best_match_idx = None
        min_diff_dias = 999999

        for idx_c, row_c in cp_tn.iterrows():
            if idx_c in cp_matched_idx:
                continue

            monto_c = float(row_c["Monto"])
            or_val = str(row_c.get("OR", "")).strip() if pd.notna(row_c.get("OR", "")) else ""

            match_or = or_val != "" and or_val == nro_venta
            match_monto = abs(monto_c - monto_pn) <= 1.0

            if match_or:
                best_match_idx = idx_c
                break

            if match_monto:
                d_c = pd.to_datetime(row_c["Fecha"], errors="coerce")
                d_pn = pd.to_datetime(fecha_pn, errors="coerce")
                diff_d = abs((d_c - d_pn).days) if pd.notna(d_c) and pd.notna(d_pn) else 0
                if diff_d < min_diff_dias:
                    min_diff_dias = diff_d
                    best_match_idx = idx_c

        if best_match_idx is not None:
            row_match = cp_tn.loc[best_match_idx]
            cp_matched_idx.add(best_match_idx)
            m_fact = float(row_match["Monto"])
            neto_val = float(row_pn["ValorNeto"])
            imp_val = float(row_pn["Impuestos"])
            tasa_val = float(row_pn["TasaPagoNube"])
            matched_pn.append(
                {
                    "Fecha Fact": row_match["Fecha"],
                    "Monto Fact": m_fact,
                    "Factura": row_match["NroFactura"],
                    "Fecha dep": fecha_pn,
                    "Neto": neto_val,
                    "Impuestos": imp_val,
                    "Tasa/Cargos": tasa_val,
                    "Diff": round(m_fact - (neto_val + imp_val + tasa_val), 2),
                }
            )
        else:
            neto_val = float(row_pn["ValorNeto"])
            imp_val = float(row_pn["Impuestos"])
            tasa_val = float(row_pn["TasaPagoNube"])
            matched_pn.append(
                {
                    "Fecha Fact": None,
                    "Monto Fact": 0.0,
                    "Factura": "Sin Factura",
                    "Fecha dep": fecha_pn,
                    "Neto": neto_val,
                    "Impuestos": imp_val,
                    "Tasa/Cargos": tasa_val,
                    "Diff": round(0.0 - (neto_val + imp_val + tasa_val), 2),
                }
            )

    df_cp_restante = df_cp.drop(index=list(cp_matched_idx)).reset_index(drop=True)
    df_res_pn = pd.DataFrame(matched_pn)
    return df_res_pn, df_cp_restante


def ejecutar_matcheo_tiendas_core(mes: str, anio: str, ignorar_cancelados="1"):
    """
    Ejecuta el motor contable puro de matcheo de Tiendas (Pandas) parametrizado vía `config_negocio`.
    Retorna diccionario con resultados estructurados.
    """
    f_mp = os.path.join(obtener_ruta("movs_mp_clasificados"), f"MP_Leido-{anio}-{mes}.xlsx")
    f_cp = os.path.join(obtener_ruta("comprobantes_procesados"), f"PendProcesados-{anio}-{mes}.xlsx")

    if not os.path.exists(f_mp) or not os.path.exists(f_cp):
        print(f"[ERROR] Archivos de entrada para matcheo no encontrados para {mes}/{anio}")
        return {}

    ctx = _obtener_contexto_tiendas()
    col_neto = ctx["col_neto"]
    col_ret = ctx["col_ret"]
    col_com = ctx["col_com"]
    cod_ml = ctx["cod_ml"]
    cod_tn = ctx["cod_tn"]

    df_mp_all, df_cp_all = pd.read_excel(f_mp), pd.read_excel(f_cp)

    es_ignorar_fact = str(ignorar_cancelados).strip().upper() in ["1", "S", "Y", "TRUE"]
    if es_ignorar_fact and not df_cp_all.empty:
        file_canc_fact = os.path.join(
            obtener_ruta("cancelados_procesados"), f"Facturas_Canceladas_{mes}_{anio}.json"
        )
        if os.path.exists(file_canc_fact):
            try:
                with open(file_canc_fact, "r", encoding="utf-8") as f:
                    canc_data = json.load(f)
                facturas_canceladas = {
                    str(item.get("Factura", "")).strip().upper()
                    for item in canc_data
                    if item.get("Factura")
                }
                if facturas_canceladas:
                    n_antes = len(df_cp_all)
                    nro_series = df_cp_all["NroFactura"].astype(str).str.strip().str.upper()
                    df_cp_all = df_cp_all[~nro_series.isin(facturas_canceladas)].copy()
                    print(
                        f"  [CORE Matcheo Tiendas] Se ignoraron {n_antes - len(df_cp_all)} comprobantes cancelados."
                    )
            except Exception as e:
                print(f"  [AVISO] Error al procesar cancelados: {e}")

    dia_max = (
        "31"
        if df_mp_all.empty
        else str(pd.to_datetime(df_mp_all["Fecha"], errors="coerce").dt.day.max()).zfill(2)
    )
    _, last_day_month = calendar.monthrange(int(anio), int(mes))
    cutoff_date = date(int(anio), int(mes), last_day_month)
    df_aud_ml = df_mp_all[df_mp_all["Grupo"].isin([f"{cod_ml} [Original]", f"{cod_ml} [Juntado]"])].copy()

    resultados_grupos = {}

    # 1. Matcheo tiendas externas (plataforma == "custom_pdf")
    for t_ext in [t for t in ctx["tiendas"] if str(t.get("plataforma", "")).strip().lower() == "custom_pdf"]:
        cod_ext = str(t_ext.get("codigo", "")).strip().upper()
        if not cod_ext:
            continue
        df_m_ext = df_mp_all[df_mp_all["Grupo"] == cod_ext].copy()
        df_cp_ext = df_cp_all[df_cp_all["Tienda"] == cod_ext].copy()
        if not df_m_ext.empty or not df_cp_ext.empty:
            matched_ext, mp_p_ext, cp_p_ext = matchear_grupo_individual(cod_ext, df_m_ext, df_cp_ext, cutoff_date)
            if not matched_ext.empty:
                matched_ext = matched_ext.drop(columns=[" ", "ID", "ID_MP"], errors="ignore")
            if not mp_p_ext.empty:
                df_mp_all.loc[df_mp_all["ID_MP"].isin(mp_p_ext["ID_MP"]), "Grupo"] = cod_tn
                mp_p_ext = pd.DataFrame(columns=mp_p_ext.columns)
            resultados_grupos[cod_ext] = {
                "matched": matched_ext,
                "mp_p": mp_p_ext,
                "cp_p_final": cp_p_ext,
            }
            df_cp_all = df_cp_all[df_cp_all["Tienda"] != cod_ext].copy()

    # 2. Matcheo Facturas A (tiendas activas vs MP)
    matched_fa, mp_p_fa, cp_p_fa, df_mp_all, df_cp_all = matchear_facturas_a(df_mp_all, df_cp_all, cutoff_date)
    resultados_grupos["Facturas A"] = {
        "matched": matched_fa,
        "mp_p": mp_p_fa,
        "cp_p_final": cp_p_fa,
    }

    # 3. Identificación y Extracción Pago Nube (antes de CFINAL)
    df_res_pn, df_cp_all = procesar_pago_nube(df_cp_all, mes, anio)

    # 4. Matcheo CFINAL (tiendas activas no custom_pdf vs MP restante)
    prioridad_plat = {"tiendanube": 0, "woocommerce": 1, "mercadolibre": 2}
    tiendas_cf = [
        t for t in ctx["tiendas"] if str(t.get("plataforma", "")).strip().lower() != "custom_pdf" and t.get("codigo")
    ]
    tiendas_cf.sort(
        key=lambda t: (
            prioridad_plat.get(str(t.get("plataforma", "")).strip().lower(), 1),
            int(t.get("orden", 999)),
            str(t.get("codigo", "")),
        )
    )

    codigos_cf = [str(t["codigo"]).strip().upper() for t in tiendas_cf]
    clientes_cf_pool = {ctx["cliente_cf"].upper()}
    for t in tiendas_cf:
        for cli in ((t.get("mp") or {}).get("clientes_erp_legacy") or []):
            cli_u = str(cli).strip().upper()
            if cli_u:
                clientes_cf_pool.add(cli_u)

    cp_cf_pool = df_cp_all[
        df_cp_all["Tienda"].astype(str).str.upper().isin(codigos_cf + ["CFINAL"])
        | df_cp_all["Cliente"].astype(str).str.strip().str.upper().isin(clientes_cf_pool)
    ].copy()

    matched_cf_list = []
    mp_p_por_tienda = []
    cp_rem = cp_cf_pool

    for t in tiendas_cf:
        cod = str(t["codigo"]).strip().upper()
        plat = str(t.get("plataforma", "")).strip().lower()
        if plat == "mercadolibre":
            mp_sub = df_mp_all[df_mp_all["Grupo"].isin([cod, f"{cod} [Juntado]", f"{cod}Ne"])].copy()
        else:
            mp_sub = df_mp_all[df_mp_all["Grupo"] == cod].copy()
        matched_sub, mp_p_sub, cp_rem = matchear_grupo_individual(cod, mp_sub, cp_rem, cutoff_date)
        matched_cf_list.append(matched_sub)
        mp_p_por_tienda.append(mp_p_sub)

    matched = pd.concat(matched_cf_list, ignore_index=True) if matched_cf_list else pd.DataFrame()
    if not matched.empty:
        matched[" "] = ""
        cols_std = [
            "Fecha Fact",
            "Monto Bruto",
            "Factura",
            "Fecha dep",
            col_neto,
            col_ret,
            col_com,
            "Diff",
            "Cupones",
        ]
        matched = matched[[c for c in cols_std if c in matched.columns] + [" ", "ID", "ID_MP"]]

    pares_alineacion = []
    for idx_t, mp_p_sub in enumerate(mp_p_por_tienda):
        pares_alineacion.append(mp_p_sub)
        pares_alineacion.append(cp_rem if idx_t == 0 else pd.DataFrame())
    if pares_alineacion:
        mp_p, cp_p_final = alinear_tiendas_pendientes(*pares_alineacion)
    else:
        mp_p, cp_p_final = pd.DataFrame(), cp_rem

    resultados_grupos["CFINAL"] = {
        "matched": matched,
        "mp_p": mp_p,
        "cp_p_final": cp_p_final,
    }

    # 5. Canales adicionales: logística configurada + LINKS
    canales_extra = list(
        dict.fromkeys(
            [str(item["codigo"]).strip().upper() for item in ctx["logistica"] if item.get("codigo")] + ["LINKS"]
        )
    )
    for grupo in canales_extra:
        df_m = df_mp_all[df_mp_all["Grupo"] == grupo].copy()
        df_cp = df_cp_all[df_cp_all["Tienda"] == grupo].copy()
        if df_m.empty and df_cp.empty:
            continue
        matched_g, mp_p_g, cp_p_g = matchear_grupo_individual(grupo, df_m, df_cp, cutoff_date)
        if not matched_g.empty:
            matched_g = matched_g.drop(columns=[" ", "ID", "ID_MP"], errors="ignore")
        resultados_grupos[grupo] = {
            "matched": matched_g,
            "mp_p": mp_p_g,
            "cp_p_final": cp_p_g,
        }

    return {
        "df_mp_all": df_mp_all,
        "df_cp_all": df_cp_all,
        "resultados_grupos": resultados_grupos,
        "datos_pagonube": df_res_pn,
        "df_aud_ml": df_aud_ml,
        "dia_max": dia_max,
        "f_mp": f_mp,
        "col_neto": col_neto,
        "col_ret": col_ret,
        "col_com": col_com,
        "cod_ml": cod_ml,
    }
