import os
import re
import json
import math

import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from sr_backoffice.core.config_negocio import get_erp_config, get_logistica_mp, get_tiendas
from sr_backoffice.conciliaciones_mp.ingesta_mp.in_movimientos import obtener_cuentas_billetera
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

_MES_NOMBRE_CFINAL = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
}


def _mapa_clientes_legacy_config() -> dict[str, str]:
    """Devuelve `{CLIENTE_LEGACY_UPPER: CODIGO_TIENDA}` desde `tiendas[].mp.clientes_erp_legacy`."""
    mapa: dict[str, str] = {}
    for tienda in get_tiendas(solo_habilitadas=True):
        cod = str(tienda.get("codigo", "")).strip().upper()
        if not cod:
            continue
        for cli in ((tienda.get("mp") or {}).get("clientes_erp_legacy") or []):
            cli_u = str(cli).strip().upper()
            if cli_u:
                mapa[cli_u] = cod
    return mapa


def _limpiar_nro_factura_legacy(texto, tipo=None):
    if pd.isna(texto):
        return texto
    texto = str(texto).strip()
    match = re.search(r"-(\d+)$", texto)
    if match:
        nro = str(int(match.group(1)))
        prefijo = str(tipo).strip() if tipo and not pd.isna(tipo) else None
        if prefijo:
            return f"{prefijo} - {nro}"
        tipo_match = re.match(r"^([A-Z]+)\s", texto)
        if tipo_match:
            return f"{tipo_match.group(1)} - {nro}"
        return nro
    return texto


def cargar_pendientes_legacy(path_pend_tien, mes=None, anio=None):
    """
    Carga comprobantes emitidos bajo códigos de cliente ERP legacy declarados en
    `tiendas[].mp.clientes_erp_legacy`. Si no hay códigos legacy configurados, retorna vacío.
    """
    legacy_map = _mapa_clientes_legacy_config()
    cols_out = ["Tienda", "Cliente", "Fecha", "Monto", "Factura", "ClienteDestino"]
    if not legacy_map:
        return pd.DataFrame(columns=cols_out)

    cliente_cf = str(get_erp_config().get("cliente_consumidor_final", "CF_GENERAL")).strip() or "CF_GENERAL"

    df = pd.read_excel(path_pend_tien, header=None)
    df = df[[1, 2, 3, 4, 5, 6, 7]].copy()
    df.columns = ["Cliente", "RazonSocial", "Tipo", "NroRaw", "Fecha", "Monto", "CodVendedor"]
    df["_cli_u"] = df["Cliente"].astype(str).str.strip().str.upper()
    df = df[df["_cli_u"].isin(legacy_map.keys())].copy()
    if df.empty:
        return pd.DataFrame(columns=cols_out)

    df["CodVendedor"] = pd.to_numeric(df["CodVendedor"], errors="coerce")
    df["Tienda"] = df["_cli_u"].map(legacy_map)
    df = df[df["Tienda"].notna()].copy()
    df["Factura"] = df.apply(lambda r: _limpiar_nro_factura_legacy(r["NroRaw"], r["Tipo"]), axis=1)
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce").dt.date
    df["Monto"] = pd.to_numeric(df["Monto"], errors="coerce").fillna(0)
    df["ClienteDestino"] = cliente_cf

    if mes and anio:
        file_canc = os.path.join(
            obtener_ruta("cancelados_procesados"), f"Facturas_Canceladas_{mes}_{anio}.json"
        )
        if os.path.exists(file_canc):
            try:
                with open(file_canc, "r", encoding="utf-8") as f:
                    canc_data = json.load(f)
                facturas_canceladas = {
                    str(item.get("Factura", "")).strip().upper()
                    for item in canc_data
                    if item.get("Factura")
                }
                if facturas_canceladas:
                    mask_canc = df["Factura"].astype(str).str.strip().str.upper().isin(facturas_canceladas)
                    df = df[~mask_canc].copy()
            except Exception:
                pass

    return df[cols_out].reset_index(drop=True)


def escribir_hoja_mapeo_cfinal(wb, df, mes, anio, sheet_name="Mapeo CFINAL"):
    cliente_cf = str(get_erp_config().get("cliente_consumidor_final", "CF_GENERAL")).strip() or "CF_GENERAL"
    tiendas = get_tiendas(solo_habilitadas=True)

    fb = Font(bold=True)
    fwb = Font(bold=True, color="FFFFFF")
    fgh = PatternFill(start_color="404040", end_color="404040", fill_type="solid")
    azul = PatternFill(start_color="1C4587", end_color="1C4587", fill_type="solid")

    fill_map: dict[str, PatternFill] = {}
    tienda_label: dict[str, str] = {}
    orden_tiendas: list[str] = []
    for t in tiendas:
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod:
            continue
        orden_tiendas.append(cod)
        color_hex = str(t.get("color_excel", "D9EAD3")).strip().lstrip("#") or "D9EAD3"
        fill_map[cod] = PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")
        leg = [str(c).strip() for c in ((t.get("mp") or {}).get("clientes_erp_legacy") or []) if str(c).strip()]
        pref = ", ".join(leg) if leg else cod
        tienda_label[cod] = f"{pref}  ->  {t.get('nombre', cod)}"

    for cod in df["Tienda"].dropna().unique():
        cod_u = str(cod).strip().upper()
        if cod_u not in orden_tiendas:
            orden_tiendas.append(cod_u)
            tienda_label[cod_u] = cod_u

    ac = Alignment(horizontal="center", vertical="center")
    al = Alignment(horizontal="left", vertical="center")
    ar = Alignment(horizontal="right", vertical="center")
    bt = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

    ws = wb.create_sheet(title=sheet_name)
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = "9"
    ws.page_setup.horizontalCentered = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    mes_txt = _MES_NOMBRE_CFINAL.get(mes, mes)

    ws.merge_cells("A1:F1")
    c = ws.cell(row=1, column=1, value=f"Mapeo Clientes Legacy  ->  {cliente_cf}  |  {mes_txt} {anio}")
    c.font = Font(bold=True, size=12, color="FFFFFF")
    c.fill = azul
    c.alignment = ac
    ws.row_dimensions[1].height = 20

    current_row = 3
    cols = ["Tienda Origen", "Cliente Origen", "Fecha Comprobante", "Monto", "Nro Factura", "Cliente Destino"]
    col_widths = [16, 18, 20, 18, 22, 18]

    for tienda in orden_tiendas:
        sub = df[df["Tienda"] == tienda].copy()
        if sub.empty:
            continue

        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=6)
        c_sub = ws.cell(row=current_row, column=1, value=tienda_label.get(tienda, tienda))
        c_sub.font = Font(bold=True, color="FFFFFF")
        c_sub.fill = fill_map.get(tienda, fgh)
        c_sub.alignment = ac
        ws.row_dimensions[current_row].height = 16
        current_row += 1

        for ci, col in enumerate(cols, 1):
            c_h = ws.cell(row=current_row, column=ci, value=col)
            c_h.font = fwb
            c_h.fill = fgh
            c_h.alignment = ac
            c_h.border = bt
        ws.row_dimensions[current_row].height = 15
        current_row += 1

        data_start = current_row

        for ri, (_, row) in enumerate(sub.iterrows()):
            fill_row = fill_map.get(tienda) if ri % 2 == 0 else None
            vals = [row["Tienda"], row["Cliente"], row["Fecha"], row["Monto"], row["Factura"], row["ClienteDestino"]]
            for ci, val in enumerate(vals, 1):
                cell = ws.cell(row=current_row, column=ci, value=val)
                cell.border = bt
                if fill_row:
                    cell.fill = fill_row
                if ci == 3:
                    cell.number_format = "dd/mm/yyyy"
                    cell.alignment = ac
                elif ci == 4:
                    cell.number_format = "#,##0.00"
                    cell.alignment = ar
                    try:
                        cell.value = float(val)
                    except Exception:
                        pass
                elif ci in (1, 2, 6):
                    cell.alignment = ac
                else:
                    cell.alignment = al
            ws.row_dimensions[current_row].height = 15
            current_row += 1

        data_end = current_row - 1

        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
        c_lbl = ws.cell(row=current_row, column=1, value=f"Subtotal {tienda}")
        c_lbl.font = fb
        c_lbl.alignment = ar
        c_val = ws.cell(row=current_row, column=4, value=f"=SUM(D{data_start}:D{data_end})")
        c_val.number_format = "#,##0.00"
        c_val.font = fb
        c_val.border = bt
        c_val.alignment = ar
        ws.cell(row=current_row, column=5, value=f"{len(sub)} comprobante(s)").alignment = ac
        c_dest = ws.cell(row=current_row, column=6, value=cliente_cf)
        c_dest.font = fb
        c_dest.alignment = ac
        ws.row_dimensions[current_row].height = 15
        current_row += 2

    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
    c_tlbl = ws.cell(row=current_row, column=1, value=f"TOTAL GENERAL  ->  {cliente_cf}")
    c_tlbl.font = Font(bold=True, color="FFFFFF")
    c_tlbl.fill = azul
    c_tlbl.alignment = ar

    total_val = df["Monto"].sum()
    c_tval = ws.cell(row=current_row, column=4, value=total_val)
    c_tval.number_format = "#,##0.00"
    c_tval.font = Font(bold=True, color="FFFFFF")
    c_tval.fill = azul
    c_tval.border = bt
    c_tval.alignment = ar

    c_tcnt = ws.cell(row=current_row, column=5, value=f"{len(df)} comp. totales")
    c_tcnt.font = Font(bold=True, color="FFFFFF")
    c_tcnt.fill = azul
    c_tcnt.alignment = ac

    c_tdst = ws.cell(row=current_row, column=6, value=cliente_cf)
    c_tdst.font = Font(bold=True, color="FFFFFF")
    c_tdst.fill = azul
    c_tdst.alignment = ac
    ws.row_dimensions[current_row].height = 18

    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    return ws


def preparar_bloque_paralelo(df_mp: pd.DataFrame, df_comp: pd.DataFrame) -> pd.DataFrame:
    """
    Crea un bloque con MP a la izquierda y Comprobantes a la derecha
    con columnas de control en el medio.
    """
    max_len = max(len(df_mp), len(df_comp))
    res = pd.DataFrame(index=range(max_len))

    for col in df_mp.columns:
        res[col] = pd.Series(df_mp[col].values)

    res["|"] = "|"

    for col in df_comp.columns:
        res[f"{col}_Comp"] = pd.Series(df_comp[col].values)

    return res


def parse_factura_sort_key(val):
    """
    Parsea una cadena de factura para ordenamiento natural numérico correlativo.
    Retorna tupla `(prefijo, punto_venta, numero_factura, texto)`.
    """
    if val is None or pd.isna(val):
        return ("ZZZZ", 99999999, 99999999, "")
    s = str(val).strip()
    if not s or s.lower() in ["sin factura", "nan", "none", "-"]:
        return ("ZZZZ", 99999999, 99999999, "")

    nums = [int(n) for n in re.findall(r"\d+", s)]
    letras = "".join(re.findall(r"[a-zA-Z]+", s)).upper()

    if len(nums) == 0:
        return (letras, 0, 0, s)
    if len(nums) == 1:
        return (letras, 0, nums[0], s)
    return (letras, nums[0], nums[1], s)


def escribir_hoja_pago_nube(writer, df_pn: pd.DataFrame, mes_txt: str, anio_txt: str, mes_arg: str, d_max_arg: int):
    """
    Construye la solapa 'Pago Nube' con las columnas ordenadas y totales idénticos a CFINAL:
    Fecha Fact, Monto Fact, Factura, Fecha dep, Neto, Impuestos, Tasa/Cargos, Diff
    """
    if df_pn is None or df_pn.empty:
        return

    cols_pn = ["Fecha Fact", "Monto Fact", "Factura", "Fecha dep", "Neto", "Impuestos", "Tasa/Cargos", "Diff"]
    for c in cols_pn:
        if c not in df_pn.columns:
            df_pn[c] = None
    df_pn = df_pn[cols_pn].copy()

    if "Factura" in df_pn.columns:
        df_pn["__sort_fac"] = df_pn["Factura"].apply(parse_factura_sort_key)
        df_pn = df_pn.sort_values(by="__sort_fac", ascending=True)
        df_pn = df_pn.drop(columns=["__sort_fac"]).reset_index(drop=True)

    nombre_tn = "Tienda Nube"
    for t in get_tiendas(solo_habilitadas=True):
        if str(t.get("plataforma", "")).strip().lower() == "tiendanube":
            nombre_tn = str(t.get("nombre", nombre_tn)).strip() or nombre_tn
            break

    ws = writer.book.create_sheet(title="Pago Nube")
    writer.sheets["Pago Nube"] = ws
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = "9"
    ws.page_setup.horizontalCentered = True
    ws.page_setup.verticalCentered = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.page_margins.header = 0
    ws.page_margins.footer = 0

    fb = Font(bold=True)
    fwb = Font(bold=True, color="FFFFFF")
    fgh = PatternFill(start_color="808080", end_color="808080", fill_type="solid")
    fgr = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    ac = Alignment(horizontal="center", vertical="center")
    ar = Alignment(horizontal="right", vertical="center")
    bt = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    num_fmt = "#,##0.00"

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    c1 = ws.cell(row=1, column=1, value=f"{mes_txt} {anio_txt}")
    c1.font = fb
    c1.alignment = ac

    ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=len(cols_pn))
    c2 = ws.cell(row=1, column=3, value=f"PAGO NUBE - {nombre_tn}")
    c2.font = fb
    c2.alignment = ac
    ws.row_dimensions[1].height = 20

    for c_idx, col_name in enumerate(cols_pn, 1):
        cell = ws.cell(row=2, column=c_idx, value=col_name)
        cell.font = fwb
        cell.fill = fgh
        cell.alignment = ac
        cell.border = bt
    ws.row_dimensions[2].height = 18

    for r_idx, row_vals in enumerate(df_pn.values, 1):
        r = 2 + r_idx
        c_fill = fgr if r_idx % 2 == 0 else None

        c_ff = ws.cell(row=r, column=1)
        c_ff.border = bt
        c_ff.alignment = ac
        if c_fill:
            c_ff.fill = c_fill
        val_ff = row_vals[0]
        if pd.notna(val_ff) and str(val_ff) not in ["-", "None", "NaT"]:
            try:
                c_ff.value = pd.to_datetime(val_ff)
                c_ff.number_format = "dd/mm/yyyy"
            except Exception:
                c_ff.value = str(val_ff)
        else:
            c_ff.value = "-"

        c_mf = ws.cell(row=r, column=2)
        c_mf.border = bt
        c_mf.alignment = ar
        c_mf.number_format = num_fmt
        if c_fill:
            c_mf.fill = c_fill
        try:
            c_mf.value = float(row_vals[1])
        except Exception:
            c_mf.value = 0.0

        c_fac = ws.cell(row=r, column=3, value=str(row_vals[2]) if pd.notna(row_vals[2]) else "")
        c_fac.border = bt
        c_fac.alignment = ac
        if c_fill:
            c_fac.fill = c_fill

        c_fd = ws.cell(row=r, column=4)
        c_fd.border = bt
        c_fd.alignment = ac
        if c_fill:
            c_fd.fill = c_fill
        val_fd = row_vals[3]
        if pd.notna(val_fd) and str(val_fd) not in ["-", "None", "NaT"]:
            try:
                c_fd.value = pd.to_datetime(val_fd)
                c_fd.number_format = "dd/mm/yyyy"
            except Exception:
                c_fd.value = str(val_fd)
        else:
            c_fd.value = "-"

        for col_i, arr_i in ((5, 4), (6, 5), (7, 6)):
            c_num = ws.cell(row=r, column=col_i)
            c_num.border = bt
            c_num.alignment = ar
            c_num.number_format = num_fmt
            if c_fill:
                c_num.fill = c_fill
            try:
                c_num.value = float(row_vals[arr_i])
            except Exception:
                c_num.value = 0.0

        c_diff = ws.cell(row=r, column=8, value=f"=B{r}-(E{r}+F{r}+G{r})")
        c_diff.border = bt
        c_diff.alignment = ar
        c_diff.number_format = num_fmt
        if c_fill:
            c_diff.fill = c_fill

        ws.row_dimensions[r].height = 15

    last_data_r = 2 + len(df_pn)
    f_row = last_data_r + 2

    cell_b = ws.cell(row=f_row, column=2, value=f"=SUM(B3:B{last_data_r})")
    cell_b.number_format = num_fmt
    cell_b.border = bt

    cell_e = ws.cell(row=f_row, column=5, value=f"=SUM(E3:E{last_data_r})")
    cell_e.number_format = num_fmt
    cell_e.border = bt

    ws.cell(row=f_row + 1, column=1, value="Diff:").font = fb

    f_diff = f"=B{f_row}-(E{f_row}+F{f_row+1}+G{f_row+1})"
    cell_diff = ws.cell(row=f_row + 1, column=2, value=f_diff)
    cell_diff.number_format = num_fmt

    mes_fmt = str(mes_arg).zfill(2)
    d_max_fmt = str(d_max_arg).zfill(2)
    cell_periodo = ws.cell(row=f_row + 1, column=3, value=f"01/{mes_fmt} al {d_max_fmt}/{mes_fmt}")
    cell_periodo.alignment = ac

    cell_f = ws.cell(row=f_row + 1, column=6, value=f"=SUM(F3:F{last_data_r})")
    cell_f.number_format = num_fmt
    cell_f.border = bt

    cell_g = ws.cell(row=f_row + 1, column=7, value=f"=SUM(G3:G{last_data_r})")
    cell_g.number_format = num_fmt
    cell_g.border = bt

    for r in [f_row - 1, f_row, f_row + 1]:
        ws.row_dimensions[r].height = 15

    widths = {
        "Fecha Fact": 14, "Monto Fact": 16, "Factura": 18, "Fecha dep": 14,
        "Neto": 16, "Impuestos": 14, "Tasa/Cargos": 14, "Diff": 14,
    }
    for c_idx, col_name in enumerate(cols_pn, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = widths.get(col_name, 15)


def generar_excel_matcheo_tiendas(datos_core: dict, mes: str, anio: str) -> bool:
    """
    Recibe el resultado del motor contable core y construye el reporte Excel
    `AAAA_MM - Conciliacion Tiendas.xlsx`.
    """
    if not datos_core or "resultados_grupos" not in datos_core:
        print("[ERROR] No hay datos válidos del core para generar el Excel de Tiendas.")
        return False

    col_neto_def, col_ret_def, col_com_def = obtener_cuentas_billetera()
    col_neto = datos_core.get("col_neto", col_neto_def)
    col_ret = datos_core.get("col_ret", col_ret_def)
    col_com = datos_core.get("col_com", col_com_def)

    tiendas = get_tiendas(solo_habilitadas=True)
    logistica = get_logistica_mp()

    cod_ml = datos_core.get("cod_ml", "ML")
    codigos_custom_pdf: set[str] = set()
    mnl: dict[str, str] = {
        "LINKS": "LINK DE PAGO",
        "Facturas A": "FACTURAS A",
        "CFINAL": "CONSUMIDOR FINAL",
    }
    for t in tiendas:
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod:
            continue
        mnl[cod] = str(t.get("nombre", cod)).strip().upper() or cod
        plat = str(t.get("plataforma", "")).strip().lower()
        if plat == "custom_pdf":
            codigos_custom_pdf.add(cod)
        elif plat == "mercadolibre" and "cod_ml" not in datos_core:
            cod_ml = cod

    grupos_resta_ret: set[str] = set()
    for item in logistica:
        cod = str(item.get("codigo", "")).strip().upper()
        if not cod:
            continue
        mnl[cod] = cod
        if str(item.get("formula_neto", "")).strip().lower() == "resta_ret":
            grupos_resta_ret.add(cod)

    path_matcheo_tiendas = obtener_ruta("matcheo_tiendas")
    os.makedirs(path_matcheo_tiendas, exist_ok=True)
    f_salida = os.path.join(path_matcheo_tiendas, f"{anio}_{str(mes).zfill(2)} - Conciliacion Tiendas.xlsx")

    mes_nombre = _MES_NOMBRE_CFINAL.get(mes, mes)

    fb = Font(bold=True)
    fwb = Font(bold=True, color="FFFFFF")
    fgh = PatternFill(start_color="808080", end_color="808080", fill_type="solid")
    fgr = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    ac = Alignment(horizontal="center", vertical="center")
    ar = Alignment(horizontal="right", vertical="center")
    bt = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    num_fmt = "#,##0.00"

    df_mp_all = datos_core["df_mp_all"]
    resultados_grupos = datos_core["resultados_grupos"]
    df_aud_ml = datos_core["df_aud_ml"]
    dia_max = datos_core["dia_max"]
    f_mp = datos_core["f_mp"]

    try:
        with pd.ExcelWriter(f_salida, engine="openpyxl") as writer:
            for grupo, data in resultados_grupos.items():
                matched = data["matched"]
                mp_p = data["mp_p"]
                cp_p_final = data["cp_p_final"]

                if grupo == "CFINAL" and matched.empty and mp_p.empty and cp_p_final.empty:
                    continue

                grupo_u = str(grupo).strip().upper()
                usa_resta_ret = grupo_u in grupos_resta_ret
                es_grupo_con_cliente = (grupo_u in codigos_custom_pdf) or (grupo == "Facturas A")

                ws = writer.book.create_sheet(title=str(grupo))
                writer.sheets[str(grupo)] = ws
                ws.page_setup.orientation = "portrait"
                ws.page_setup.paperSize = "9"
                ws.page_setup.horizontalCentered = True
                ws.page_setup.verticalCentered = True
                ws.page_margins.left = 0.25
                ws.page_margins.right = 0.25
                ws.page_margins.top = 0.5
                ws.page_margins.bottom = 0.5
                ws.page_margins.header = 0
                ws.page_margins.footer = 0

                def escribir_bloque_con_formulas_corregidas(ws, df, start_r, titulo, mes_txt, anio_txt, d_max, resta_ret):
                    if df.empty:
                        return start_r
                    rows_per_page = 52
                    rec_per_page = 50
                    tp = max(1, math.ceil(len(df) / rec_per_page))
                    data_starts = []
                    last_data_r = start_r
                    first_col = df.columns[0] if len(df.columns) > 0 else ""
                    has_extra_col = first_col in ["Tienda", "Cliente"]

                    if has_extra_col:
                        col_bruto_let, col_bruto_idx = "C", 3
                        col_neto_let, col_neto_idx = "F", 6
                        col_ret_let, col_ret_idx = "G", 7
                        col_com_let, col_com_idx = "H", 8
                    else:
                        col_bruto_let, col_bruto_idx = "B", 2
                        col_neto_let, col_neto_idx = "E", 5
                        col_ret_let, col_ret_idx = "F", 6
                        col_com_let, col_com_idx = "G", 7

                    for p in range(tp):
                        s_r = start_r + (p * rows_per_page)
                        title_col_end = 7 if has_extra_col else 6
                        ws.merge_cells(start_row=s_r, start_column=1, end_row=s_r, end_column=2)
                        c1 = ws.cell(row=s_r, column=1, value=f"{mes_txt} {anio_txt}")
                        c1.font = fb
                        c1.alignment = ac
                        ws.merge_cells(start_row=s_r, start_column=3, end_row=s_r, end_column=title_col_end)
                        c3 = ws.cell(row=s_r, column=3, value=titulo)
                        c3.font = fb
                        c3.alignment = ac
                        ws.cell(row=s_r, column=title_col_end + 1, value=f"HOJA {p+1} DE {tp}").font = fb
                        ws.row_dimensions[s_r].height = 15

                        for c_idx, col in enumerate(df.columns, 1):
                            cell = ws.cell(row=s_r + 1, column=c_idx, value=col)
                            cell.font = fwb
                            cell.fill = fgh
                            cell.alignment = ac
                            cell.border = bt
                        ws.row_dimensions[s_r + 1].height = 15

                        chunk = df.iloc[p * rec_per_page : (p + 1) * rec_per_page]
                        data_starts.append(s_r + 2)
                        for r_idx, v_row in enumerate(chunk.values, 1):
                            r = s_r + 1 + r_idx
                            c_f = fgr if (r_idx - 1) // 2 % 2 == 0 else None
                            c_a = ac if (r_idx - 1) % 2 == 0 else ar
                            for c_idx, val in enumerate(v_row, 1):
                                cell = ws.cell(row=r, column=c_idx, value=val)
                                cell.border = bt
                                cell.alignment = c_a
                                if c_f:
                                    cell.fill = c_f
                                if has_extra_col:
                                    is_date, is_num = c_idx in [2, 5], c_idx in [3, 6, 7, 8, 9, 10]
                                else:
                                    is_date, is_num = c_idx in [1, 4], c_idx in [2, 5, 6, 7, 8, 9]
                                if is_date:
                                    cell.number_format = "dd/mm/yyyy"
                                if is_num:
                                    cell.number_format = num_fmt
                                    if val is not None:
                                        try:
                                            cell.value = float(val)
                                        except Exception:
                                            cell.value = val
                            ws.row_dimensions[r].height = 15
                        last_data_r = s_r + 1 + len(chunk)

                    f_row = last_data_r + 2

                    def fmt_sum(col_let):
                        return f"=SUM({col_let}{data_starts[0]}:{col_let}{last_data_r})"

                    ws.cell(row=f_row, column=col_bruto_idx, value=fmt_sum(col_bruto_let)).number_format = num_fmt
                    ws.cell(row=f_row, column=col_bruto_idx).border = bt
                    ws.cell(row=f_row, column=col_neto_idx, value=fmt_sum(col_neto_let)).number_format = num_fmt
                    ws.cell(row=f_row, column=col_neto_idx).border = bt
                    ws.cell(row=f_row + 1, column=1, value="Diff:").font = fb
                    if resta_ret:
                        f_diff = f"={col_bruto_let}{f_row}-({col_neto_let}{f_row}-{col_ret_let}{f_row+1}+{col_com_let}{f_row+1})"
                    else:
                        f_diff = f"={col_bruto_let}{f_row}-({col_neto_let}{f_row}+{col_ret_let}{f_row+1}+{col_com_let}{f_row+1})"
                    ws.cell(row=f_row + 1, column=2, value=f_diff).number_format = num_fmt
                    ws.cell(row=f_row + 1, column=3, value=f"01/{mes} al {d_max}/{mes}").alignment = ac
                    ws.cell(row=f_row + 1, column=col_ret_idx, value=fmt_sum(col_ret_let)).number_format = num_fmt
                    ws.cell(row=f_row + 1, column=col_ret_idx).border = bt
                    ws.cell(row=f_row + 1, column=col_com_idx, value=fmt_sum(col_com_let)).number_format = num_fmt
                    ws.cell(row=f_row + 1, column=col_com_idx).border = bt
                    for r in [f_row - 1, f_row, f_row + 1]:
                        ws.row_dimensions[r].height = 15
                    return f_row + 1

                n_base = mnl.get(grupo, mnl.get(grupo_u, grupo))
                es_ml = (cod_ml in grupo_u) or (grupo == "CFINAL")
                if not es_ml and "Cupones" in matched.columns:
                    matched = matched.drop(columns=["Cupones"])

                if not matched.empty and "Factura" in matched.columns:
                    if es_grupo_con_cliente and "Cliente" in matched.columns:
                        matched["__sort_cli"] = matched["Cliente"].astype(str).str.upper()
                        matched["__sort_fac"] = matched["Factura"].apply(parse_factura_sort_key)
                        matched = matched.sort_values(by=["__sort_cli", "__sort_fac"], ascending=[True, True])
                        matched = matched.drop(columns=["__sort_cli", "__sort_fac"]).reset_index(drop=True)
                    else:
                        matched["__sort_fac"] = matched["Factura"].apply(parse_factura_sort_key)
                        matched = matched.sort_values(by="__sort_fac", ascending=True)
                        matched = matched.drop(columns=["__sort_fac"]).reset_index(drop=True)

                cr = escribir_bloque_con_formulas_corregidas(
                    ws, matched, 1, f"{n_base} - Mercado Pago", mes_nombre, anio, dia_max, usa_resta_ret
                )
                cr += 3

                p_items = []
                grp_ml_ne = f"{cod_ml}Ne"
                for _, r in mp_p.iterrows():
                    if r.get("Grupo") == grp_ml_ne:
                        continue
                    mp_grupo = r.get("Grupo")
                    tienda_val = cod_ml if cod_ml in str(mp_grupo).upper() else mp_grupo
                    item = {}
                    if grupo == "CFINAL":
                        item["Tienda"] = tienda_val
                    elif es_grupo_con_cliente:
                        item["Cliente"] = None
                    item.update(
                        {
                            "Fecha Fact": None,
                            "Monto Bruto": 0,
                            "Factura": None,
                            "Fecha dep": r["Fecha"],
                            col_neto: r[col_neto],
                            col_ret: r[col_ret],
                            col_com: r[col_com],
                            "Diff": 0,
                        }
                    )
                    if es_ml:
                        item["Cupones"] = r.get("Cupones", 0)
                    p_items.append(item)

                escribir_bloque_con_formulas_corregidas(
                    ws,
                    pd.DataFrame(p_items),
                    cr,
                    f"{n_base} - Mercado Pago (Pendientes)",
                    mes_nombre,
                    anio,
                    dia_max,
                    usa_resta_ret,
                )

                if not cp_p_final.empty:
                    col_fac_p = (
                        "NroFactura"
                        if "NroFactura" in cp_p_final.columns
                        else ("Factura" if "Factura" in cp_p_final.columns else None)
                    )
                    if col_fac_p:
                        if es_grupo_con_cliente and "Cliente" in cp_p_final.columns:
                            cp_p_final["__sort_cli"] = cp_p_final["Cliente"].astype(str).str.upper()
                            cp_p_final["__sort_fac"] = cp_p_final[col_fac_p].apply(parse_factura_sort_key)
                            cp_p_final = cp_p_final.sort_values(by=["__sort_cli", "__sort_fac"], ascending=[True, True])
                            cp_p_final = cp_p_final.drop(columns=["__sort_cli", "__sort_fac"]).reset_index(drop=True)
                        else:
                            cp_p_final["__sort_fac"] = cp_p_final[col_fac_p].apply(parse_factura_sort_key)
                            cp_p_final = cp_p_final.sort_values(by="__sort_fac", ascending=True)
                            cp_p_final = cp_p_final.drop(columns=["__sort_fac"]).reset_index(drop=True)

                has_extra_col = (
                    (len(matched.columns) > 0 and matched.columns[0] in ["Tienda", "Cliente"])
                    if not matched.empty
                    else (grupo == "CFINAL" or es_grupo_con_cliente)
                )
                start_col_aud = (
                    (len(matched.columns) + 2)
                    if not matched.empty
                    else (14 if grupo == "CFINAL" else (12 if has_extra_col else 10))
                )
                ws.cell(row=1, column=start_col_aud, value="P-MP").font = fb
                ws.cell(row=1, column=start_col_aud + 13, value="P-CP").font = fb
                pb = preparar_bloque_paralelo(mp_p, cp_p_final)
                for c_idx, col in enumerate(pb.columns, start_col_aud):
                    ws.cell(row=2, column=c_idx, value=col)
                for i, r_v in enumerate(pb.values, 1):
                    for j, v in enumerate(r_v, start_col_aud):
                        ws.cell(row=2 + i, column=j, value=v)

                if has_extra_col:
                    aps = [60, 86, 105, 95, 86, 105, 70, 85, 80, 80]
                else:
                    aps = [86, 105, 95, 86, 105, 70, 85, 80]
                    if es_ml:
                        aps.append(80)
                for i, px in enumerate(aps, 1):
                    ws.column_dimensions[get_column_letter(i)].width = (px - 7.5) / 7 + 1
                ws.column_dimensions[get_column_letter(start_col_aud - 1)].width = 2

            # Generar solapa Pago Nube (antes de CFINAL)
            datos_pn = datos_core.get("datos_pagonube", pd.DataFrame())
            if datos_pn is not None and not datos_pn.empty:
                escribir_hoja_pago_nube(writer, datos_pn, mes_nombre, anio, mes, dia_max)
                sheets_now = list(writer.book.sheetnames)
                if "CFINAL" in sheets_now and "Pago Nube" in sheets_now:
                    cfinal_idx = sheets_now.index("CFINAL")
                    pn_idx = sheets_now.index("Pago Nube")
                    writer.book.move_sheet("Pago Nube", offset=cfinal_idx - pn_idx)

            # Solapa opcional Mapeo CFINAL (solo si hay clientes_erp_legacy configurados y filas coincidentes)
            if _mapa_clientes_legacy_config():
                mes_str = str(mes).zfill(2)
                anio_str = str(anio).strip()
                path_comp_pend = obtener_ruta("comprobantes_pendientes")
                posibles_pend_tien = [
                    os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes Tiendas.xlsx"),
                    os.path.join(path_comp_pend, f"PendTien-{anio_str}-{mes_str}.xlsx"),
                    os.path.join(path_comp_pend, f"PendTien-{anio_str}-{mes}.xlsx"),
                ]
                f_pend_tien = next((p for p in posibles_pend_tien if os.path.exists(p)), None)
                if f_pend_tien:
                    df_legacy = cargar_pendientes_legacy(f_pend_tien, mes, anio)
                    if not df_legacy.empty:
                        escribir_hoja_mapeo_cfinal(writer.book, df_legacy, mes, anio)
                        sheets_now = list(writer.book.sheetnames)
                        if "CFINAL" in sheets_now and "Mapeo CFINAL" in sheets_now:
                            cfinal_idx = sheets_now.index("CFINAL")
                            mapeo_idx = sheets_now.index("Mapeo CFINAL")
                            writer.book.move_sheet("Mapeo CFINAL", offset=(cfinal_idx + 1) - mapeo_idx)

            if not df_aud_ml.empty:
                df_aud_ml.to_excel(writer, sheet_name=f"Auditoria {cod_ml}", index=False)
            if os.path.exists(f_mp):
                xl_mp = pd.ExcelFile(f_mp)
                if "MLNe Cancelados" in xl_mp.sheet_names:
                    df_canc_sheet = pd.read_excel(f_mp, sheet_name="MLNe Cancelados")
                    if not df_canc_sheet.empty:
                        df_canc_sheet.to_excel(writer, sheet_name="MLNe Cancelados", index=False)

            df_v = df_mp_all[df_mp_all["Grupo"].isin(["TRANSFERENCIAS", "VARIOS", f"{cod_ml} (45)"])].copy()
            if not df_v.empty:
                df_v.to_excel(writer, sheet_name="VARIOS", index=False)
            if "Sheet" in writer.book.sheetnames:
                del writer.book["Sheet"]

        return True
    except Exception as e:
        print(f"[ERROR] Falló la generación de Excel de Tiendas: {e}")
        import traceback

        traceback.print_exc()
        return False


generar_excel_tiendas = generar_excel_matcheo_tiendas
