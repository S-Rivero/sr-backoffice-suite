"""
out_reporte_ingresos.py
-----------------------
Unifica y concilia de punta a punta:
  1. `_cache/segmentados` (Fuente contable/fiscal Libro IVA Ventas)
  2. `_cache/ecommerce` (Fuente comercial y de productos por comprobante)

Objetivos y Reglas de Negocio:
  - La verdad contable y fiscal es el Subdiario de Ventas.
  - Asigna a cada comprobante de Ecommerce su Tienda comercial configurada en `core/config_negocio.py`.
  - Asigna Unidades, Cantidad de Ítems y Código de Vendedor a cada comprobante.
  - Aplica reclasificaciones puntuales declaradas en `reglas_excepcionales.reclasificaciones_comprobantes`.
  - Genera el Reporte Final en `2_Resultados/ingresos/` con el formato, paleta y tipografía
    oficiales del Subdiario (Toner Saver B&W / Grises elegantes):
      1. 'Gral vs Ecommerce': Comparativa General vs Ecommerce, Totales y % Mix.
      2. 'Gral vs Ecommerce Trimestral': Comparativa trimestral ejecutiva General vs Ecommerce y % Mix.
      3. 'Ecommerce': Desglose interno dinámico de Ecommerce por Tienda habilitada y Unidades.
      4. 'Ecommerce Trimestral': Desglose interno trimestral dinámico por Tienda y Unidades.
      5. 'Control Conciliacion': Auditoría de cierre mensual demostrando consistencia 100%.
      6. 'Facturacion General': Detalle de comprobantes comerciales B2B.
      7. 'Detalle Ecommerce': Detalle de comprobantes digitales unificados y categorizados por tienda.
"""

import os
import sys
import re
import argparse
from pathlib import Path
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.core.paths import get_path

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

MESES_ABREV = {
    1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr",
    5: "May", 6: "Jun", 7: "Jul", 8: "Ago",
    9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic"
}


def normalizar_periodo(texto: str) -> str:
    """Normaliza formatos de fecha a 'AAAA-MM'."""
    if not texto:
        return ""
    texto_limpio = str(texto).strip()
    m_anio = re.match(r"^(\d{4})$", texto_limpio)
    if m_anio:
        return f"{int(m_anio.group(1)):04d}"
    m_mes_anio = re.match(r"^(\d{1,2})[-/\s](\d{4})$", texto_limpio)
    if m_mes_anio:
        return f"{int(m_mes_anio.group(2)):04d}-{int(m_mes_anio.group(1)):02d}"
    m_anio_mes = re.match(r"^(\d{4})[-/_\s](\d{1,2})$", texto_limpio)
    if m_anio_mes:
        return f"{int(m_anio_mes.group(1)):04d}-{int(m_anio_mes.group(2)):02d}"
    m_yy_mm = re.match(r"^(\d{2})_(\d{2})$", texto_limpio)
    if m_yy_mm:
        return f"{2000 + int(m_yy_mm.group(1)):04d}-{int(m_yy_mm.group(2)):02d}"
    m_digits = re.match(r"^(\d{4})(\d{2})$", texto_limpio)
    if m_digits:
        return f"{int(m_digits.group(1)):04d}-{int(m_digits.group(2)):02d}"
    raise ValueError(f"Formato de período no reconocido: '{texto}'. Use 'AAAA-MM', 'MM/AAAA' o 'YY_MM'.")


def periodo_a_aa_mm(periodo_str: str) -> str:
    """Convierte '2025-01' a '25_01'."""
    norm = normalizar_periodo(periodo_str)
    return f"{norm[2:4]}_{norm[5:7]}"


def resolver_archivo_intermedio(carpeta: Path, patron: str, periodo_tag: str = None) -> Path:
    """Encuentra el archivo más representativo que coincida con el patrón en la carpeta."""
    archivos = list(carpeta.glob(patron))
    if not archivos:
        raise FileNotFoundError(f"No se encontró ningún archivo con patrón '{patron}' en {carpeta}")
    if periodo_tag:
        for f in archivos:
            if periodo_tag in f.name:
                return f
    # Si no coincide exactamente el tag, tomar el más reciente
    archivos.sort(key=lambda x: x.stat().st_mtime, reverse=True)
    return archivos[0]


def unificar_datos(
    path_subdiario_xlsx: Path,
    path_ecommerce_xlsx: Path,
    p_desde: str,
    p_hasta: str
) -> tuple:
    """
    Carga y concilia ambos orígenes de datos, retornando DataFrames limpios:
    - df_general_limpio: Facturación comercial B2B
    - df_ecommerce_unif: Ecommerce unificado con tienda, unidades e ítems
    """
    print("1. Cargando Subdiarios de Ventas Segmentados...")
    df_gen = pd.read_excel(path_subdiario_xlsx, sheet_name="Facturacion General")
    df_ecom = pd.read_excel(path_subdiario_xlsx, sheet_name="Ecommerce")
    
    print(f"   * Facturación General original: {len(df_gen):,} comprobantes")
    print(f"   * Ecommerce original          : {len(df_ecom):,} comprobantes")

    print("\n2. Cargando Ingresos Ecommerce Unificados...")
    df_ecom_comp = pd.read_excel(path_ecommerce_xlsx, sheet_name="Detalle_Comprobantes")
    print(f"   * Ingresos Ecommerce leídos   : {len(df_ecom_comp):,} comprobantes")

    col_per_gen = [c for c in df_gen.columns if "odo" in c.lower() or "per" in c.lower()][0]
    col_per_ecom = [c for c in df_ecom.columns if "odo" in c.lower() or "per" in c.lower()][0]
    col_neto_gen = [c for c in df_gen.columns if "monto neto" in c.lower() or "neto" in c.lower()][0]
    col_neto_ecom = [c for c in df_ecom.columns if "monto neto" in c.lower() or "neto" in c.lower()][0]

    df_gen["Periodo_Norm"] = df_gen[col_per_gen].astype(str).str.strip()
    df_ecom["Periodo_Norm"] = df_ecom[col_per_ecom].astype(str).str.strip()
    df_ecom_comp["Periodo_Norm"] = df_ecom_comp["Periodo"].astype(str).str.strip()

    df_gen = df_gen[(df_gen["Periodo_Norm"] >= p_desde) & (df_gen["Periodo_Norm"] <= p_hasta)].copy()
    df_ecom = df_ecom[(df_ecom["Periodo_Norm"] >= p_desde) & (df_ecom["Periodo_Norm"] <= p_hasta)].copy()
    df_ecom_comp = df_ecom_comp[(df_ecom_comp["Periodo_Norm"] >= p_desde) & (df_ecom_comp["Periodo_Norm"] <= p_hasta)].copy()

    # Aplicar reclasificaciones excepcionales desde core/config_negocio.py
    reclasificaciones = cfg_analytics.get_reclasificaciones_comprobantes()
    for regla in reclasificaciones:
        comp_regla = str(regla.get("comprobante", "")).strip()
        destino_canal = str(regla.get("destino_canal", "")).strip()
        destino_tienda_raw = str(regla.get("destino_tienda", "")).strip()
        if not comp_regla or not destino_canal:
            continue

        comp_norm = re.sub(r"\s+", " ", comp_regla).upper()
        m_comp = re.match(r"^([A-Z]+)\s+(\d+)-(\d+)$", comp_norm)
        tipo_r = m_comp.group(1) if m_comp else None
        pv_r = int(m_comp.group(2)) if m_comp else None
        nro_r = int(m_comp.group(3)) if m_comp else None

        def _mask_regla(df_obj: pd.DataFrame) -> pd.Series:
            if df_obj.empty:
                return pd.Series([], dtype=bool, index=df_obj.index)
            m_str = (
                df_obj["Comprobante"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip().str.upper()
                == comp_norm
            )
            if pv_r is not None and nro_r is not None and "Pto. Venta" in df_obj.columns and "Nro." in df_obj.columns:
                m_num = (df_obj["Pto. Venta"].astype(int) == pv_r) & (df_obj["Nro."].astype(int) == nro_r)
                if tipo_r and "Tipo" in df_obj.columns:
                    m_num = m_num & (df_obj["Tipo"].astype(str).str.strip().str.upper() == tipo_r)
                return m_str | m_num
            return m_str

        if destino_canal.lower() == "ecommerce":
            idx_mov = df_gen[_mask_regla(df_gen)].index
            if not idx_mov.empty:
                dest_cod = cfg_analytics.normalizar_codigo_tienda(destino_tienda_raw) if destino_tienda_raw else cfg_analytics.get_tienda_default_web()
                dest_nom = cfg_analytics.obtener_nombre_tienda(dest_cod)
                rows_mov = df_gen.loc[idx_mov].copy()
                rows_mov["Tienda"] = dest_nom
                rows_mov["Canal / Origen"] = f"Subdiario PV 6/7 (Reclasificado {dest_cod})"
                df_gen = df_gen.drop(idx_mov).reset_index(drop=True)
                df_ecom = pd.concat([df_ecom, rows_mov], ignore_index=True)
                print(f"   -> Reclasificado comprobante {comp_regla} a Ecommerce ({dest_cod}).")
        elif destino_canal.lower() == "general":
            idx_mov = df_ecom[_mask_regla(df_ecom)].index
            if not idx_mov.empty:
                rows_mov = df_ecom.loc[idx_mov].copy()
                cols_gen = [c for c in df_gen.columns if c in rows_mov.columns]
                df_ecom = df_ecom.drop(idx_mov).reset_index(drop=True)
                df_gen = pd.concat([df_gen, rows_mov[cols_gen]], ignore_index=True)
                print(f"   -> Reclasificado comprobante {comp_regla} a Facturación General.")

    df_ecom["Tipo_Clean"] = df_ecom["Tipo"].astype(str).str.strip()
    df_ecom["PV_Clean"] = df_ecom["Pto. Venta"].astype(int)
    df_ecom["Nro_Clean"] = df_ecom["Nro."].astype(int)

    df_ecom_comp["Tipo_Clean"] = df_ecom_comp["TipoComprobante"].astype(str).str.strip()
    df_ecom_comp["PV_Clean"] = df_ecom_comp["PtoVenta"].astype(int)
    df_ecom_comp["Nro_Clean"] = df_ecom_comp["NroComprobante"].astype(int)

    print("\n3. Realizando cruce y enriquecimiento de tiendas...")
    cols_extra = ["Tipo_Clean", "PV_Clean", "Nro_Clean", "Tienda", "CodigoVendedor", "CantItems", "Unidades"]
    df_merged = pd.merge(
        df_ecom,
        df_ecom_comp[cols_extra],
        on=["Tipo_Clean", "PV_Clean", "Nro_Clean"],
        how="left",
        suffixes=("_Sub", "_Ecom")
    )

    cods_config = set(cfg_analytics.get_codigos_tiendas(solo_habilitadas=False))
    t_ext = cfg_analytics.get_tienda_custom_pdf()
    cod_ext = str(t_ext.get("codigo", "")).strip().upper() if t_ext else ""
    cod_ml = cfg_analytics.get_codigo_por_plataforma("mercadolibre") or "ML"
    cod_web_default = cfg_analytics.get_tienda_default_web()

    for idx, r in df_merged.iterrows():
        if pd.isna(r["Tienda_Ecom"]):
            orig = str(r.get("Canal / Origen", "")).upper()
            t_sub_raw = str(r.get("Tienda_Sub", "")).strip()
            t_sub_cod = cfg_analytics.normalizar_codigo_tienda(t_sub_raw) if t_sub_raw else ""

            if t_sub_cod and t_sub_cod in cods_config:
                df_merged.at[idx, "Tienda_Ecom"] = t_sub_cod
            elif cod_ext and "FACTURA EXTERNA" in orig:
                df_merged.at[idx, "Tienda_Ecom"] = cod_ext
            elif "FACTURA A" in orig:
                df_merged.at[idx, "Tienda_Ecom"] = cod_ml
            else:
                df_merged.at[idx, "Tienda_Ecom"] = cod_web_default
            df_merged.at[idx, "Unidades"] = 1.0
            df_merged.at[idx, "CantItems"] = 1

    df_merged["TiendaFinal"] = df_merged["Tienda_Ecom"].fillna(cod_web_default)
    df_merged["UnidadesFinal"] = df_merged["Unidades"].fillna(1.0).astype(float)
    df_merged["CantItemsFinal"] = df_merged["CantItems"].fillna(1).astype(int)
    df_merged["CodigoVendedorFinal"] = df_merged["CodigoVendedor"].fillna(0).astype(int)

    col_cli_ecom = [c for c in df_merged.columns if "cliente" in c.lower() or "raz" in c.lower()][0]
    col_cuit_ecom = [c for c in df_merged.columns if "cuit" in c.lower() or "doc" in c.lower()][0]
    col_orig_arch = [c for c in df_merged.columns if "archivo origen" in c.lower()][0]
    col_grav_ecom = [c for c in df_merged.columns if "neto gravado" in c.lower()][0]
    col_exen_ecom = [c for c in df_merged.columns if "exento" in c.lower()][0]

    df_ecommerce_final = pd.DataFrame({
        "Fecha": pd.to_datetime(df_merged["Fecha"], dayfirst=True, format="mixed", errors="coerce"),
        "Periodo": df_merged["Periodo_Norm"],
        "Comprobante": df_merged["Comprobante"],
        "Tipo": df_merged["Tipo_Clean"],
        "PtoVenta": df_merged["PV_Clean"],
        "Nro": df_merged["Nro_Clean"],
        "Tienda": df_merged["TiendaFinal"],
        "CanalOrigen": df_merged["Canal / Origen"],
        "Cliente": df_merged[col_cli_ecom],
        "CUIT": df_merged[col_cuit_ecom],
        "CantItems": df_merged["CantItemsFinal"],
        "Unidades": df_merged["UnidadesFinal"],
        "NetoGravado": df_merged[col_grav_ecom].fillna(0.0),
        "ExentoExportacion": df_merged[col_exen_ecom].fillna(0.0),
        "Neto": df_merged[col_neto_ecom].fillna(0.0),
        "ArchivoOrigen": df_merged[col_orig_arch]
    })

    col_cli_gen = [c for c in df_gen.columns if "cliente" in c.lower() or "raz" in c.lower()][0]
    col_cuit_gen = [c for c in df_gen.columns if "cuit" in c.lower() or "doc" in c.lower()][0]
    col_grav_gen = [c for c in df_gen.columns if "neto gravado" in c.lower()][0]
    col_exen_gen = [c for c in df_gen.columns if "exento" in c.lower()][0]
    col_arch_gen = [c for c in df_gen.columns if "archivo origen" in c.lower()][0]

    df_general_final = pd.DataFrame({
        "Fecha": pd.to_datetime(df_gen["Fecha"], dayfirst=True, format="mixed", errors="coerce"),
        "Periodo": df_gen["Periodo_Norm"],
        "Comprobante": df_gen["Comprobante"],
        "Tipo": df_gen["Tipo"].astype(str).str.strip(),
        "PtoVenta": df_gen["Pto. Venta"].astype(int),
        "Nro": df_gen["Nro."].astype(int),
        "Cliente": df_gen[col_cli_gen],
        "CUIT": df_gen[col_cuit_gen],
        "NetoGravado": df_gen[col_grav_gen].fillna(0.0),
        "ExentoExportacion": df_gen[col_exen_gen].fillna(0.0),
        "Neto": df_gen[col_neto_gen].fillna(0.0),
        "ArchivoOrigen": df_gen[col_arch_gen]
    })

    df_ecommerce_final.sort_values(by=["Fecha", "PtoVenta", "Nro"], inplace=True)
    df_general_final.sort_values(by=["Fecha", "PtoVenta", "Nro"], inplace=True)

    print(f"   -> Ecommerce Unificado final  : {len(df_ecommerce_final):,} comprobantes | Neto: ${df_ecommerce_final['Neto'].sum():,.2f}")
    print(f"   -> Facturación General final  : {len(df_general_final):,} comprobantes | Neto: ${df_general_final['Neto'].sum():,.2f}")

    return df_general_final, df_ecommerce_final, df_ecom_comp


def autoajustar_anchos_hoja(
    ws,
    gutter_cols=None,
    skip_rows=(1, 2, 3),
    min_width=5,
    max_width=50,
    padding=2
):
    """
    Ajusta dinámicamente el ancho de las columnas de una hoja openpyxl
    según el largo máximo del contenido y cabeceras, ignorando títulos combinados
    y preservando columnas espaciadoras (gutters).
    """
    gutter_set = set(gutter_cols or [])
    
    merged_coords = set()
    for rng in ws.merged_cells.ranges:
        if rng.min_col != rng.max_col or rng.min_row != rng.max_row:
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    merged_coords.add((r, c))

    for col in ws.columns:
        col_idx = col[0].column
        col_letter = get_column_letter(col_idx)
        
        if col_letter in gutter_set or col_idx in gutter_set:
            ws.column_dimensions[col_letter].width = 3
            continue
            
        max_len = 0
        for cell in col:
            r = cell.row
            if skip_rows and r in skip_rows:
                continue
            if (r, col_idx) in merged_coords:
                continue
                
            val = cell.value
            if val is None:
                continue
                
            val_str = str(val)
            if val_str.startswith("="):
                nf = str(cell.number_format)
                if "$" in nf:
                    est_len = 16
                elif "%" in nf:
                    est_len = 7
                elif "#,##0" in nf:
                    est_len = 9
                else:
                    est_len = 11
                max_len = max(max_len, est_len)
            else:
                nf = str(cell.number_format)
                if "$" in nf and isinstance(val, (int, float)):
                    str_len = len(f"${abs(val):,.2f}") + (1 if val < 0 else 0)
                elif "%" in nf and isinstance(val, (int, float)):
                    str_len = len(f"{val:.1%}")
                elif "#,##0" in nf and isinstance(val, (int, float)):
                    str_len = len(f"{int(val):,}")
                else:
                    str_len = len(val_str)
                    
                max_len = max(max_len, str_len)
                
        if max_len > 0:
            final_width = max(min_width, min(max_len + padding, max_width))
            ws.column_dimensions[col_letter].width = final_width


def generar_reporte_excel_consolidado(
    df_general: pd.DataFrame,
    df_ecommerce: pd.DataFrame,
    df_ecom_comp: pd.DataFrame,
    path_salida: str,
    tag_periodo: str
):
    """Genera el libro Excel final con todas las hojas formateadas bajo el estándar de Subdiario."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_main_title = Font(name="Segoe UI", size=12, bold=True, color="000000")
    font_grp_header = Font(name="Segoe UI", size=10, bold=True, color="000000")
    font_col_header = Font(name="Segoe UI", size=10, bold=True, color="000000")
    font_row_regular = Font(name="Segoe UI", size=10, color="000000")
    font_tot_bold = Font(name="Segoe UI", size=10, bold=True, color="000000")

    fill_title = PatternFill("solid", fgColor="E0E0E0")
    fill_general = PatternFill("solid", fgColor="EBEBEB")
    fill_ecommerce = PatternFill("solid", fgColor="DFDFDF")
    fill_tiendas = PatternFill("solid", fgColor="E8EEF5")
    fill_total_hdr = PatternFill("solid", fgColor="D0D0D0")
    fill_zebra = PatternFill("solid", fgColor="FAFAFA")
    fill_total_row = PatternFill("solid", fgColor="E6E6E6")

    border_color_cell = "B0B0B0"
    border_color_strong = "505050"
    thin_side = Side(style="thin", color=border_color_cell)
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(
        left=thin_side, right=thin_side,
        top=Side(style="thin", color=border_color_strong),
        bottom=Side(style="double", color=border_color_strong)
    )

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # ==========================================================================
    # HOJA 1: GRAL VS ECOMMERCE
    # ==========================================================================
    ws_m_gen = wb.create_sheet(title="Gral vs Ecommerce")
    ws_m_gen.views.sheetView[0].showGridLines = True

    ws_m_gen.merge_cells("A1:P1")
    c_t = ws_m_gen.cell(row=1, column=1, value=f"COMPARATIVA DE INGRESOS (MENSUAL) - FACTURACION GENERAL vs ECOMMERCE [{tag_periodo}]")
    c_t.font = font_main_title; c_t.fill = fill_title; c_t.alignment = align_center
    c_t.border = Border(top=Side(style="thin", color=border_color_strong), bottom=Side(style="thin", color=border_color_strong))
    ws_m_gen.row_dimensions[1].height = 28
    ws_m_gen.row_dimensions[2].height = 6

    ws_m_gen.merge_cells("A3:B3")
    c = ws_m_gen.cell(row=3, column=1, value="PERIODO")
    c.font = font_grp_header; c.fill = fill_title; c.alignment = align_center; c.border = border_cell
    ws_m_gen.cell(row=3, column=2).border = border_cell

    ws_m_gen.merge_cells("D3:G3")
    c = ws_m_gen.cell(row=3, column=4, value="FACTURACION GENERAL")
    c.font = font_grp_header; c.fill = fill_general; c.alignment = align_center; c.border = border_cell
    for ci in range(5, 8): ws_m_gen.cell(row=3, column=ci).border = border_cell

    ws_m_gen.merge_cells("I3:L3")
    c = ws_m_gen.cell(row=3, column=9, value="ECOMMERCE CONSOLIDADO")
    c.font = font_grp_header; c.fill = fill_ecommerce; c.alignment = align_center; c.border = border_cell
    for ci in range(10, 13): ws_m_gen.cell(row=3, column=ci).border = border_cell

    ws_m_gen.merge_cells("N3:P3")
    c = ws_m_gen.cell(row=3, column=14, value="TOTAL CONSOLIDADO EMPRESA")
    c.font = font_grp_header; c.fill = fill_total_hdr; c.alignment = align_center; c.border = border_cell
    for ci in range(15, 17): ws_m_gen.cell(row=3, column=ci).border = border_cell
    ws_m_gen.row_dimensions[3].height = 22

    headers_gen_cols = {
        1: ("Periodo", fill_title),
        2: ("Mes", fill_title),
        4: ("Cant. Fact.", fill_general),
        5: ("Neto ($)", fill_general),
        6: ("Promedio ($)", fill_general),
        7: ("% Part.", fill_general),
        9: ("Cant. Fact.", fill_ecommerce),
        10: ("Neto ($)", fill_ecommerce),
        11: ("Promedio ($)", fill_ecommerce),
        12: ("% Part.", fill_ecommerce),
        14: ("Total Fact.", fill_total_hdr),
        15: ("Monto Neto Total ($)", fill_total_hdr),
        16: ("Promedio ($)", fill_total_hdr),
    }
    for col_idx, (h_text, h_fill) in headers_gen_cols.items():
        cell = ws_m_gen.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_col_header; cell.fill = h_fill; cell.alignment = align_center; cell.border = border_cell
    ws_m_gen.row_dimensions[4].height = 22

    periodos_todos = sorted(list(set(df_general["Periodo"].unique()).union(set(df_ecommerce["Periodo"].unique()))))
    start_r = 5
    current_r = start_r

    for i, per in enumerate(periodos_todos):
        fill_cur = fill_zebra if i % 2 == 1 else None
        sub_g = df_general[df_general["Periodo"] == per]
        sub_e = df_ecommerce[df_ecommerce["Periodo"] == per]

        y = int(per[:4]); m = int(per[5:7])
        mes_txt = f"{MESES_ES.get(m, '')} {y}"

        cnt_g = len(sub_g); neto_g = sub_g["Neto"].sum()
        cnt_e = len(sub_e); neto_e = sub_e["Neto"].sum()

        ws_m_gen.cell(row=current_r, column=1, value=per).alignment = align_center
        ws_m_gen.cell(row=current_r, column=2, value=mes_txt).alignment = align_left

        ws_m_gen.cell(row=current_r, column=4, value=cnt_g).number_format = "#,##0"
        ws_m_gen.cell(row=current_r, column=5, value=neto_g).number_format = "$#,##0.00"
        ws_m_gen.cell(row=current_r, column=6, value=f"=IF(D{current_r}>0, E{current_r}/D{current_r}, 0)").number_format = "$#,##0.00"
        ws_m_gen.cell(row=current_r, column=7, value=f"=IF(O{current_r}>0, E{current_r}/O{current_r}, 0)").number_format = "0.0%"

        ws_m_gen.cell(row=current_r, column=9, value=cnt_e).number_format = "#,##0"
        ws_m_gen.cell(row=current_r, column=10, value=neto_e).number_format = "$#,##0.00"
        ws_m_gen.cell(row=current_r, column=11, value=f"=IF(I{current_r}>0, J{current_r}/I{current_r}, 0)").number_format = "$#,##0.00"
        ws_m_gen.cell(row=current_r, column=12, value=f"=IF(O{current_r}>0, J{current_r}/O{current_r}, 0)").number_format = "0.0%"

        ws_m_gen.cell(row=current_r, column=14, value=f"=D{current_r}+I{current_r}").number_format = "#,##0"
        ws_m_gen.cell(row=current_r, column=15, value=f"=E{current_r}+J{current_r}").number_format = "$#,##0.00"
        ws_m_gen.cell(row=current_r, column=16, value=f"=IF(N{current_r}>0, O{current_r}/N{current_r}, 0)").number_format = "$#,##0.00"

        for c_idx in headers_gen_cols.keys():
            cell = ws_m_gen.cell(row=current_r, column=c_idx)
            cell.font = font_row_regular; cell.border = border_cell
            if c_idx >= 4: cell.alignment = align_right
            if fill_cur: cell.fill = fill_cur
        ws_m_gen.row_dimensions[current_r].height = 20
        current_r += 1

    end_data_r = current_r - 1

    ws_m_gen.merge_cells(f"A{current_r}:B{current_r}")
    c_tot = ws_m_gen.cell(row=current_r, column=1, value="TOTAL ACUMULADO")
    c_tot.alignment = align_center

    ws_m_gen.cell(row=current_r, column=4, value=f"=SUM(D{start_r}:D{end_data_r})").number_format = "#,##0"
    ws_m_gen.cell(row=current_r, column=5, value=f"=SUM(E{start_r}:E{end_data_r})").number_format = "$#,##0.00"
    ws_m_gen.cell(row=current_r, column=6, value=f"=IF(D{current_r}>0, E{current_r}/D{current_r}, 0)").number_format = "$#,##0.00"
    ws_m_gen.cell(row=current_r, column=7, value=f"=IF(O{current_r}>0, E{current_r}/O{current_r}, 0)").number_format = "0.0%"

    ws_m_gen.cell(row=current_r, column=9, value=f"=SUM(I{start_r}:I{end_data_r})").number_format = "#,##0"
    ws_m_gen.cell(row=current_r, column=10, value=f"=SUM(J{start_r}:J{end_data_r})").number_format = "$#,##0.00"
    ws_m_gen.cell(row=current_r, column=11, value=f"=IF(I{current_r}>0, J{current_r}/I{current_r}, 0)").number_format = "$#,##0.00"
    ws_m_gen.cell(row=current_r, column=12, value=f"=IF(O{current_r}>0, J{current_r}/O{current_r}, 0)").number_format = "0.0%"

    ws_m_gen.cell(row=current_r, column=14, value=f"=SUM(N{start_r}:N{end_data_r})").number_format = "#,##0"
    ws_m_gen.cell(row=current_r, column=15, value=f"=SUM(O{start_r}:O{end_data_r})").number_format = "$#,##0.00"
    ws_m_gen.cell(row=current_r, column=16, value=f"=IF(N{current_r}>0, O{current_r}/N{current_r}, 0)").number_format = "$#,##0.00"

    for c_idx in headers_gen_cols.keys():
        cell = ws_m_gen.cell(row=current_r, column=c_idx)
        cell.font = font_tot_bold; cell.fill = fill_total_row; cell.border = border_total
        if c_idx >= 4: cell.alignment = align_right
    ws_m_gen.row_dimensions[current_r].height = 24

    autoajustar_anchos_hoja(ws_m_gen, gutter_cols=["C", "H", "M"], skip_rows=(1, 2, 3), min_width=5)

    ws_m_gen.page_setup.orientation = ws_m_gen.ORIENTATION_LANDSCAPE
    ws_m_gen.page_setup.paperSize = ws_m_gen.PAPERSIZE_A4
    ws_m_gen.sheet_properties.pageSetUpPr.fitToPage = True
    ws_m_gen.page_setup.fitToWidth = 1
    ws_m_gen.page_setup.fitToHeight = 1
    ws_m_gen.print_options.gridLines = True

    # ==========================================================================
    # HOJA 2: GRAL VS ECOMMERCE TRIMESTRAL
    # ==========================================================================
    ws_q_gen = wb.create_sheet(title="Gral vs Ecommerce Trimestral")
    ws_q_gen.views.sheetView[0].showGridLines = True

    ws_q_gen.merge_cells("A1:P1")
    c_tq = ws_q_gen.cell(row=1, column=1, value=f"COMPARATIVA DE INGRESOS (TRIMESTRAL) - FACTURACION GENERAL vs ECOMMERCE [{tag_periodo}]")
    c_tq.font = font_main_title; c_tq.fill = fill_title; c_tq.alignment = align_center
    c_tq.border = Border(top=Side(style="thin", color=border_color_strong), bottom=Side(style="thin", color=border_color_strong))
    ws_q_gen.row_dimensions[1].height = 28
    ws_q_gen.row_dimensions[2].height = 6

    ws_q_gen.merge_cells("A3:B3")
    c = ws_q_gen.cell(row=3, column=1, value="PERIODO")
    c.font = font_grp_header; c.fill = fill_title; c.alignment = align_center; c.border = border_cell
    ws_q_gen.cell(row=3, column=2).border = border_cell

    ws_q_gen.merge_cells("D3:G3")
    c = ws_q_gen.cell(row=3, column=4, value="FACTURACION GENERAL")
    c.font = font_grp_header; c.fill = fill_general; c.alignment = align_center; c.border = border_cell
    for ci in range(5, 8): ws_q_gen.cell(row=3, column=ci).border = border_cell

    ws_q_gen.merge_cells("I3:L3")
    c = ws_q_gen.cell(row=3, column=9, value="ECOMMERCE CONSOLIDADO")
    c.font = font_grp_header; c.fill = fill_ecommerce; c.alignment = align_center; c.border = border_cell
    for ci in range(10, 13): ws_q_gen.cell(row=3, column=ci).border = border_cell

    ws_q_gen.merge_cells("N3:P3")
    c = ws_q_gen.cell(row=3, column=14, value="TOTAL CONSOLIDADO EMPRESA")
    c.font = font_grp_header; c.fill = fill_total_hdr; c.alignment = align_center; c.border = border_cell
    for ci in range(15, 17): ws_q_gen.cell(row=3, column=ci).border = border_cell
    ws_q_gen.row_dimensions[3].height = 22

    for col_idx, (h_text, h_fill) in headers_gen_cols.items():
        cell = ws_q_gen.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_col_header; cell.fill = h_fill; cell.alignment = align_center; cell.border = border_cell
    ws_q_gen.cell(row=4, column=2, value="Detalle Trimestre")
    ws_q_gen.row_dimensions[4].height = 22

    df_g_q = df_general.copy(); df_e_q = df_ecommerce.copy()
    for df in [df_g_q, df_e_q]:
        df["Year"] = df["Fecha"].dt.year
        df["Q"] = ((df["Fecha"].dt.month - 1) // 3) + 1
        df["Q_Key"] = df["Year"].astype(str) + "-Q" + df["Q"].astype(str)

    all_q_keys = sorted(list(set(df_g_q["Q_Key"].unique()).union(set(df_e_q["Q_Key"].unique()))))
    start_rq1 = 5
    current_rq1 = start_rq1

    for i, q_k in enumerate(all_q_keys):
        fill_cur = fill_zebra if i % 2 == 1 else None
        year = int(q_k.split("-Q")[0])
        q_num = int(q_k.split("-Q")[1])
        q_label = f"{q_num}T {year}"

        sub_g = df_g_q[df_g_q["Q_Key"] == q_k]
        sub_e = df_e_q[df_e_q["Q_Key"] == q_k]

        meses_p = sorted(list(set(sub_g["Fecha"].dt.month.unique()).union(set(sub_e["Fecha"].dt.month.unique()))))
        if len(meses_p) == 1:
            detalle_lbl = f"{MESES_ABREV.get(meses_p[0], '')} {year} (Mes único)"
        elif len(meses_p) < 3:
            detalle_lbl = f"{MESES_ABREV.get(meses_p[0], '')} - {MESES_ABREV.get(meses_p[-1], '')} {year} (Parcial)"
        else:
            q_nombres = {1: "Ene - Mar", 2: "Abr - Jun", 3: "Jul - Sep", 4: "Oct - Dic"}
            detalle_lbl = f"{q_nombres.get(q_num, '')} {year}"

        ws_q_gen.cell(row=current_rq1, column=1, value=q_label).alignment = align_center
        ws_q_gen.cell(row=current_rq1, column=2, value=detalle_lbl).alignment = align_left

        ws_q_gen.cell(row=current_rq1, column=4, value=len(sub_g)).number_format = "#,##0"
        ws_q_gen.cell(row=current_rq1, column=5, value=sub_g["Neto"].sum()).number_format = "$#,##0.00"
        ws_q_gen.cell(row=current_rq1, column=6, value=f"=IF(D{current_rq1}>0, E{current_rq1}/D{current_rq1}, 0)").number_format = "$#,##0.00"
        ws_q_gen.cell(row=current_rq1, column=7, value=f"=IF(O{current_rq1}>0, E{current_rq1}/O{current_rq1}, 0)").number_format = "0.0%"

        ws_q_gen.cell(row=current_rq1, column=9, value=len(sub_e)).number_format = "#,##0"
        ws_q_gen.cell(row=current_rq1, column=10, value=sub_e["Neto"].sum()).number_format = "$#,##0.00"
        ws_q_gen.cell(row=current_rq1, column=11, value=f"=IF(I{current_rq1}>0, J{current_rq1}/I{current_rq1}, 0)").number_format = "$#,##0.00"
        ws_q_gen.cell(row=current_rq1, column=12, value=f"=IF(O{current_rq1}>0, J{current_rq1}/O{current_rq1}, 0)").number_format = "0.0%"

        ws_q_gen.cell(row=current_rq1, column=14, value=f"=D{current_rq1}+I{current_rq1}").number_format = "#,##0"
        ws_q_gen.cell(row=current_rq1, column=15, value=f"=E{current_rq1}+J{current_rq1}").number_format = "$#,##0.00"
        ws_q_gen.cell(row=current_rq1, column=16, value=f"=IF(N{current_rq1}>0, O{current_rq1}/N{current_rq1}, 0)").number_format = "$#,##0.00"

        for c_idx in headers_gen_cols.keys():
            cell = ws_q_gen.cell(row=current_rq1, column=c_idx)
            cell.font = font_row_regular; cell.border = border_cell
            if c_idx >= 4: cell.alignment = align_right
            if fill_cur: cell.fill = fill_cur
        ws_q_gen.row_dimensions[current_rq1].height = 20
        current_rq1 += 1

    end_data_rq1 = current_rq1 - 1

    ws_q_gen.merge_cells(f"A{current_rq1}:B{current_rq1}")
    c_tot = ws_q_gen.cell(row=current_rq1, column=1, value="TOTAL ACUMULADO")
    c_tot.alignment = align_center

    ws_q_gen.cell(row=current_rq1, column=4, value=f"=SUM(D{start_rq1}:D{end_data_rq1})").number_format = "#,##0"
    ws_q_gen.cell(row=current_rq1, column=5, value=f"=SUM(E{start_rq1}:E{end_data_rq1})").number_format = "$#,##0.00"
    ws_q_gen.cell(row=current_rq1, column=6, value=f"=IF(D{current_rq1}>0, E{current_rq1}/D{current_rq1}, 0)").number_format = "$#,##0.00"
    ws_q_gen.cell(row=current_rq1, column=7, value=f"=IF(O{current_rq1}>0, E{current_rq1}/O{current_rq1}, 0)").number_format = "0.0%"

    ws_q_gen.cell(row=current_rq1, column=9, value=f"=SUM(I{start_rq1}:I{end_data_rq1})").number_format = "#,##0"
    ws_q_gen.cell(row=current_rq1, column=10, value=f"=SUM(J{start_rq1}:J{end_data_rq1})").number_format = "$#,##0.00"
    ws_q_gen.cell(row=current_rq1, column=11, value=f"=IF(I{current_rq1}>0, J{current_rq1}/I{current_rq1}, 0)").number_format = "$#,##0.00"
    ws_q_gen.cell(row=current_rq1, column=12, value=f"=IF(O{current_rq1}>0, J{current_rq1}/O{current_rq1}, 0)").number_format = "0.0%"

    ws_q_gen.cell(row=current_rq1, column=14, value=f"=SUM(N{start_rq1}:N{end_data_rq1})").number_format = "#,##0"
    ws_q_gen.cell(row=current_rq1, column=15, value=f"=SUM(O{start_rq1}:O{end_data_rq1})").number_format = "$#,##0.00"
    ws_q_gen.cell(row=current_rq1, column=16, value=f"=IF(N{current_rq1}>0, O{current_rq1}/N{current_rq1}, 0)").number_format = "$#,##0.00"

    for c_idx in headers_gen_cols.keys():
        cell = ws_q_gen.cell(row=current_rq1, column=c_idx)
        cell.font = font_tot_bold; cell.fill = fill_total_row; cell.border = border_total
        if c_idx >= 4: cell.alignment = align_right
    ws_q_gen.row_dimensions[current_rq1].height = 24

    autoajustar_anchos_hoja(ws_q_gen, gutter_cols=["C", "H", "M"], skip_rows=(1, 2, 3), min_width=5)

    ws_q_gen.page_setup.orientation = ws_q_gen.ORIENTATION_LANDSCAPE
    ws_q_gen.page_setup.paperSize = ws_q_gen.PAPERSIZE_A4
    ws_q_gen.sheet_properties.pageSetUpPr.fitToPage = True
    ws_q_gen.page_setup.fitToWidth = 1
    ws_q_gen.page_setup.fitToHeight = 1
    ws_q_gen.print_options.gridLines = True

    # ==========================================================================
    # HOJAS 3 Y 4: ECOMMERCE (MENSUAL Y TRIMESTRAL) — DINÁMICAS POR TIENDAS
    # ==========================================================================
    tiendas_reporte = list(cfg_analytics.get_codigos_tiendas(solo_habilitadas=True))
    for t_obs in sorted(df_ecommerce["Tienda"].dropna().astype(str).unique()):
        t_u = t_obs.strip().upper()
        if t_u and t_u not in tiendas_reporte:
            tiendas_reporte.append(t_u)

    def _construir_hoja_ecommerce_comparativa(
        title_sheet: str,
        titulo_banner: str,
        col2_header: str,
        filas_periodos: list,
    ):
        ws_ec = wb.create_sheet(title=title_sheet)
        ws_ec.views.sheetView[0].showGridLines = True

        n_tiendas = len(tiendas_reporte)
        tot_base_col = 4 + n_tiendas * 5
        last_col = tot_base_col + 3
        last_col_let = get_column_letter(last_col)

        ws_ec.merge_cells(f"A1:{last_col_let}1")
        c_tit = ws_ec.cell(row=1, column=1, value=titulo_banner)
        c_tit.font = font_main_title
        c_tit.fill = fill_title
        c_tit.alignment = align_center
        for ci in range(1, last_col + 1):
            cell = ws_ec.cell(row=1, column=ci)
            cell.border = Border(
                top=Side(style="thin", color=border_color_strong),
                bottom=Side(style="thin", color=border_color_strong),
            )
            cell.fill = fill_title
        ws_ec.row_dimensions[1].height = 28
        ws_ec.row_dimensions[2].height = 6

        # Encabezados de grupo (fila 3) y subcolumnas (fila 4)
        ws_ec.merge_cells("A3:B3")
        c = ws_ec.cell(row=3, column=1, value="PERIODO")
        c.font = font_grp_header; c.fill = fill_title; c.alignment = align_center; c.border = border_cell
        ws_ec.cell(row=3, column=2).border = border_cell

        headers_ec = {
            1: ("Periodo", fill_title),
            2: (col2_header, fill_title),
        }
        gutters_ec = [get_column_letter(3)]
        bloques_tiendas = []

        for idx_t, cod in enumerate(tiendas_reporte):
            base_c = 4 + idx_t * 5
            nom_t = cfg_analytics.obtener_nombre_tienda(cod)
            ws_ec.merge_cells(start_row=3, start_column=base_c, end_row=3, end_column=base_c + 3)
            cg = ws_ec.cell(row=3, column=base_c, value=f"{nom_t.upper()} ({cod})")
            cg.font = font_grp_header; cg.fill = fill_tiendas; cg.alignment = align_center; cg.border = border_cell
            for ci in range(base_c + 1, base_c + 4):
                ws_ec.cell(row=3, column=ci).border = border_cell

            headers_ec[base_c] = (f"{cod} Fact.", fill_tiendas)
            headers_ec[base_c + 1] = (f"{cod} Neto ($)", fill_tiendas)
            headers_ec[base_c + 2] = (f"{cod} Prom. ($)", fill_tiendas)
            headers_ec[base_c + 3] = (f"{cod} % Part.", fill_tiendas)
            gutters_ec.append(get_column_letter(base_c + 4))
            bloques_tiendas.append((cod, base_c))

        ws_ec.merge_cells(start_row=3, start_column=tot_base_col, end_row=3, end_column=tot_base_col + 3)
        cg_tot = ws_ec.cell(row=3, column=tot_base_col, value="TOTAL ECOMMERCE CONSOLIDADO")
        cg_tot.font = font_grp_header; cg_tot.fill = fill_total_hdr; cg_tot.alignment = align_center; cg_tot.border = border_cell
        for ci in range(tot_base_col + 1, tot_base_col + 4):
            ws_ec.cell(row=3, column=ci).border = border_cell
        ws_ec.row_dimensions[3].height = 22

        headers_ec[tot_base_col] = ("Total Fact.", fill_total_hdr)
        headers_ec[tot_base_col + 1] = ("Monto Neto Total ($)", fill_total_hdr)
        headers_ec[tot_base_col + 2] = ("Promedio ($)", fill_total_hdr)
        headers_ec[tot_base_col + 3] = ("Unidades", fill_total_hdr)

        for col_idx, (h_text, h_fill) in headers_ec.items():
            cell = ws_ec.cell(row=4, column=col_idx, value=h_text)
            cell.font = font_col_header; cell.fill = h_fill; cell.alignment = align_center; cell.border = border_cell
        ws_ec.row_dimensions[4].height = 22

        col_tot_fact_let = get_column_letter(tot_base_col)
        col_tot_neto_let = get_column_letter(tot_base_col + 1)
        col_tot_unid_let = get_column_letter(tot_base_col + 3)

        start_row_ec = 5
        curr_r = start_row_ec
        for i, (lbl_col1, lbl_col2, sub_e) in enumerate(filas_periodos):
            fill_cur = fill_zebra if i % 2 == 1 else None
            ws_ec.cell(row=curr_r, column=1, value=lbl_col1).alignment = align_center
            ws_ec.cell(row=curr_r, column=2, value=lbl_col2).alignment = align_left

            refs_fact = []
            refs_neto = []
            for cod, base_c in bloques_tiendas:
                sub_t = sub_e[sub_e["Tienda"] == cod]
                c_f_let = get_column_letter(base_c)
                c_n_let = get_column_letter(base_c + 1)
                refs_fact.append(f"{c_f_let}{curr_r}")
                refs_neto.append(f"{c_n_let}{curr_r}")

                ws_ec.cell(row=curr_r, column=base_c, value=len(sub_t)).number_format = "#,##0"
                ws_ec.cell(row=curr_r, column=base_c + 1, value=sub_t["Neto"].sum()).number_format = "$#,##0.00"
                ws_ec.cell(row=curr_r, column=base_c + 2, value=f"=IF({c_f_let}{curr_r}>0, {c_n_let}{curr_r}/{c_f_let}{curr_r}, 0)").number_format = "$#,##0.00"
                ws_ec.cell(row=curr_r, column=base_c + 3, value=f"=IF({col_tot_neto_let}{curr_r}>0, {c_n_let}{curr_r}/{col_tot_neto_let}{curr_r}, 0)").number_format = "0.0%"

            formula_tot_f = "=" + "+".join(refs_fact) if refs_fact else 0
            formula_tot_n = "=" + "+".join(refs_neto) if refs_neto else 0
            ws_ec.cell(row=curr_r, column=tot_base_col, value=formula_tot_f).number_format = "#,##0"
            ws_ec.cell(row=curr_r, column=tot_base_col + 1, value=formula_tot_n).number_format = "$#,##0.00"
            ws_ec.cell(row=curr_r, column=tot_base_col + 2, value=f"=IF({col_tot_fact_let}{curr_r}>0, {col_tot_neto_let}{curr_r}/{col_tot_fact_let}{curr_r}, 0)").number_format = "$#,##0.00"
            ws_ec.cell(row=curr_r, column=tot_base_col + 3, value=sub_e["Unidades"].sum()).number_format = "#,##0"

            for c_idx in headers_ec.keys():
                cell = ws_ec.cell(row=curr_r, column=c_idx)
                cell.font = font_row_regular; cell.border = border_cell
                if c_idx >= 4:
                    cell.alignment = align_right
                if fill_cur:
                    cell.fill = fill_cur
            ws_ec.row_dimensions[curr_r].height = 20
            curr_r += 1

        end_row_ec = curr_r - 1

        ws_ec.merge_cells(f"A{curr_r}:B{curr_r}")
        c_tot = ws_ec.cell(row=curr_r, column=1, value="TOTAL ACUMULADO")
        c_tot.alignment = align_center

        for _, base_c in bloques_tiendas:
            c_f_let = get_column_letter(base_c)
            c_n_let = get_column_letter(base_c + 1)
            ws_ec.cell(row=curr_r, column=base_c, value=f"=SUM({c_f_let}{start_row_ec}:{c_f_let}{end_row_ec})").number_format = "#,##0"
            ws_ec.cell(row=curr_r, column=base_c + 1, value=f"=SUM({c_n_let}{start_row_ec}:{c_n_let}{end_row_ec})").number_format = "$#,##0.00"
            ws_ec.cell(row=curr_r, column=base_c + 2, value=f"=IF({c_f_let}{curr_r}>0, {c_n_let}{curr_r}/{c_f_let}{curr_r}, 0)").number_format = "$#,##0.00"
            ws_ec.cell(row=curr_r, column=base_c + 3, value=f"=IF({col_tot_neto_let}{curr_r}>0, {c_n_let}{curr_r}/{col_tot_neto_let}{curr_r}, 0)").number_format = "0.0%"

        ws_ec.cell(row=curr_r, column=tot_base_col, value=f"=SUM({col_tot_fact_let}{start_row_ec}:{col_tot_fact_let}{end_row_ec})").number_format = "#,##0"
        ws_ec.cell(row=curr_r, column=tot_base_col + 1, value=f"=SUM({col_tot_neto_let}{start_row_ec}:{col_tot_neto_let}{end_row_ec})").number_format = "$#,##0.00"
        ws_ec.cell(row=curr_r, column=tot_base_col + 2, value=f"=IF({col_tot_fact_let}{curr_r}>0, {col_tot_neto_let}{curr_r}/{col_tot_fact_let}{curr_r}, 0)").number_format = "$#,##0.00"
        ws_ec.cell(row=curr_r, column=tot_base_col + 3, value=f"=SUM({col_tot_unid_let}{start_row_ec}:{col_tot_unid_let}{end_row_ec})").number_format = "#,##0"

        for c_idx in headers_ec.keys():
            cell = ws_ec.cell(row=curr_r, column=c_idx)
            cell.font = font_tot_bold; cell.fill = fill_total_row; cell.border = border_total
            if c_idx >= 4:
                cell.alignment = align_right
        ws_ec.row_dimensions[curr_r].height = 24

        autoajustar_anchos_hoja(ws_ec, gutter_cols=gutters_ec, skip_rows=(1, 2, 3), min_width=5)

        ws_ec.page_setup.orientation = ws_ec.ORIENTATION_LANDSCAPE
        ws_ec.page_setup.paperSize = ws_ec.PAPERSIZE_A4
        ws_ec.sheet_properties.pageSetUpPr.fitToPage = True
        ws_ec.page_setup.fitToWidth = 1
        ws_ec.page_setup.fitToHeight = 1
        ws_ec.print_options.gridLines = True

    # Hoja 3: Ecommerce Mensual
    filas_mensuales_ec = []
    for per in periodos_todos:
        y = int(per[:4]); m = int(per[5:7])
        mes_txt = f"{MESES_ES.get(m, '')} {y}"
        filas_mensuales_ec.append((per, mes_txt, df_ecommerce[df_ecommerce["Periodo"] == per]))
    _construir_hoja_ecommerce_comparativa(
        title_sheet="Ecommerce",
        titulo_banner=f"INGRESOS ECOMMERCE (MENSUAL) - DESGLOSE COMPARATIVO POR TIENDA [{tag_periodo}]",
        col2_header="Mes",
        filas_periodos=filas_mensuales_ec,
    )

    # Hoja 4: Ecommerce Trimestral
    filas_trim_ec = []
    q_nombres = {1: "Ene - Mar", 2: "Abr - Jun", 3: "Jul - Sep", 4: "Oct - Dic"}
    for q_k in all_q_keys:
        year = int(q_k.split("-Q")[0])
        q_num = int(q_k.split("-Q")[1])
        q_label = f"{q_num}T {year}"
        sub_e = df_e_q[df_e_q["Q_Key"] == q_k]
        meses_p = sorted(list(sub_e["Fecha"].dt.month.unique()))
        if len(meses_p) == 1:
            detalle_lbl = f"{MESES_ABREV.get(meses_p[0], '')} {year} (Mes único)"
        elif len(meses_p) < 3:
            detalle_lbl = f"{MESES_ABREV.get(meses_p[0], '')} - {MESES_ABREV.get(meses_p[-1], '')} {year} (Parcial)"
        else:
            detalle_lbl = f"{q_nombres.get(q_num, '')} {year}"
        filas_trim_ec.append((q_label, detalle_lbl, sub_e))
    _construir_hoja_ecommerce_comparativa(
        title_sheet="Ecommerce Trimestral",
        titulo_banner=f"INGRESOS ECOMMERCE (TRIMESTRAL) - DESGLOSE COMPARATIVO POR TIENDA [{tag_periodo}]",
        col2_header="Detalle Trimestre",
        filas_periodos=filas_trim_ec,
    )

    # ==========================================================================
    # HOJA 5: CONTROL DE CONCILIACION
    # =================================================================================================
    ws_ctrl = wb.create_sheet(title="Control Conciliacion")
    ws_ctrl.views.sheetView[0].showGridLines = True

    ws_ctrl.merge_cells("A1:I1")
    c_ctrl = ws_ctrl.cell(row=1, column=1, value=f"AUDITORIA Y CONTROL DE CONCILIACION: SUBDIARIOS vs ECOMMERCE [{tag_periodo}]")
    c_ctrl.font = font_main_title; c_ctrl.fill = fill_title; c_ctrl.alignment = align_center
    c_ctrl.border = Border(top=Side(style="thin", color=border_color_strong), bottom=Side(style="thin", color=border_color_strong))
    ws_ctrl.row_dimensions[1].height = 28
    ws_ctrl.row_dimensions[2].height = 6

    ws_ctrl.merge_cells("B3:C3")
    c = ws_ctrl.cell(row=3, column=2, value="SUBDIARIO ECOMMERCE")
    c.font = font_grp_header; c.fill = fill_general; c.alignment = align_center; c.border = border_cell
    ws_ctrl.cell(row=3, column=3).border = border_cell

    ws_ctrl.merge_cells("E3:F3")
    c = ws_ctrl.cell(row=3, column=5, value="INGRESOS ECOMMERCE UNIF.")
    c.font = font_grp_header; c.fill = fill_ecommerce; c.alignment = align_center; c.border = border_cell
    ws_ctrl.cell(row=3, column=6).border = border_cell

    ws_ctrl.merge_cells("H3:I3")
    c = ws_ctrl.cell(row=3, column=8, value="DIFERENCIAS (AUDITORIA)")
    c.font = font_grp_header; c.fill = fill_total_hdr; c.alignment = align_center; c.border = border_cell
    ws_ctrl.cell(row=3, column=9).border = border_cell
    ws_ctrl.row_dimensions[3].height = 22

    ctrl_headers = {
        1: ("Periodo", fill_title),
        2: ("Cant. Fact.", fill_general),
        3: ("Neto ($)", fill_general),
        5: ("Cant. Fact.", fill_ecommerce),
        6: ("Neto ($)", fill_ecommerce),
        8: ("Dif. Cant.", fill_total_hdr),
        9: ("Dif. Neto ($)", fill_total_hdr),
    }
    for col_idx, (h_text, h_fill) in ctrl_headers.items():
        cell = ws_ctrl.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_col_header; cell.fill = h_fill; cell.alignment = align_center; cell.border = border_cell
    ws_ctrl.row_dimensions[4].height = 22

    start_rc = 5
    current_rc = start_rc
    for i, per in enumerate(periodos_todos):
        fill_cur = fill_zebra if i % 2 == 1 else None
        sub_e = df_ecommerce[df_ecommerce["Periodo"] == per]
        cnt = len(sub_e); neto = sub_e["Neto"].sum()

        sub_ec = df_ecom_comp[df_ecom_comp["Periodo_Norm"] == per]
        cnt_ec = len(sub_ec)
        neto_ec = sub_ec["MontoNeto"].sum()

        ws_ctrl.cell(row=current_rc, column=1, value=per).alignment = align_center
        ws_ctrl.cell(row=current_rc, column=2, value=cnt).number_format = "#,##0"
        ws_ctrl.cell(row=current_rc, column=3, value=neto).number_format = "$#,##0.00"

        ws_ctrl.cell(row=current_rc, column=5, value=cnt_ec).number_format = "#,##0"
        ws_ctrl.cell(row=current_rc, column=6, value=neto_ec).number_format = "$#,##0.00"

        ws_ctrl.cell(row=current_rc, column=8, value=f"=B{current_rc}-E{current_rc}").number_format = "#,##0"
        ws_ctrl.cell(row=current_rc, column=9, value=f"=C{current_rc}-F{current_rc}").number_format = "$#,##0.00"

        for c_idx in ctrl_headers.keys():
            cell = ws_ctrl.cell(row=current_rc, column=c_idx)
            cell.font = font_row_regular; cell.border = border_cell
            if c_idx >= 2: cell.alignment = align_right
            if fill_cur: cell.fill = fill_cur
        ws_ctrl.row_dimensions[current_rc].height = 20
        current_rc += 1

    end_data_rc = current_rc - 1

    # Totales Control
    ws_ctrl.cell(row=current_rc, column=1, value="TOTAL CONCILIADO").alignment = align_center
    ws_ctrl.cell(row=current_rc, column=2, value=f"=SUM(B{start_rc}:B{end_data_rc})").number_format = "#,##0"
    ws_ctrl.cell(row=current_rc, column=3, value=f"=SUM(C{start_rc}:C{end_data_rc})").number_format = "$#,##0.00"
    ws_ctrl.cell(row=current_rc, column=5, value=f"=SUM(E{start_rc}:E{end_data_rc})").number_format = "#,##0"
    ws_ctrl.cell(row=current_rc, column=6, value=f"=SUM(F{start_rc}:F{end_data_rc})").number_format = "$#,##0.00"
    ws_ctrl.cell(row=current_rc, column=8, value=f"=B{current_rc}-E{current_rc}").number_format = "#,##0"
    ws_ctrl.cell(row=current_rc, column=9, value=f"=C{current_rc}-F{current_rc}").number_format = "$#,##0.00"

    for c_idx in ctrl_headers.keys():
        cell = ws_ctrl.cell(row=current_rc, column=c_idx)
        cell.font = font_tot_bold; cell.fill = fill_total_row; cell.border = border_total
        if c_idx >= 2: cell.alignment = align_right
    ws_ctrl.row_dimensions[current_rc].height = 24

    autoajustar_anchos_hoja(ws_ctrl, gutter_cols=["D", "G"], skip_rows=(1, 2, 3), min_width=5)

    # ==========================================================================
    # HOJA 4: FACTURACION GENERAL (DETALLE)
    # ==========================================================================
    _escribir_hoja_detalle(wb, "Facturacion General", df_general, fill_general, font_col_header, font_row_regular, fill_zebra, border_cell, es_ecommerce=False)

    # ==========================================================================
    # HOJA 7: DETALLE ECOMMERCE
    # ==========================================================================
    _escribir_hoja_detalle(wb, "Detalle Ecommerce", df_ecommerce, fill_ecommerce, font_col_header, font_row_regular, fill_zebra, border_cell, es_ecommerce=True)

    os.makedirs(os.path.dirname(os.path.abspath(path_salida)), exist_ok=True)
    try:
        wb.save(path_salida)
        print(f"\n[OK] Reporte Final generado exitosamente en:\n  -> {path_salida}")
    except PermissionError:
        p_alt = Path(path_salida).with_name(f"{Path(path_salida).stem}_v2.xlsx")
        wb.save(str(p_alt))
        print(f"\n[AVISO] El archivo original estaba en uso. Guardado en:\n  -> {p_alt}")


def _escribir_hoja_detalle(wb, sheet_name, df_data, fill_hdr, font_hdr, font_reg, fill_zebra, border_cell, es_ecommerce=False):
    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = True
    
    if es_ecommerce:
        headers = [
            "Fecha", "Período", "Comprobante", "Tipo", "Pto. Venta", "Nro.",
            "Tienda", "Canal / Origen", "Cant. Ítems", "Unidades",
            "Cliente / Razón Social", "CUIT / Doc.",
            "Neto Gravado ($)", "Exento/Export. ($)", "Monto Neto Total ($)", "Archivo Origen"
        ]
    else:
        headers = [
            "Fecha", "Período", "Comprobante", "Tipo", "Pto. Venta", "Nro.",
            "Cliente / Razón Social", "CUIT / Doc.",
            "Neto Gravado ($)", "Exento/Export. ($)", "Monto Neto Total ($)", "Archivo Origen"
        ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = font_hdr; cell.fill = fill_hdr; cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_cell
    ws.row_dimensions[1].height = 22
    
    for r_idx, (_, r) in enumerate(df_data.iterrows(), 2):
        fill_cur = fill_zebra if r_idx % 2 == 1 else None
        
        ws.cell(row=r_idx, column=1, value=r["Fecha"].strftime("%d/%m/%Y") if pd.notnull(r["Fecha"]) else "").alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=2, value=r["Periodo"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=3, value=r["Comprobante"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=4, value=r["Tipo"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=5, value=r["PtoVenta"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=6, value=r["Nro"]).alignment = Alignment(horizontal="right")
        
        if es_ecommerce:
            ws.cell(row=r_idx, column=7, value=r.get("Tienda", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r_idx, column=8, value=r.get("CanalOrigen", "")).alignment = Alignment(horizontal="center")
            
            c9 = ws.cell(row=r_idx, column=9, value=r.get("CantItems", 1))
            c9.alignment = Alignment(horizontal="right"); c9.number_format = "#,##0"
            
            c10 = ws.cell(row=r_idx, column=10, value=r.get("Unidades", 1.0))
            c10.alignment = Alignment(horizontal="right"); c10.number_format = "#,##0.0"
            offset = 4
        else:
            offset = 0

        ws.cell(row=r_idx, column=7 + offset, value=r["Cliente"]).alignment = Alignment(horizontal="left")
        ws.cell(row=r_idx, column=8 + offset, value=str(r["CUIT"])).alignment = Alignment(horizontal="center")
        
        c_grav = ws.cell(row=r_idx, column=9 + offset, value=r.get("NetoGravado", 0.0))
        c_grav.alignment = Alignment(horizontal="right"); c_grav.number_format = "$#,##0.00"
        
        c_exen = ws.cell(row=r_idx, column=10 + offset, value=r.get("ExentoExportacion", 0.0))
        c_exen.alignment = Alignment(horizontal="right"); c_exen.number_format = "$#,##0.00"
        
        c_neto = ws.cell(row=r_idx, column=11 + offset, value=r["Neto"])
        c_neto.alignment = Alignment(horizontal="right"); c_neto.number_format = "$#,##0.00"
        
        ws.cell(row=r_idx, column=12 + offset, value=r["ArchivoOrigen"]).alignment = Alignment(horizontal="left")
        
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_reg; cell.border = border_cell
            if fill_cur: cell.fill = fill_cur
        ws.row_dimensions[r_idx].height = 20
        
    autoajustar_anchos_hoja(ws, skip_rows=(), min_width=5, max_width=55)


def ejecutar_unificacion(
    periodo_desde: str = "2025-01",
    periodo_hasta: str = "2026-08",
    path_subdiario: str = None,
    path_ecommerce: str = None,
    path_salida: str = None
):
    print("=" * 75)
    print("   UNIFICADOR Y CONCILIADOR: SUBDIARIO DE VENTAS & INGRESOS ECOMMERCE")
    print("=" * 75)
    
    p_desde_norm = normalizar_periodo(periodo_desde) if periodo_desde else "2025-01"
    p_hasta_norm = normalizar_periodo(periodo_hasta) if periodo_hasta else "2026-08"
    tag_periodo = f"{periodo_a_aa_mm(p_desde_norm)}-{periodo_a_aa_mm(p_hasta_norm)}"
    print(f"Período de Análisis : {p_desde_norm}  -->  {p_hasta_norm} (Tag: {tag_periodo})")

    dir_sub_seg = get_path("analytics_ecommerce", "_cache/segmentados")
    dir_ecom_int = get_path("analytics_ecommerce", "_cache/ecommerce")
    dir_res = get_path("analytics_ecommerce", "2_Resultados/ingresos")

    f_sub = Path(path_subdiario) if path_subdiario else resolver_archivo_intermedio(dir_sub_seg, "*Ventas_Segmentadas.xlsx", tag_periodo)
    f_ecom = Path(path_ecommerce) if path_ecommerce else resolver_archivo_intermedio(dir_ecom_int, "*Ingresos_Unificados.xlsx", tag_periodo)
    f_out = Path(path_salida) if path_salida else (dir_res / f"{tag_periodo} - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx")

    print(f"Subdiario Segmentado: {f_sub}")
    print(f"Ingresos Ecommerce  : {f_ecom}")
    print(f"Reporte Destino     : {f_out}")
    print("-" * 75)

    df_gen, df_ecom, df_ecom_comp = unificar_datos(f_sub, f_ecom, p_desde_norm, p_hasta_norm)
    
    print(f"\n4. Construyendo Reporte Final con formato de Subdiario...")
    generar_reporte_excel_consolidado(df_gen, df_ecom, df_ecom_comp, str(f_out), tag_periodo)
    print("=" * 75)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Unifica Subdiarios de Ventas Segmentados e Ingresos Ecommerce.")
    parser.add_argument("--desde", default="2025-01", help="Período inicio (ej: 25_01 o 2025-01)")
    parser.add_argument("--hasta", default="2026-08", help="Período fin (ej: 26_08 o 2026-08)")
    parser.add_argument("--subdiario", default=None, help="Ruta del Excel de Subdiarios Segmentados")
    parser.add_argument("--ecommerce", default=None, help="Ruta del Excel de Ingresos Ecommerce Unificados")
    parser.add_argument("--salida", default=None, help="Ruta de salida del Reporte Final")

    args = parser.parse_args()
    ejecutar_unificacion(
        periodo_desde=args.desde,
        periodo_hasta=args.hasta,
        path_subdiario=args.subdiario,
        path_ecommerce=args.ecommerce,
        path_salida=args.salida
    )
