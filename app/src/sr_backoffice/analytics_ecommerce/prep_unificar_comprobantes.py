"""
ingresos_ecommerce_unificar_comprobantes.py
-------------------------------------------
Paso 2 del flujo de ingresos de e-commerce.
A partir de la base intermedia 'Ingresos_Ecommerce_Por_Productos', agrupa
y unifica los registros a nivel de COMPROBANTE ÚNICO (ticket/factura).

Calcula para cada comprobante:
- Monto neto total ingresado (suma algebraica de las líneas de producto).
- Cantidad total de unidades vendidas.
- Cantidad de líneas/ítems distintos en el comprobante.

Genera un libro Excel con 3 hojas:
1. 'Detalle_Comprobantes': Base plana consolidada (1 fila por comprobante).
2. 'Resumen_Mensual': Resumen por Período y Tienda (Facturas, Monto Neto, Unidades, Ticket Promedio).
3. 'Matriz_Mensual': Tabla ejecutiva comparativa mensualizada entre tiendas configuradas y Total.

Salida:
- datos/05_Analytics_Ecommerce/_cache/ecommerce/<AA_MM>-<AA_MM>-Ingresos_Unificados.xlsx
- datos/05_Analytics_Ecommerce/_cache/ecommerce/<AA_MM>-<AA_MM>-Ingresos_Unificados.csv
"""

import os
import sys
import re
import argparse
from datetime import datetime
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.core.paths import get_path


def normalizar_periodo(texto: str) -> str:
    """Normaliza períodos a 'AAAA-MM'."""
    if not texto:
        return ""
    texto_limpio = str(texto).strip()
    m_mes_anio = re.match(r"^(\d{1,2})[/-](\d{4})$", texto_limpio)
    if m_mes_anio:
        return f"{int(m_mes_anio.group(2)):04d}-{int(m_mes_anio.group(1)):02d}"
    m_anio_mes = re.match(r"^(\d{4})[/-](\d{1,2})$", texto_limpio)
    if m_anio_mes:
        return f"{int(m_anio_mes.group(1)):04d}-{int(m_anio_mes.group(2)):02d}"
    m_yy_mm = re.match(r"^(\d{2})_(\d{2})$", texto_limpio)
    if m_yy_mm:
        return f"{2000 + int(m_yy_mm.group(1)):04d}-{int(m_yy_mm.group(2)):02d}"
    raise ValueError(f"Formato de período no reconocido: '{texto}'. Use 'MM/AAAA' o 'AAAA-MM'.")


def periodo_a_aa_mm(periodo_str: str) -> str:
    """Convierte '2025-01' o '01/2025' a formato '25_01'."""
    norm = normalizar_periodo(periodo_str)
    return f"{norm[2:4]}_{norm[5:7]}"


def aplicar_estilos_tabla(ws, start_row, df, font_body, border_thin, fill_zebra=None, col_formats=None):
    """Aplica formatos numéricos, alineaciones y celdas a un rango de datos."""
    for r_idx, row_vals in enumerate(df.itertuples(index=False), start=start_row):
        ws.append(list(row_vals))
        ws.row_dimensions[r_idx].height = 19
        use_zebra = (r_idx % 2 == 0) and (fill_zebra is not None)
        
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_body
            cell.border = border_thin
            if use_zebra:
                cell.fill = fill_zebra
                
            col_name = df.columns[c_idx - 1]
            fmt_info = col_formats.get(col_name) if col_formats else None
            if fmt_info:
                if "align" in fmt_info:
                    cell.alignment = fmt_info["align"]
                if "format" in fmt_info:
                    cell.number_format = fmt_info["format"]


def autoajustar_columnas(ws, max_cols=None):
    """Ajusta automáticamente el ancho de las columnas."""
    cols_to_check = range(1, max_cols + 1) if max_cols else range(1, ws.max_column + 1)
    for c_idx in cols_to_check:
        col_letter = get_column_letter(c_idx)
        max_len = 10
        for r_idx in range(1, min(ws.max_row + 1, 100)):
            val = ws.cell(row=r_idx, column=c_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max_len + 3, 40)


def construir_libro_excel(
    df_comp: pd.DataFrame,
    df_resumen: pd.DataFrame,
    df_matriz: pd.DataFrame,
    path_salida: Path,
    tiendas_matriz: list = None,
):
    """Genera el archivo Excel estilizado con las 3 hojas de análisis."""
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header_navy = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    fill_header_teal = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
    fill_header_slate = PatternFill(start_color="37474F", end_color="37474F", fill_type="solid")
    paleta_grupos = [
        fill_header_teal,
        fill_header_navy,
        PatternFill(start_color="6A1B9A", end_color="6A1B9A", fill_type="solid"),
        PatternFill(start_color="795548", end_color="795548", fill_type="solid"),
        PatternFill(start_color="00695C", end_color="00695C", fill_type="solid"),
    ]
    
    font_body = Font(name="Calibri", size=10)
    font_bold = Font(name="Calibri", size=10, bold=True)
    fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    fill_total = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    border_thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    border_total = Border(
        top=Side(style="thin", color="000000"),
        bottom=Side(style="double", color="000000")
    )

    # ----------------------------------------------------
    # HOJA 1: Detalle_Comprobantes
    # ----------------------------------------------------
    ws1 = wb.create_sheet(title="Detalle_Comprobantes")
    ws1.views.sheetView[0].showGridLines = True
    
    headers1 = list(df_comp.columns)
    ws1.append(headers1)
    ws1.row_dimensions[1].height = 28
    for c_idx in range(1, len(headers1) + 1):
        cell = ws1.cell(row=1, column=c_idx)
        cell.font = font_header
        cell.fill = fill_header_navy
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_thin
        
    formats1 = {
        "Fecha": {"align": align_center},
        "Periodo": {"align": align_center},
        "Anio": {"align": align_center},
        "Mes": {"align": align_center},
        "Comprobante": {"align": align_left},
        "TipoComprobante": {"align": align_center},
        "PtoVenta": {"align": align_center},
        "NroComprobante": {"align": align_center},
        "CodigoVendedor": {"align": align_center},
        "Tienda": {"align": align_center},
        "CantItems": {"align": align_right, "format": "#,##0"},
        "Unidades": {"align": align_right, "format": "#,##0"},
        "MontoNeto": {"align": align_right, "format": "$#,##0.00"}
    }
    aplicar_estilos_tabla(ws1, 2, df_comp, font_body, border_thin, fill_zebra, formats1)
    autoajustar_columnas(ws1)
    ws1.freeze_panes = "A2"

    # ----------------------------------------------------
    # HOJA 2: Resumen_Mensual
    # ----------------------------------------------------
    ws2 = wb.create_sheet(title="Resumen_Mensual")
    ws2.views.sheetView[0].showGridLines = True
    
    headers2 = list(df_resumen.columns)
    ws2.append(headers2)
    ws2.row_dimensions[1].height = 28
    for c_idx in range(1, len(headers2) + 1):
        cell = ws2.cell(row=1, column=c_idx)
        cell.font = font_header
        cell.fill = fill_header_teal
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_thin
        
    formats2 = {
        "Periodo": {"align": align_center},
        "Anio": {"align": align_center},
        "Mes": {"align": align_center},
        "Tienda": {"align": align_center},
        "CantFacturas": {"align": align_right, "format": "#,##0"},
        "MontoNeto": {"align": align_right, "format": "$#,##0.00"},
        "Unidades": {"align": align_right, "format": "#,##0"},
        "TicketPromedio": {"align": align_right, "format": "$#,##0.00"}
    }
    aplicar_estilos_tabla(ws2, 2, df_resumen, font_body, border_thin, fill_zebra, formats2)
    autoajustar_columnas(ws2)
    ws2.freeze_panes = "A2"

    # ----------------------------------------------------
    # HOJA 3: Matriz_Mensual (Pivote Comparativo)
    # ----------------------------------------------------
    ws3 = wb.create_sheet(title="Matriz_Mensual")
    ws3.views.sheetView[0].showGridLines = True
    
    # Encabezados agrupados multinivel
    ws3.cell(row=1, column=1, value="Período").font = font_header
    ws3.cell(row=1, column=1).fill = fill_header_slate
    ws3.cell(row=1, column=1).alignment = align_center
    ws3.cell(row=1, column=1).border = border_thin
    ws3.merge_cells("A1:A2")
    
    if tiendas_matriz is None:
        tiendas_matriz = cfg_analytics.get_codigos_tiendas(solo_habilitadas=True)

    col_pos = 2
    grupos = [
        (f"{cfg_analytics.obtener_nombre_tienda(cod)} ({cod})", 3, paleta_grupos[idx % len(paleta_grupos)])
        for idx, cod in enumerate(tiendas_matriz)
    ] + [("TOTAL E-COMMERCE", 3, fill_header_slate)]

    cols_facturas = set()
    cols_ticket = set()
    for tit_grupo, span, fill_g in grupos:
        c_fin = col_pos + span - 1
        cols_facturas.add(col_pos)
        cols_ticket.add(col_pos + 2)
        ws3.cell(row=1, column=col_pos, value=tit_grupo).font = font_header
        ws3.cell(row=1, column=col_pos).fill = fill_g
        ws3.cell(row=1, column=col_pos).alignment = align_center
        ws3.merge_cells(start_row=1, start_column=col_pos, end_row=1, end_column=c_fin)
        
        subheaders = ["Facturas", "Monto Neto ($)", "Ticket Prom. ($)"]
        for s_idx, sh_text in enumerate(subheaders):
            c_curr = col_pos + s_idx
            cell_sub = ws3.cell(row=2, column=c_curr, value=sh_text)
            cell_sub.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell_sub.fill = fill_g
            cell_sub.alignment = align_center
            cell_sub.border = border_thin
        col_pos += span

    total_cols_ws3 = col_pos - 1
        
    ws3.row_dimensions[1].height = 24
    ws3.row_dimensions[2].height = 22
    
    # Escribir filas de la matriz
    start_r = 3
    for r_idx, row_vals in enumerate(df_matriz.itertuples(index=False), start=start_r):
        ws3.row_dimensions[r_idx].height = 19
        use_zebra = (r_idx % 2 == 0)
        
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws3.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_body
            cell.border = border_thin
            if use_zebra:
                cell.fill = fill_zebra
                
            if c_idx == 1:
                cell.alignment = align_center
            elif c_idx in cols_facturas:
                cell.alignment = align_right
                cell.number_format = "#,##0"
            else:
                cell.alignment = align_right
                cell.number_format = "$#,##0.00"
                
    # Fila de totales acumulados
    tot_row_idx = start_r + len(df_matriz)
    ws3.row_dimensions[tot_row_idx].height = 22
    cell_tot_lbl = ws3.cell(row=tot_row_idx, column=1, value="TOTAL GENERAL")
    cell_tot_lbl.font = font_bold
    cell_tot_lbl.alignment = align_center
    cell_tot_lbl.fill = fill_total
    cell_tot_lbl.border = border_total
    
    for c_idx in range(2, total_cols_ws3 + 1):
        cell_t = ws3.cell(row=tot_row_idx, column=c_idx)
        cell_t.font = font_bold
        cell_t.fill = fill_total
        cell_t.border = border_total
        col_let = get_column_letter(c_idx)
        
        if c_idx in cols_ticket:
            # Formula = MontoNeto / CantFacturas
            col_monto = get_column_letter(c_idx - 1)
            col_fact = get_column_letter(c_idx - 2)
            cell_t.value = f"=IF({col_fact}{tot_row_idx}>0, {col_monto}{tot_row_idx}/{col_fact}{tot_row_idx}, 0)"
            cell_t.number_format = "$#,##0.00"
            cell_t.alignment = align_right
        elif c_idx in cols_facturas:
            # Suma de facturas
            cell_t.value = f"=SUM({col_let}{start_r}:{col_let}{tot_row_idx-1})"
            cell_t.number_format = "#,##0"
            cell_t.alignment = align_right
        else:
            # Suma de montos
            cell_t.value = f"=SUM({col_let}{start_r}:{col_let}{tot_row_idx-1})"
            cell_t.number_format = "$#,##0.00"
            cell_t.alignment = align_right

    autoajustar_columnas(ws3, max_cols=total_cols_ws3)
    ws3.freeze_panes = "B3"

    path_salida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path_salida)


def unificar_ingresos_por_comprobante(
    periodo_desde: str = None,
    periodo_hasta: str = None,
    path_origen: str = None,
    path_salida: str = None
) -> tuple:
    """
    Función principal que procesa el archivo intermedio de productos y genera
    la base consolidada a nivel de comprobante.
    """
    # 1. Determinar ruta de origen (búsqueda automática por período o archivo más reciente)
    dir_intermedio = get_path("analytics_ecommerce", "_cache/ecommerce")
    p_in = None
    
    if path_origen:
        p_in = Path(path_origen)
    else:
        # Si se indicaron ambos períodos, intentar buscar el archivo con ese tag
        if periodo_desde and periodo_hasta:
            tag_busq = f"{periodo_a_aa_mm(periodo_desde)}-{periodo_a_aa_mm(periodo_hasta)}"
            cand_csv = dir_intermedio / f"{tag_busq}-Ingresos_productos.csv"
            cand_xlsx = dir_intermedio / f"{tag_busq}-Ingresos_productos.xlsx"
            if cand_csv.exists():
                p_in = cand_csv
            elif cand_xlsx.exists():
                p_in = cand_xlsx
                
        # Si no se encontró por tag exacto, buscar cualquier *-Ingresos_productos
        if not p_in or not p_in.exists():
            cands_csv = sorted(dir_intermedio.glob("*-Ingresos_productos.csv"))
            cands_xlsx = sorted(dir_intermedio.glob("*-Ingresos_productos.xlsx"))
            if cands_csv:
                p_in = cands_csv[-1]
            elif cands_xlsx:
                p_in = cands_xlsx[-1]
            else:
                # Fallback a nombre legacy
                leg_csv = dir_intermedio / "Ingresos_Ecommerce_Por_Productos.csv"
                leg_xlsx = dir_intermedio / "Ingresos_Ecommerce_Por_Productos.xlsx"
                p_in = leg_csv if leg_csv.exists() else leg_xlsx
                
    if not p_in or not p_in.exists():
        raise FileNotFoundError(
            f"No se encontró ningún archivo de entrada '*-Ingresos_productos' en {dir_intermedio}. "
            "Asegúrese de haber ejecutado previamente 'preparar_ingresos_ecommerce_por_productos.py'."
        )

    print("=" * 70)
    print("   UNIFICADOR DE INGRESOS E-COMMERCE POR COMPROBANTE")
    print("=" * 70)
    print(f"Archivo de Origen : {p_in}")
    
    # 3. Cargar datos
    if p_in.suffix.lower() == ".csv":
        df_raw = pd.read_csv(p_in, sep=";", encoding="utf-8-sig")
    else:
        df_raw = pd.read_excel(p_in)
        
    print(f"Total líneas de productos leídas: {len(df_raw):,}")
    
    # 4. Filtrar por período si fue especificado
    if periodo_desde or periodo_hasta:
        norm_desde = normalizar_periodo(periodo_desde) if periodo_desde else "2000-01"
        norm_hasta = normalizar_periodo(periodo_hasta) if periodo_hasta else "2099-12"
        df_raw = df_raw[(df_raw["Periodo"] >= norm_desde) & (df_raw["Periodo"] <= norm_hasta)].copy()
        print(f"Líneas filtradas por período [{norm_desde} a {norm_hasta}]: {len(df_raw):,}")
        
    if df_raw.empty:
        print("[AVISO] No hay registros para procesar con los filtros indicados.")
        return pd.DataFrame(), pd.DataFrame()
        
    # 5. Agrupación por Comprobante Único
    df_comp = df_raw.groupby("Comprobante").agg(
        Fecha=("Fecha", "first"),
        Periodo=("Periodo", "first"),
        Anio=("Anio", "first"),
        Mes=("Mes", "first"),
        TipoComprobante=("TipoComprobante", "first"),
        PtoVenta=("PtoVenta", "first"),
        NroComprobante=("NroComprobante", "first"),
        CodigoVendedor=("CodigoVendedor", "first"),
        Tienda=("Tienda", "first"),
        CantItems=("CodigoProducto", "count"),
        Unidades=("Unidades", "sum"),
        MontoNeto=("Total", "sum")
    ).reset_index()

    # Ordenar cronológicamente y por número correlativo
    df_comp.sort_values(
        by=["Fecha", "PtoVenta", "NroComprobante"],
        inplace=True
    )
    
    # Reordenar columnas para visualización clara
    cols_comp = [
        "Fecha", "Periodo", "Anio", "Mes", "Comprobante",
        "TipoComprobante", "PtoVenta", "NroComprobante", "CodigoVendedor",
        "Tienda", "CantItems", "Unidades", "MontoNeto"
    ]
    df_comp = df_comp[cols_comp]

    # 6. Construir Resumen Mensual por Tienda
    df_resumen = df_comp.groupby(["Periodo", "Anio", "Mes", "Tienda"]).agg(
        CantFacturas=("Comprobante", "count"),
        MontoNeto=("MontoNeto", "sum"),
        Unidades=("Unidades", "sum")
    ).reset_index()
    
    df_resumen["TicketPromedio"] = df_resumen.apply(
        lambda r: round(r["MontoNeto"] / r["CantFacturas"], 2) if r["CantFacturas"] > 0 else 0.0,
        axis=1
    )
    df_resumen.sort_values(by=["Periodo", "Tienda"], inplace=True)

    # 7. Construir Matriz Mensual (Pivote dinámico entre Tiendas configuradas)
    piv_fact = df_resumen.pivot(index="Periodo", columns="Tienda", values="CantFacturas").fillna(0)
    piv_monto = df_resumen.pivot(index="Periodo", columns="Tienda", values="MontoNeto").fillna(0.0)

    tiendas_matriz = list(cfg_analytics.get_codigos_tiendas(solo_habilitadas=True))
    for t_obs in sorted(df_comp["Tienda"].dropna().astype(str).unique()):
        t_u = t_obs.strip().upper()
        if t_u and t_u not in tiendas_matriz:
            tiendas_matriz.append(t_u)

    filas_matriz = []
    for per in sorted(df_comp["Periodo"].unique()):
        fila = {"Periodo": per}
        f_tot = 0
        m_tot = 0.0
        for cod in tiendas_matriz:
            f_t = piv_fact.loc[per, cod] if cod in piv_fact.columns and per in piv_fact.index else 0
            m_t = piv_monto.loc[per, cod] if cod in piv_monto.columns and per in piv_monto.index else 0.0
            t_t = round(m_t / f_t, 2) if f_t > 0 else 0.0
            fila[f"{cod}_Facturas"] = int(f_t)
            fila[f"{cod}_MontoNeto"] = m_t
            fila[f"{cod}_TicketProm"] = t_t
            f_tot += int(f_t)
            m_tot += m_t

        t_tot = round(m_tot / f_tot, 2) if f_tot > 0 else 0.0
        fila["Total_Facturas"] = int(f_tot)
        fila["Total_MontoNeto"] = m_tot
        fila["Total_TicketProm"] = t_tot
        filas_matriz.append(fila)
    df_matriz = pd.DataFrame(filas_matriz)

    # 8. Determinar ruta de salida con tag de período AA_MM(desde)-AA_MM(hasta)-Ingresos_Unificados
    p_desde_real = df_comp["Periodo"].min()
    p_hasta_real = df_comp["Periodo"].max()
    tag_periodo = f"{periodo_a_aa_mm(p_desde_real)}-{periodo_a_aa_mm(p_hasta_real)}"

    if path_salida:
        p_out_xlsx = Path(path_salida)
    else:
        p_out_xlsx = dir_intermedio / f"{tag_periodo}-Ingresos_Unificados.xlsx"
    p_out_csv = p_out_xlsx.with_suffix(".csv")

    # Guardar archivos de salida
    print("\nGenerando archivos de salida...")
    construir_libro_excel(df_comp, df_resumen, df_matriz, p_out_xlsx, tiendas_matriz=tiendas_matriz)
    print(f"  [OK] Excel: {p_out_xlsx}")
    
    df_comp.to_csv(p_out_csv, index=False, sep=";", encoding="utf-8-sig")
    print(f"  [OK] CSV  : {p_out_csv}")

    # 9. Mostrar resumen ejecutivo en consola
    print("\n" + "=" * 70)
    print("   RESUMEN EJECUTIVO DE COMPROBANTES Y MONTOS INGRESADOS")
    print("=" * 70)
    tot_facturas = len(df_comp)
    tot_ingresado = df_comp["MontoNeto"].sum()
    tot_unidades = df_comp["Unidades"].sum()
    ticket_prom_global = tot_ingresado / tot_facturas if tot_facturas > 0 else 0
    
    print(f"Total comprobantes únicos : {tot_facturas:,}")
    print(f"Total monto neto ingresado: ${tot_ingresado:,.2f}")
    print(f"Total unidades netas      : {tot_unidades:,.0f}")
    print(f"Ticket promedio global    : ${ticket_prom_global:,.2f}")
    print("-" * 70)
    
    totales_tienda = df_comp.groupby("Tienda").agg(
        Facturas=("Comprobante", "count"),
        MontoNeto=("MontoNeto", "sum"),
        Unidades=("Unidades", "sum")
    ).reset_index()
    
    print("Distribución Consolidada por Tienda:")
    for _, r in totales_tienda.iterrows():
        pct_monto = (r["MontoNeto"] / tot_ingresado) * 100 if tot_ingresado != 0 else 0
        ticket_t = r["MontoNeto"] / r["Facturas"] if r["Facturas"] > 0 else 0
        print(f"  - {r['Tienda']:<4}: {r['Facturas']:>5} comp. | {r['Unidades']:>6.0f} un. | ${r['MontoNeto']:>13,.2f} ({pct_monto:>5.1f}%) | Ticket: ${ticket_t:>9,.2f}")
    print("=" * 70)

    return df_comp, df_resumen


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Unifica ingresos e-commerce por comprobante a partir de la base intermedia de productos."
    )
    parser.add_argument(
        "--desde",
        default=None,
        help="Período de inicio (MM/AAAA o AAAA-MM) opcional."
    )
    parser.add_argument(
        "--hasta",
        default=None,
        help="Período de fin (MM/AAAA o AAAA-MM) opcional."
    )
    parser.add_argument(
        "--origen",
        default=None,
        help="Ruta alternativa del archivo intermedio de productos (opcional)."
    )
    parser.add_argument(
        "--salida",
        default=None,
        help="Ruta alternativa de salida para el Excel de comprobantes (opcional)."
    )

    args = parser.parse_args()

    try:
        unificar_ingresos_por_comprobante(
            periodo_desde=args.desde,
            periodo_hasta=args.hasta,
            path_origen=args.origen,
            path_salida=args.salida
        )
    except Exception as e:
        print(f"\n[ERROR CRITICO] Falló la unificación por comprobante: {e}")
        sys.exit(1)
