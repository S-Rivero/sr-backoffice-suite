"""
procesar_ingresos_tiendas_cfinal.py
-----------------------------------
Procesa reportes de "Estadísticas de Productos por Comprobante" (ej. Consumidor Final)
y clasifica los ingresos por Tienda y por Mes.

Mapeo de Tiendas estándar (configurable vía `negocio*.json` / `core/config_negocio.py`):
  - Cada tienda declara sus códigos de vendedor en `analytics.vendedores` (con fallback por plataforma).
  - Otros / Sin Vendedor: Clasificados como "Vendedor <cod>" o "Sin Vendedor".

Genera un libro Excel con 3 hojas estructuradas y profesionales:
  1. 'Resumen Mensual por Tienda': Cuadros ejecutivos por mes y tienda (Ingresos, Unidades, Comprobantes, % Participación).
  2. 'Resumen Comprobantes': Consolidado único por comprobante (Fecha, Tipo, Nro, Tienda, Unidades, Total Factura).
  3. 'Detalle Normalizado': Base plana limpia con todas las líneas de productos y comprobantes.
"""

import os
import sys
import re
import argparse
from pathlib import Path
import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.analytics_ecommerce import cfg_analytics

PUNTOS_VENTA_PERMITIDOS = {6, 7}

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

def parsear_reporte_estadisticas(path_excel):
    """
    Lee el archivo Excel jerárquico y extrae todas las líneas de detalle aplanadas,
    filtrando exclusivamente los puntos de venta permitidos (Pto 6 y 7).
    """
    df_raw = pd.read_excel(path_excel, header=None)
    
    records = []
    current_prod_cod = ""
    current_prod_desc = ""
    
    for idx, row in df_raw.iterrows():
        val0 = str(row[0]).strip() if pd.notna(row[0]) else ""
        val1 = str(row[1]).strip() if pd.notna(row[1]) else ""
        
        # Detección de encabezado de producto
        if val0.startswith("Producto:"):
            prod_full = val0.replace("Producto:", "").strip()
            parts = prod_full.split(" ", 1)
            current_prod_cod = parts[0].strip()
            current_prod_desc = parts[1].strip() if len(parts) > 1 else ""
            continue
            
        # Ignorar encabezados de columnas o filas de subtotales o vacías
        if val0 == "Fecha" or "Totales producto" in val1 or "Totales producto" in val0:
            continue
            
        # Fila de detalle: Col 0 es fecha válida
        if pd.notna(row[0]) and pd.notna(row[1]):
            try:
                fecha_val = pd.to_datetime(row[0])
            except Exception:
                continue
                
            comp_str = str(row[1]).strip()
            
            # Extraer tipo de comprobante y punto de venta
            # Ej: FC 00001-00000123
            m_comp = re.match(r"^([A-Z]+)\s+(\d+)-(\d+)", comp_str)
            if m_comp:
                tipo_comp = m_comp.group(1)
                pto_vta = int(m_comp.group(2))
                nro_comp = int(m_comp.group(3))
            else:
                m_tipo = re.match(r"^([A-Z]+)\s+", comp_str)
                tipo_comp = m_tipo.group(1) if m_tipo else "OTRO"
                m_pv = re.search(r"(\d{4,5})-\d+", comp_str)
                pto_vta = int(m_pv.group(1)) if m_pv else None
                nro_comp = None

            # Filtrar exclusivamente Puntos de Venta 6 y 7
            if pto_vta not in PUNTOS_VENTA_PERMITIDOS:
                continue

            cliente_str = str(row[2]).strip() if pd.notna(row[2]) else "CONSUMIDOR FINAL"
            zona_str = str(row[3]).strip() if pd.notna(row[3]) else ""
            
            # Vendedor
            vend_val = row[5]
            vend_num = None
            if pd.notna(vend_val):
                try:
                    vend_num = int(float(vend_val))
                except Exception:
                    vend_num = None
                    
            mapa_tiendas = cfg_analytics.get_mapa_vendedores_nombre()
            tienda_nombre = mapa_tiendas.get(vend_num, f"Vendedor {vend_num}" if vend_num is not None else "Sin Vendedor")
            
            # Unidades, Precio Unitario y Total
            try:
                unidades = float(row[6]) if pd.notna(row[6]) else 0.0
            except Exception:
                unidades = 0.0
                
            try:
                precio_u = float(row[8]) if pd.notna(row[8]) else 0.0
            except Exception:
                precio_u = 0.0
                
            try:
                total_linea = float(row[9]) if pd.notna(row[9]) else (unidades * precio_u)
            except Exception:
                total_linea = 0.0
            
            records.append({
                "Fecha": fecha_val,
                "Periodo": fecha_val.strftime("%Y-%m"),
                "Año": fecha_val.year,
                "Mes": fecha_val.month,
                "MesNombre": f"{MESES_ES.get(fecha_val.month, '')} {fecha_val.year}",
                "CodigoProducto": current_prod_cod,
                "DescripcionProducto": current_prod_desc,
                "Comprobante": comp_str,
                "TipoComprobante": tipo_comp,
                "PtoVenta": pto_vta,
                "Cliente": cliente_str,
                "Zona": zona_str,
                "CodVendedor": vend_num if vend_num is not None else "",
                "Tienda": tienda_nombre,
                "Unidades": unidades,
                "PrecioUnitario": precio_u,
                "Total": total_linea
            })
            
    df_detalle = pd.DataFrame(records)
    return df_detalle


def aplicar_estilos_rango(ws, start_row, start_col, end_row, end_col, font=None, fill=None, border=None, alignment=None, number_format=None):
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            if font: cell.font = font
            if fill: cell.fill = fill
            if border: cell.border = border
            if alignment: cell.alignment = alignment
            if number_format: cell.number_format = number_format


def generar_excel_resumen(df_detalle, path_salida):
    """
    Genera el archivo Excel estilizado con resúmenes por tienda y por mes.
    """
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # ----------------------------------------------------
    # Definición de Paletas y Estilos
    # ----------------------------------------------------
    font_main_title = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
    font_section_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    font_tbl_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    font_row_bold = Font(name="Segoe UI", size=10, bold=True)
    font_row_regular = Font(name="Segoe UI", size=10)
    font_total_general = Font(name="Segoe UI", size=10, bold=True, color="1F4E79")
    
    fill_primary = PatternFill("solid", fgColor="1F4E79")       # Azul Marino Corporativo
    fill_section = PatternFill("solid", fgColor="2F5597")       # Azul Medio
    fill_tbl_header = PatternFill("solid", fgColor="41719C")     # Azul Encabezado
    fill_zebra = PatternFill("solid", fgColor="F2F5F9")          # Grisáceo/Azul muy tenue
    fill_total_row = PatternFill("solid", fgColor="D9E1F2")      # Resaltado Subtotal
    fill_grand_total = PatternFill("solid", fgColor="B4C6E7")    # Resaltado Total General
    
    thin_border_side = Side(style="thin", color="D9D9D9")
    border_cell = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    border_total = Border(
        left=thin_border_side, right=thin_border_side,
        top=Side(style="thin", color="1F4E79"),
        bottom=Side(style="double", color="1F4E79")
    )
    
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    # ----------------------------------------------------
    # HOJA 1: Resumen Mensual por Tienda
    # ----------------------------------------------------
    ws_res = wb.create_sheet(title="Resumen Mensual por Tienda")
    ws_res.views.sheetView[0].showGridLines = True
    
    # Título Principal
    ws_res.merge_cells("A1:G1")
    c_title = ws_res.cell(row=1, column=1, value="REPORTE DE INGRESOS POR TIENDA Y POR MES (CFINAL)")
    c_title.font = font_main_title
    c_title.fill = fill_primary
    c_title.alignment = align_center
    ws_res.row_dimensions[1].height = 32
    
    current_r = 3
    
    # Obtener períodos ordenados
    periodos = sorted(df_detalle["Periodo"].unique())
    
    for periodo in periodos:
        df_per = df_detalle[df_detalle["Periodo"] == periodo]
        mes_nombre = df_per["MesNombre"].iloc[0]
        
        # Banner del Mes
        ws_res.merge_cells(start_row=current_r, start_column=1, end_row=current_r, end_column=7)
        c_banner = ws_res.cell(row=current_r, column=1, value=f"PERÍODO: {mes_nombre.upper()}")
        c_banner.font = font_section_header
        c_banner.fill = fill_section
        c_banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_res.row_dimensions[current_r].height = 24
        current_r += 1
        
        # Encabezados de la tabla
        headers = ["Tienda / Canal", "Cód. Vendedor", "Cant. Comprobantes", "Facturas (FEB)", "Notas Créd. (NCEB)", "Unidades Netas", "Ingresos Totales ($)"]
        for col_idx, h in enumerate(headers, 1):
            cell = ws_res.cell(row=current_r, column=col_idx, value=h)
            cell.font = font_tbl_header
            cell.fill = fill_tbl_header
            cell.alignment = align_center
            cell.border = border_cell
        ws_res.row_dimensions[current_r].height = 22
        current_r += 1
        
        # Agrupar datos del mes por tienda
        tiendas_data = []
        for tienda, df_t in df_per.groupby("Tienda"):
            cod_v = df_t["CodVendedor"].iloc[0] if pd.notna(df_t["CodVendedor"].iloc[0]) and df_t["CodVendedor"].iloc[0] != "" else "-"
            comp_unicos = df_t["Comprobante"].nunique()
            feb_cnt = df_t[df_t["TipoComprobante"] == "FEB"]["Comprobante"].nunique()
            nceb_cnt = df_t[df_t["TipoComprobante"] == "NCEB"]["Comprobante"].nunique()
            unidades = df_t["Unidades"].sum()
            total_ing = df_t["Total"].sum()
            
            tiendas_data.append({
                "tienda": tienda,
                "cod_v": cod_v,
                "comp_unicos": comp_unicos,
                "feb_cnt": feb_cnt,
                "nceb_cnt": nceb_cnt,
                "unidades": unidades,
                "total": total_ing
            })
            
        # Ordenar según orden declarado en configuración de negocio y luego por total descendente
        orden_pref = {
            str(t.get("nombre", t.get("codigo", ""))).strip(): idx
            for idx, t in enumerate(cfg_analytics.get_tiendas_analytics(solo_habilitadas=False), start=1)
        }
        tiendas_data.sort(key=lambda x: (orden_pref.get(x["tienda"], 99), -x["total"]))
        
        row_start_month = current_r
        
        for i, t_row in enumerate(tiendas_data):
            fill_cur = fill_zebra if i % 2 == 1 else None
            
            c1 = ws_res.cell(row=current_r, column=1, value=t_row["tienda"])
            c1.alignment = align_left
            c2 = ws_res.cell(row=current_r, column=2, value=str(t_row["cod_v"]))
            c2.alignment = align_center
            c3 = ws_res.cell(row=current_r, column=3, value=t_row["comp_unicos"])
            c3.alignment = align_right; c3.number_format = "#,##0"
            c4 = ws_res.cell(row=current_r, column=4, value=t_row["feb_cnt"])
            c4.alignment = align_right; c4.number_format = "#,##0"
            c5 = ws_res.cell(row=current_r, column=5, value=t_row["nceb_cnt"])
            c5.alignment = align_right; c5.number_format = "#,##0"
            c6 = ws_res.cell(row=current_r, column=6, value=t_row["unidades"])
            c6.alignment = align_right; c6.number_format = "#,##0"
            c7 = ws_res.cell(row=current_r, column=7, value=t_row["total"])
            c7.alignment = align_right; c7.number_format = "$#,##0.00"
            
            for c_idx in range(1, 8):
                cell = ws_res.cell(row=current_r, column=c_idx)
                cell.font = font_row_regular
                cell.border = border_cell
                if fill_cur: cell.fill = fill_cur
                
            ws_res.row_dimensions[current_r].height = 19
            current_r += 1
            
        row_end_month = current_r - 1
        
        # Fila de Total del Mes con Fórmulas Excel
        c1 = ws_res.cell(row=current_r, column=1, value=f"TOTAL {mes_nombre.upper()}")
        c2 = ws_res.cell(row=current_r, column=2, value="")
        c3 = ws_res.cell(row=current_r, column=3, value=f"=SUM(C{row_start_month}:C{row_end_month})")
        c4 = ws_res.cell(row=current_r, column=4, value=f"=SUM(D{row_start_month}:D{row_end_month})")
        c5 = ws_res.cell(row=current_r, column=5, value=f"=SUM(E{row_start_month}:E{row_end_month})")
        c6 = ws_res.cell(row=current_r, column=6, value=f"=SUM(F{row_start_month}:F{row_end_month})")
        c7 = ws_res.cell(row=current_r, column=7, value=f"=SUM(G{row_start_month}:G{row_end_month})")
        
        c1.alignment = align_left
        c2.alignment = align_center
        c3.alignment = align_right; c3.number_format = "#,##0"
        c4.alignment = align_right; c4.number_format = "#,##0"
        c5.alignment = align_right; c5.number_format = "#,##0"
        c6.alignment = align_right; c6.number_format = "#,##0"
        c7.alignment = align_right; c7.number_format = "$#,##0.00"
        
        for c_idx in range(1, 8):
            cell = ws_res.cell(row=current_r, column=c_idx)
            cell.font = font_row_bold
            cell.fill = fill_total_row
            cell.border = border_total
            
        ws_res.row_dimensions[current_r].height = 22
        current_r += 3 # Espacio para el siguiente mes
        
    # Anchos de columna automáticos Hoja 1
    col_widths_res = [26, 16, 20, 18, 20, 18, 24]
    for i, w in enumerate(col_widths_res, 1):
        ws_res.column_dimensions[get_column_letter(i)].width = w

    # ----------------------------------------------------
    # HOJA 2: Resumen por Comprobante
    # ----------------------------------------------------
    ws_comp = wb.create_sheet(title="Resumen Comprobantes")
    ws_comp.views.sheetView[0].showGridLines = True
    
    # Agrupar a nivel Comprobante
    df_comp_unique = df_detalle.groupby(["Periodo", "MesNombre", "Fecha", "Comprobante", "TipoComprobante", "Tienda", "CodVendedor"]).agg(
        CantArticulos=("CodigoProducto", "count"),
        UnidadesTotales=("Unidades", "sum"),
        TotalComprobante=("Total", "sum")
    ).reset_index().sort_values(by=["Fecha", "Comprobante"])
    
    headers_comp = ["Fecha", "Comprobante", "Tipo", "Tienda / Canal", "Cód. Vendedor", "Líneas de Prod.", "Unidades", "Total Comprobante ($)"]
    for col_idx, h in enumerate(headers_comp, 1):
        cell = ws_comp.cell(row=1, column=col_idx, value=h)
        cell.font = font_tbl_header
        cell.fill = fill_primary
        cell.alignment = align_center
        cell.border = border_cell
    ws_comp.row_dimensions[1].height = 24
    
    for r_idx, (_, r_data) in enumerate(df_comp_unique.iterrows(), 2):
        fill_cur = fill_zebra if r_idx % 2 == 1 else None
        
        ws_comp.cell(row=r_idx, column=1, value=r_data["Fecha"].strftime("%d/%m/%Y")).alignment = align_center
        ws_comp.cell(row=r_idx, column=2, value=r_data["Comprobante"]).alignment = align_center
        ws_comp.cell(row=r_idx, column=3, value=r_data["TipoComprobante"]).alignment = align_center
        ws_comp.cell(row=r_idx, column=4, value=r_data["Tienda"]).alignment = align_left
        ws_comp.cell(row=r_idx, column=5, value=str(r_data["CodVendedor"])).alignment = align_center
        
        c6 = ws_comp.cell(row=r_idx, column=6, value=r_data["CantArticulos"])
        c6.alignment = align_right; c6.number_format = "#,##0"
        
        c7 = ws_comp.cell(row=r_idx, column=7, value=r_data["UnidadesTotales"])
        c7.alignment = align_right; c7.number_format = "#,##0"
        
        c8 = ws_comp.cell(row=r_idx, column=8, value=r_data["TotalComprobante"])
        c8.alignment = align_right; c8.number_format = "$#,##0.00"
        
        for c_idx in range(1, 9):
            cell = ws_comp.cell(row=r_idx, column=c_idx)
            cell.font = font_row_regular
            cell.border = border_cell
            if fill_cur: cell.fill = fill_cur
        ws_comp.row_dimensions[r_idx].height = 18
        
    col_widths_comp = [14, 24, 10, 22, 15, 16, 14, 22]
    for i, w in enumerate(col_widths_comp, 1):
        ws_comp.column_dimensions[get_column_letter(i)].width = w

    # ----------------------------------------------------
    # HOJA 3: Detalle Normalizado (Base Plana)
    # ----------------------------------------------------
    ws_det = wb.create_sheet(title="Detalle Normalizado")
    ws_det.views.sheetView[0].showGridLines = True
    
    headers_det = [
        "Fecha", "Período", "Comprobante", "Tipo", "Cód. Producto", "Descripción Producto",
        "Tienda / Canal", "Cód. Vendedor", "Cliente", "Zona", "Unidades", "Precio Unitario ($)", "Total ($)"
    ]
    for col_idx, h in enumerate(headers_det, 1):
        cell = ws_det.cell(row=1, column=col_idx, value=h)
        cell.font = font_tbl_header
        cell.fill = fill_primary
        cell.alignment = align_center
        cell.border = border_cell
    ws_det.row_dimensions[1].height = 24
    
    for r_idx, (_, r_data) in enumerate(df_detalle.iterrows(), 2):
        fill_cur = fill_zebra if r_idx % 2 == 1 else None
        
        ws_det.cell(row=r_idx, column=1, value=r_data["Fecha"].strftime("%d/%m/%Y")).alignment = align_center
        ws_det.cell(row=r_idx, column=2, value=r_data["Periodo"]).alignment = align_center
        ws_det.cell(row=r_idx, column=3, value=r_data["Comprobante"]).alignment = align_center
        ws_det.cell(row=r_idx, column=4, value=r_data["TipoComprobante"]).alignment = align_center
        ws_det.cell(row=r_idx, column=5, value=r_data["CodigoProducto"]).alignment = align_left
        ws_det.cell(row=r_idx, column=6, value=r_data["DescripcionProducto"]).alignment = align_left
        ws_det.cell(row=r_idx, column=7, value=r_data["Tienda"]).alignment = align_left
        ws_det.cell(row=r_idx, column=8, value=str(r_data["CodVendedor"])).alignment = align_center
        ws_det.cell(row=r_idx, column=9, value=r_data["Cliente"]).alignment = align_left
        ws_det.cell(row=r_idx, column=10, value=r_data["Zona"]).alignment = align_center
        
        c11 = ws_det.cell(row=r_idx, column=11, value=r_data["Unidades"])
        c11.alignment = align_right; c11.number_format = "#,##0"
        
        c12 = ws_det.cell(row=r_idx, column=12, value=r_data["PrecioUnitario"])
        c12.alignment = align_right; c12.number_format = "$#,##0.00"
        
        c13 = ws_det.cell(row=r_idx, column=13, value=r_data["Total"])
        c13.alignment = align_right; c13.number_format = "$#,##0.00"
        
        for c_idx in range(1, 14):
            cell = ws_det.cell(row=r_idx, column=c_idx)
            cell.font = font_row_regular
            cell.border = border_cell
            if fill_cur: cell.fill = fill_cur
        ws_det.row_dimensions[r_idx].height = 18
        
    col_widths_det = [14, 12, 22, 10, 18, 35, 20, 14, 20, 12, 12, 18, 18]
    for i, w in enumerate(col_widths_det, 1):
        ws_det.column_dimensions[get_column_letter(i)].width = w

    # Guardar
    os.makedirs(os.path.dirname(os.path.abspath(path_salida)), exist_ok=True)
    wb.save(path_salida)
    print(f"\n[OK] Archivo generado exitosamente en:\n  -> {path_salida}")


def ejecutar_clasificacion(path_entrada, path_salida=None):
    if not os.path.exists(path_entrada):
        print(f"[ERROR] No se encontro el archivo de entrada: {path_entrada}")
        return False
        
    if not path_salida:
        dir_padre = os.path.dirname(os.path.abspath(path_entrada))
        base_name = os.path.basename(path_entrada)
        nombre_sin_ext, ext = os.path.splitext(base_name)
        path_salida = os.path.join(dir_padre, f"{nombre_sin_ext} - Ingresos_por_Tienda{ext}")
        
    print("=" * 65)
    print("   CLASIFICADOR DE INGRESOS POR TIENDA Y POR MES")
    print("=" * 65)
    print(f"Archivo Entrada: {path_entrada}")
    
    print("\n1. Extrayendo y estructurando lineas de detalle...")
    df_detalle = parsear_reporte_estadisticas(path_entrada)
    print(f"   -> Total lineas de detalle extraidas: {len(df_detalle)}")
    print(f"   -> Total comprobantes unicos: {df_detalle['Comprobante'].nunique()}")
    print(f"   -> Unidades netas totales: {df_detalle['Unidades'].sum():,.0f}")
    print(f"   -> Facturacion neta total: ${df_detalle['Total'].sum():,.2f}")
    
    print("\n2. Resumen preliminar por Periodo y Tienda:")
    resumen_preview = df_detalle.groupby(["Periodo", "Tienda"]).agg(
        Comprobantes=("Comprobante", "nunique"),
        Unidades=("Unidades", "sum"),
        Total_Ingresos=("Total", "sum")
    )
    for (per, t), row in resumen_preview.iterrows():
        print(f"   * [{per}] {t:<20}: {row['Comprobantes']:>3} comp. | {row['Unidades']:>4.0f} un. | ${row['Total_Ingresos']:>12,.2f}")
        
    print("\n3. Generando libro Excel formateado...")
    generar_excel_resumen(df_detalle, path_salida)
    return True


if __name__ == "__main__":
    from sr_backoffice.core.paths import get_path

    dir_cfinal = get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf")
    default_archivo = str(dir_cfinal / "31_07_26-31_08_26.xlsx")

    parser = argparse.ArgumentParser(description="Clasifica ingresos por tienda y por mes desde estadisticas de productos.")
    parser.add_argument("archivo", nargs="?", default=default_archivo, help="Ruta al archivo Excel de entrada")
    parser.add_argument("--salida", default=None, help="Ruta del archivo de salida (opcional)")
    
    args = parser.parse_args()
    ejecutar_clasificacion(args.archivo, args.salida)
