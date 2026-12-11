import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.core.config_negocio import get_tiendas

def aplicar_estilos_hoja_resumen_ejecutivo(ws):
    """
    Aplica diseño limpio y autoajusta columnas en la hoja inicial 'Resumen'.
    """
    fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    font_header = Font(name="Calibri", size=20, bold=True, color="1F4E78")
    
    font_label = Font(name="Calibri", size=16, bold=True, color="2C3E50")
    font_body = Font(name="Calibri", size=16, color="000000")

    fill_total_col = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")
    font_total_col = Font(name="Calibri", size=19, bold=True, color="1F4E78")

    font_title = Font(name="Calibri", size=21, bold=True, color="1F4E78")

    thin_border = Side(border_style="thin", color="D9D9D9")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    max_row = ws.max_row
    max_col = ws.max_column

    spacing_cols = [2, 4]
    headers_clave = ["Total", "Total General"]
    try:
        from sr_backoffice.core.config_negocio import get_tiendas

        headers_clave.extend(
            str(t["nombre"]) for t in get_tiendas(solo_habilitadas=False) if t.get("nombre")
        )
    except Exception:
        headers_clave.extend(["Mercado Libre", "Tienda Nube"])

    for row_idx in range(1, max_row + 1):
        cell_val = str(ws.cell(row=row_idx, column=1).value or '')

        if row_idx == 1:
            cell = ws.cell(row=1, column=1)
            cell.font = font_title
            cell.alignment = align_left
            continue

        is_header = False
        row_vals = [str(ws.cell(row=row_idx, column=c).value or '') for c in range(1, max_col + 1)]
        if any(h in row_vals for h in headers_clave):
            is_header = True

        for col_idx in range(1, max_col + 1):
            if col_idx in spacing_cols:
                continue

            cell = ws.cell(row=row_idx, column=col_idx)

            if is_header:
                cell.fill = fill_header
                cell.font = font_header
                cell.alignment = align_center
            elif cell_val != "":
                cell.border = border_cell
                if col_idx == 1:
                    cell.font = font_label
                    cell.alignment = align_left
                else:
                    if col_idx == 3: # Total en Col 3
                        cell.fill = fill_total_col
                        cell.font = font_total_col
                    else:
                        cell.font = font_body

                    cell.alignment = align_right

                    if "Cantidad" in cell_val:
                        cell.number_format = "#,##0"
                    elif "%" in cell_val or "Peso" in cell_val:
                        cell.number_format = "0.0%"
                    elif "Importe" in cell_val or "Contribucion" in cell_val or "Costo" in cell_val or "Gastos" in cell_val:
                        cell.number_format = "$#,##0.00"

    # Autoajuste de columnas ignorando el titulo general de la fila 1
    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        if col_idx in spacing_cols:
            ws.column_dimensions[col_letter].width = 3
        else:
            max_len = 0
            for row in range(2, max_row + 1): # Desde fila 2
                val_str = str(ws.cell(row=row, column=col_idx).value or '')
                if "$" in val_str:
                    val_str += '   '
                max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = max(max_len + 3, 14)

def aplicar_estilos_hoja_resumen_mensual(ws, spacing_cols=None):
    """
    Aplica diseño limpio y autoajusta columnas en la hoja 'Resumen Mensual'.
    El bloque de Resumen Total (TOTAL PERIODO, incluye Total General y Tiendas) lleva fuentes +3 pt más grandes.
    Los bloques de los meses mantienen el tamaño anterior (size 11/12).
    """
    if spacing_cols is None:
        spacing_cols = [2]

    fill_top_h = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_sub_h = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_total_col = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")

    # Fuentes Bloque Resumen Total (+3 pt)
    font_top_h_total = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    font_sub_h_total = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    font_label_total = Font(name="Calibri", size=14, bold=True, color="2C3E50")
    font_total_col_total = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    font_body_total = Font(name="Calibri", size=14, color="000000")

    # Fuentes Bloques Mensuales (Tamaño anterior)
    font_top_h_month = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_sub_h_month = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_total_col_month = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_body_month = Font(name="Calibri", size=11, color="000000")

    thin_border = Side(border_style="thin", color="D9D9D9")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    max_row = ws.max_row
    max_col = ws.max_column

    # El bloque Total Periodo va desde col 3 hasta la columna previa al primer espaciado > 2
    month_spacings = [c for c in spacing_cols if c > 2]
    first_month_spacing = month_spacings[0] if month_spacings else (max_col + 1)

    # Fila 1: Encabezados superiores de bloques (TOTAL PERIODO / Meses)
    for col_idx in range(1, max_col + 1):
        if col_idx in spacing_cols:
            continue
        cell = ws.cell(row=1, column=col_idx)
        if cell.value:
            cell.fill = fill_top_h
            if col_idx < first_month_spacing:
                cell.font = font_top_h_total
            else:
                cell.font = font_top_h_month
            cell.alignment = align_center

    # Fila 2: Sub-encabezados (Métrica, Total General y Tiendas configuradas)
    for col_idx in range(1, max_col + 1):
        if col_idx in spacing_cols:
            continue
        cell = ws.cell(row=2, column=col_idx)
        cell.fill = fill_sub_h
        if col_idx < first_month_spacing:
            cell.font = font_sub_h_total
        else:
            cell.font = font_sub_h_month
        cell.alignment = align_center if col_idx > 1 else align_left

    # Filas 3 en adelante (Cuerpo de datos)
    for row_idx in range(3, max_row + 1):
        cell_val = str(ws.cell(row=row_idx, column=1).value or '')
        if not cell_val:
            continue

        for col_idx in range(1, max_col + 1):
            if col_idx in spacing_cols:
                continue

            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border_cell

            if col_idx == 1:
                cell.font = font_label_total
                cell.alignment = align_left
            else:
                es_total_block = (col_idx < first_month_spacing)
                sub_header = str(ws.cell(row=2, column=col_idx).value or '')
                if sub_header in ['Total General', 'Total']:
                    cell.fill = fill_total_col
                    cell.font = font_total_col_total if es_total_block else font_total_col_month
                else:
                    cell.font = font_body_total if es_total_block else font_body_month

                cell.alignment = align_right

                if "Cantidad" in cell_val:
                    cell.number_format = "#,##0"
                elif "%" in cell_val or "Peso" in cell_val:
                    cell.number_format = "0.0%"
                elif any(k in cell_val for k in ["Importe", "Contribucion", "Costo", "Gastos"]):
                    cell.number_format = "$#,##0.00"

    # Autoajuste de columnas
    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        if col_idx in spacing_cols:
            ws.column_dimensions[col_letter].width = 3
        else:
            max_len = 0
            for row in range(2, max_row + 1):
                val_str = str(ws.cell(row=row, column=col_idx).value or '')
                if "$" in val_str:
                    val_str += '   '
                max_len = max(max_len, len(val_str))
            
            if col_idx == 1:
                ws.column_dimensions[col_letter].width = max(max_len + 4, 34)
            elif col_idx < first_month_spacing:
                ws.column_dimensions[col_letter].width = max(max_len + 4, 16)
            else:
                ws.column_dimensions[col_letter].width = max(max_len + 3, 14)

def aplicar_estilos_hoja_resumen(ws):
    """
    Aplica estilos para la hoja Lista de Costos.
    """
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    font_header = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10)
    font_total = Font(name="Calibri", size=14, bold=True)
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    thin_border = Side(border_style="thin", color="D9D9D9")
    double_bottom = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    border_total = Border(top=top_thin, bottom=double_bottom, left=thin_border, right=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    max_row = ws.max_row
    max_col = ws.max_column

    for row_idx in range(1, max_row + 1):
        cell_val = str(ws.cell(row=row_idx, column=1).value or '')
        is_total_row = "TOTAL" in cell_val.upper()
        is_header = (row_idx == 1)

        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            header_name = str(ws.cell(row=1, column=col_idx).value or '')

            if is_header:
                cell.fill = fill_header
                cell.font = font_header
                cell.alignment = align_center
            elif is_total_row:
                cell.font = font_total
                cell.fill = fill_total
                cell.border = border_total
            else:
                cell.font = font_body
                cell.border = border_cell

            if not is_header:
                if col_idx == 1 and not is_total_row:
                    cell.alignment = align_center if "Id" in header_name else align_left
                elif col_idx == 2 and ("Nombre" in header_name or "Producto" in header_name):
                    cell.alignment = align_left
                elif "%" in header_name:
                    cell.alignment = align_right
                    cell.number_format = "0.0%"
                elif "Cantidad" in header_name:
                    cell.alignment = align_right
                    cell.number_format = "#,##0"
                elif any(k in header_name for k in ["Importe", "Precio", "Costo", "ContMarginal"]):
                    cell.alignment = align_right
                    cell.number_format = "$#,##0.00"

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if cell.number_format and '$' in cell.number_format:
                val_str += '   '
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

def aplicar_estilos_hoja_resumen_mensual_vertical(ws, num_tiendas, total_bloques):
    """
    Aplica diseño y autoajuste cuando el Resumen Mensual tiene más de 2 meses y se
    despliega de forma vertical (TOTAL PERIODO arriba, 2 filas vacías, y cada mes abajo).
    """
    fill_top_h = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_sub_h = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_total_col = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")

    font_top_h_total = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    font_sub_h_total = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    font_label_total = Font(name="Calibri", size=14, bold=True, color="2C3E50")
    font_total_col_total = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    font_body_total = Font(name="Calibri", size=14, color="000000")

    font_top_h_month = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_sub_h_month = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_label_month = Font(name="Calibri", size=11, bold=True, color="2C3E50")
    font_total_col_month = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_body_month = Font(name="Calibri", size=11, color="000000")

    thin_border = Side(border_style="thin", color="D9D9D9")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    for b in range(total_bloques):
        start_row = 1 + b * 20
        es_total = (b == 0)

        # 1. Super-encabezado
        cell_super = ws.cell(row=start_row, column=3)
        cell_super.fill = fill_top_h
        cell_super.font = font_top_h_total if es_total else font_top_h_month
        cell_super.alignment = align_center

        for c in range(4, 4 + num_tiendas):
            c_cell = ws.cell(row=start_row, column=c)
            c_cell.fill = fill_top_h

        # 2. Sub-encabezados (Fila start_row + 1)
        sub_row = start_row + 1
        ws.cell(row=sub_row, column=1).fill = fill_sub_h
        ws.cell(row=sub_row, column=1).font = font_sub_h_total if es_total else font_sub_h_month
        ws.cell(row=sub_row, column=1).alignment = align_left

        for c in range(3, 4 + num_tiendas):
            cell_h = ws.cell(row=sub_row, column=c)
            cell_h.fill = fill_sub_h
            cell_h.font = font_sub_h_total if es_total else font_sub_h_month
            cell_h.alignment = align_center

        # 3. Filas de métricas (16 filas de datos y separadores)
        for r_offset in range(2, 18):
            curr_r = start_row + r_offset
            label = str(ws.cell(row=curr_r, column=1).value or '')
            if not label:
                continue

            cell_lbl = ws.cell(row=curr_r, column=1)
            cell_lbl.font = font_label_total if es_total else font_label_month
            cell_lbl.alignment = align_left
            cell_lbl.border = border_cell

            # Total General (Columna 3)
            cell_tot = ws.cell(row=curr_r, column=3)
            cell_tot.fill = fill_total_col
            cell_tot.font = font_total_col_total if es_total else font_total_col_month
            cell_tot.alignment = align_right
            cell_tot.border = border_cell

            # Formatos de número
            if "Cantidad" in label:
                num_fmt = "#,##0"
            elif "%" in label or "Peso" in label:
                num_fmt = "0.0%"
            else:
                num_fmt = "$#,##0.00"

            cell_tot.number_format = num_fmt

            # Tiendas individuales (Columnas 4 en adelante)
            for c in range(4, 4 + num_tiendas):
                cell_t = ws.cell(row=curr_r, column=c)
                cell_t.font = font_body_total if es_total else font_body_month
                cell_t.alignment = align_right
                cell_t.border = border_cell
                cell_t.number_format = num_fmt

    # Anchos de columna
    ws.column_dimensions['A'].width = 34
    ws.column_dimensions['B'].width = 3
    ws.column_dimensions['C'].width = 18
    for c in range(4, 4 + num_tiendas):
        col_letter = get_column_letter(c)
        ws.column_dimensions[col_letter].width = 16

def aplicar_estilos_hoja_dashboard(ws):
    """
    Aplica dimensiones, estilos y configuración de página para la hoja '📊 Dashboard y Gráficos'.
    Esquema simétrico de 11 columnas (Cols A..K) para las tablas de portada:
      - Col A: Mes / Promedio Período (width 18)
      - Col B: Total General $ (width 18)
      - Col C: Total General % (width 14)
      - Col D: [1] ML $ (width 18)
      - Col E: [1] ML % (width 14)
      - Col F: [2] DS $ (width 18)
      - Col G: [2] DS % (width 14)
      - Col H: [3] TN $ (width 18)
      - Col I: [3] TN % (width 14)
      - Col J: [4] DT $ (width 18)
      - Col K: [4] DT % (width 14)
      - Col L: Separador (width 4)
      - Cols M..X: Panel lateral para Gráficos Evolutivos (width 4)
    Incluye configuración de impresión A4 Landscape ajustada a 1 página de ancho para evitar roturas.
    """
    ws.views.sheetView[0].showGridLines = True

    # Cuadrícula canónica de 11 columnas (Cols A..K)
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 14
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 18
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 18
    ws.column_dimensions['K'].width = 14

    # Separador (Col L)
    ws.column_dimensions['L'].width = 4

    # Panel lateral de gráficos (Cols M..X)
    for c in ['M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X']:
        ws.column_dimensions[c].width = 4

    # Configuración de página para impresión segura (no rompe el Excel al imprimir)
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5


def aplicar_estilos_hoja_graficos_impresion(ws):
    """
    Aplica dimensiones, estilos limpios y configuración de página A4 Landscape
    para la hoja ejecutiva '🖨️ Gráficos para Impresión'.
    Diseñada específicamente para exportación a PDF y 1-click print sin deformaciones ni tablas intermedias.
    """
    ws.views.sheetView[0].showGridLines = False

    # Margen izquierdo (Col A)
    ws.column_dimensions['A'].width = 3

    # Bloque Gráficos Columna 1 (Cols B..K)
    for c in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
        ws.column_dimensions[c].width = 12

    # Separador central (Col L)
    ws.column_dimensions['L'].width = 4

    # Bloque Gráficos Columna 2 (Cols M..V)
    for c in ['M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V']:
        ws.column_dimensions[c].width = 12

    # Margen derecho (Col W)
    ws.column_dimensions['W'].width = 3

    # Configuración de página A4 Landscape ajustado a 1 página de ancho
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5




