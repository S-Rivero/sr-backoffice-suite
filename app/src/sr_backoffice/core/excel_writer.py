import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Paleta de colores estándar corporativa
COLOR_NAVY = "1F4E79"
COLOR_LIGHT_BLUE = "D9E1F2"
COLOR_LIGHT_GRAY = "F2F2F2"
COLOR_MATCH_GREEN = "E2EFDA"
COLOR_PENDING_YELLOW = "FFF2CC"
COLOR_ALERT_RED = "FCE4D6"

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_BOLD = Font(name="Calibri", size=11, bold=True)
FONT_NORMAL = Font(name="Calibri", size=11)

FILL_HEADER = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=COLOR_LIGHT_BLUE, end_color=COLOR_LIGHT_BLUE, fill_type="solid")
FILL_MATCH = PatternFill(start_color=COLOR_MATCH_GREEN, end_color=COLOR_MATCH_GREEN, fill_type="solid")
FILL_PENDING = PatternFill(start_color=COLOR_PENDING_YELLOW, end_color=COLOR_PENDING_YELLOW, fill_type="solid")
FILL_ALERT = PatternFill(start_color=COLOR_ALERT_RED, end_color=COLOR_ALERT_RED, fill_type="solid")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

BORDER_THIN_BOTTOM = Border(bottom=Side(style="thin", color="D9D9D9"))
BORDER_TOTAL = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))

def autoajustar_columnas(ws, min_width=12, max_width=50):
    """Autoajusta el ancho de todas las columnas de una hoja de trabajo de openpyxl."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if cell.number_format and ('$' in cell.number_format or '%' in cell.number_format):
                val_str += '    '
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, min_width), max_width)

def aplicar_estilo_cabecera(ws, row_idx=1):
    """Aplica formato visual estándar a la fila de cabecera."""
    for cell in ws[row_idx]:
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER

def formatear_columna_moneda(ws, col_letter, num_format='"$"#,##0.00;[Red]("$"#,##0.00);"-"'):
    """Aplica formato de moneda a una columna completa exceptuando la cabecera."""
    for row in range(2, ws.max_row + 1):
        cell = ws[f"{col_letter}{row}"]
        if isinstance(cell.value, (int, float)):
            cell.number_format = num_format
            cell.alignment = ALIGN_RIGHT
