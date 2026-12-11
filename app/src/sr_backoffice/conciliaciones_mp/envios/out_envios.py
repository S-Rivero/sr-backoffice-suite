import os
import sys
import re
import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def _nombre_erp() -> str:
    return str(get_erp_config().get("nombre", "ERP")).strip() or "ERP"

# Paleta corporativa unificada
COLOR_NAVY = "1F497D"
COLOR_ICE_BLUE = "D9E1F2"
COLOR_SUBTOTAL = "E9EDF4"

FONT_TITLE = Font(bold=True, size=13, color=COLOR_NAVY, name="Calibri")
FONT_SUBTITLE = Font(italic=True, size=10, color="595959", name="Calibri")
FONT_SEC_TITLE = Font(bold=True, size=11, color=COLOR_NAVY, name="Calibri")
FONT_HEADER = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
FONT_DATA = Font(name="Calibri", size=10)
FONT_BOLD = Font(bold=True, name="Calibri", size=10)
FONT_TOTAL = Font(bold=True, size=10, color=COLOR_NAVY, name="Calibri")

FILL_HEADER = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SUBTOTAL = PatternFill(start_color=COLOR_SUBTOTAL, end_color=COLOR_SUBTOTAL, fill_type="solid")
FILL_TOTAL = PatternFill(start_color=COLOR_ICE_BLUE, end_color=COLOR_ICE_BLUE, fill_type="solid")

BORDER_THIN = Border(
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'),
    bottom=Side(style='thin', color='D9D9D9')
)
BORDER_TOTAL = Border(
    top=Side(style='thin', color='1F497D'),
    bottom=Side(style='double', color='1F497D'),
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9')
)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

FMT_CURRENCY = '$#,##0.00;($#,##0.00);"-"'
FMT_PERCENT = '0.0%'
FMT_INTEGER = '#,##0'


def autoajustar_columnas_profesional(ws, min_width=13, max_width=25, ignore_rows_before=5):
    """
    Ajusta el ancho de columnas calculando la longitud del contenido de datos,
    ignorando títulos superiores y cabeceras de sección para evitar deformaciones
    en la Columna A u otras columnas.
    """
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row < ignore_rows_before:
                continue
            val_str = str(cell.value or '').strip()
            if not val_str or val_str in ('nan', 'None', 'NaN'):
                continue
            if re.match(r'^\d+\.\s+', val_str):
                continue
            if cell.number_format and ('$' in cell.number_format or '%' in cell.number_format):
                val_str += '    '
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, min_width), max_width)


def escribir_seccion_tabla(ws, titulo, df, headers, start_row, incluir_totales=True, col_totales_nombre='Total'):
    """
    Escribe una sección de tabla con cabecera corporativa, alineación específica
    por tipo de dato, formato numérico contable y fila de totales opcional.
    """
    if titulo:
        ws.cell(row=start_row, column=1, value=titulo).font = FONT_SEC_TITLE
        curr = start_row + 1
    else:
        curr = start_row

    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=curr, column=c_idx, value=h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_THIN
    ws.row_dimensions[curr].height = 20
    curr += 1

    if df is None or df.empty:
        ws.cell(row=curr, column=1, value="Sin registros").font = Font(italic=True, name="Calibri", size=10)
        ws.row_dimensions[curr].height = 18
        curr += 1
        return curr

    df_proj = df.reindex(columns=headers)
    cols_metadatos_centrados = {
        'Banco', 'Fecha Visa', 'Comprobante Visa', 'Comprobante',
        'Fecha Contable', 'Nro Factura', 'Diferencia Días',
        'Fecha MP', 'Operación MP', 'Plazo Cierre', 'Plazo Vto.',
        'Entidad / Canal', 'Fecha Débito', 'Comprobante / Cupón'
    }

    totales_col = {}
    for _, row in df_proj.iterrows():
        ws.row_dimensions[curr].height = 19
        for c_idx, val in enumerate(row, 1):
            cell_val = None if (val is None or pd.isna(val)) else val
            cell = ws.cell(row=curr, column=c_idx, value=cell_val)
            cell.font = FONT_DATA
            cell.border = BORDER_THIN

            header_name = headers[c_idx - 1]

            if any(k in header_name for k in ['Monto', 'Diferencia Monto', 'Total Fletes', 'Conciliado ($)', 'Pendiente ($)', 'Importe']):
                cell.number_format = FMT_CURRENCY
                cell.alignment = ALIGN_RIGHT
                if isinstance(cell_val, (int, float)):
                    totales_col[c_idx] = totales_col.get(c_idx, 0.0) + cell_val
            elif '%' in header_name:
                cell.number_format = FMT_PERCENT
                cell.alignment = ALIGN_RIGHT
            elif any(k in header_name for k in ['Cant', 'Días', 'Facturas']):
                cell.number_format = FMT_INTEGER
                cell.alignment = ALIGN_CENTER
                if isinstance(cell_val, (int, float)):
                    totales_col[c_idx] = totales_col.get(c_idx, 0) + int(cell_val)
            elif header_name in cols_metadatos_centrados or 'Fecha' in header_name or 'Comprobante' in header_name or 'Cupón' in header_name:
                cell.alignment = ALIGN_CENTER
            else:
                cell.alignment = ALIGN_LEFT
        curr += 1

    if incluir_totales and totales_col:
        ws.row_dimensions[curr].height = 20
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=curr, column=c_idx)
            cell.font = FONT_TOTAL
            cell.fill = FILL_SUBTOTAL
            cell.border = BORDER_TOTAL
            header_name = headers[c_idx - 1]

            if c_idx == 1:
                cell.value = col_totales_nombre
                cell.alignment = ALIGN_LEFT
            elif c_idx in totales_col:
                cell.value = round(totales_col[c_idx], 2)
                if any(k in header_name for k in ['Monto', 'Diferencia Monto', 'Total Fletes', 'Conciliado ($)', 'Pendiente ($)', 'Importe']):
                    cell.number_format = FMT_CURRENCY
                    cell.alignment = ALIGN_RIGHT
                elif any(k in header_name for k in ['Cant', 'Días', 'Facturas']):
                    cell.number_format = FMT_INTEGER
                    cell.alignment = ALIGN_CENTER
            else:
                cell.value = ""
        curr += 1

    return curr


def construir_hoja_resumen(ws, datos_core: dict, mes_str: str, anio_str: str):
    ws.title = "Resumen General"
    ws.views.sheetView[0].showGridLines = True

    df_match_visa = datos_core.get('df_match_visa', pd.DataFrame())
    df_sv_visa = datos_core.get('df_sv_visa', pd.DataFrame())
    df_sp_total = datos_core.get('df_sp_total', datos_core.get('df_sp_visa', pd.DataFrame()))
    df_match_mp = datos_core.get('df_match_mp', pd.DataFrame())
    df_s_mp = datos_core.get('df_s_mp', pd.DataFrame())
    plazos_str = datos_core.get('plazos_str', 'No especificados')
    plazos_dict = datos_core.get('plazos_dict', {})

    ws.cell(row=1, column=1, value="CONCILIACIÓN FLETES ANDREANI - RESUMEN EJECUTIVO").font = FONT_TITLE
    ws.cell(row=2, column=1, value=f"Período: {mes_str}/{anio_str} | Plazos Tarjetas: {plazos_str}").font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 25

    # 1. Tabla de Resumen por Entidad / Medio de Pago
    headers_entidad = [
        'Entidad / Canal', 'Plazo Cierre', 'Plazo Vto.',
        'Total Fletes ($)', 'Conciliado ($)', 'Pendiente ($)',
        '% Conciliado', 'Cant. Conciliados', 'Cant. Pendientes'
    ]

    filas_entidad = []
    tot_visa_deb = 0.0
    tot_visa_conc = 0.0
    tot_visa_pend = 0.0
    cant_visa_conc = 0
    cant_visa_pend = 0

    for banco in ['Galicia', 'Nacion', 'Santander']:
        m_b = df_match_visa[df_match_visa['Banco'] == banco] if not df_match_visa.empty else pd.DataFrame()
        s_b = df_sv_visa[df_sv_visa['Banco'] == banco] if not df_sv_visa.empty else pd.DataFrame()

        conc = float(m_b['Monto Visa ($)'].sum()) if not m_b.empty else 0.0
        pend = float(s_b['Monto Visa ($)'].sum()) if not s_b.empty else 0.0
        tot = conc + pend
        c_conc = len(m_b)
        c_pend = len(s_b)
        pct = (conc / tot) if tot > 0 else 0.0

        p_info = plazos_dict.get(banco, {})
        cierre = p_info.get('cierre', '-')
        vto = p_info.get('vencimiento', '-')

        filas_entidad.append({
            'Entidad / Canal': banco,
            'Plazo Cierre': cierre,
            'Plazo Vto.': vto,
            'Total Fletes ($)': round(tot, 2),
            'Conciliado ($)': round(conc, 2),
            'Pendiente ($)': round(pend, 2),
            '% Conciliado': pct,
            'Cant. Conciliados': c_conc,
            'Cant. Pendientes': c_pend
        })

        tot_visa_deb += tot
        tot_visa_conc += conc
        tot_visa_pend += pend
        cant_visa_conc += c_conc
        cant_visa_pend += c_pend

    # Subtotal Visa
    pct_visa = (tot_visa_conc / tot_visa_deb) if tot_visa_deb > 0 else 0.0
    filas_entidad.append({
        'Entidad / Canal': 'Subtotal Tarjetas Visa',
        'Plazo Cierre': '-',
        'Plazo Vto.': '-',
        'Total Fletes ($)': round(tot_visa_deb, 2),
        'Conciliado ($)': round(tot_visa_conc, 2),
        'Pendiente ($)': round(tot_visa_pend, 2),
        '% Conciliado': pct_visa,
        'Cant. Conciliados': cant_visa_conc,
        'Cant. Pendientes': cant_visa_pend
    })

    # Mercado Pago
    conc_mp = float(df_match_mp['Monto MP ($)'].sum()) if not df_match_mp.empty else 0.0
    pend_mp = float(df_s_mp['Monto MP ($)'].sum()) if not df_s_mp.empty else 0.0
    tot_mp = conc_mp + pend_mp
    c_conc_mp = len(df_match_mp) if not df_match_mp.empty else 0
    c_pend_mp = len(df_s_mp) if not df_s_mp.empty else 0
    pct_mp = (conc_mp / tot_mp) if tot_mp > 0 else 0.0

    filas_entidad.append({
        'Entidad / Canal': 'Mercado Pago',
        'Plazo Cierre': 'Diario',
        'Plazo Vto.': 'Inmediato',
        'Total Fletes ($)': round(tot_mp, 2),
        'Conciliado ($)': round(conc_mp, 2),
        'Pendiente ($)': round(pend_mp, 2),
        '% Conciliado': pct_mp,
        'Cant. Conciliados': c_conc_mp,
        'Cant. Pendientes': c_pend_mp
    })

    # Total Consolidado
    tot_gen_deb = tot_visa_deb + tot_mp
    tot_gen_conc = tot_visa_conc + conc_mp
    tot_gen_pend = tot_visa_pend + pend_mp
    c_gen_conc = cant_visa_conc + c_conc_mp
    c_gen_pend = cant_visa_pend + c_pend_mp
    pct_gen = (tot_gen_conc / tot_gen_deb) if tot_gen_deb > 0 else 0.0

    filas_entidad.append({
        'Entidad / Canal': 'TOTAL CONSOLIDADO',
        'Plazo Cierre': '-',
        'Plazo Vto.': '-',
        'Total Fletes ($)': round(tot_gen_deb, 2),
        'Conciliado ($)': round(tot_gen_conc, 2),
        'Pendiente ($)': round(tot_gen_pend, 2),
        '% Conciliado': pct_gen,
        'Cant. Conciliados': c_gen_conc,
        'Cant. Pendientes': c_gen_pend
    })

    df_res_ent = pd.DataFrame(filas_entidad)
    cursor = 4
    cursor = escribir_seccion_tabla(
        ws,
        "1. RESUMEN FINANCIERO POR ENTIDAD Y CANAL DE PAGO",
        df_res_ent,
        headers_entidad,
        cursor,
        incluir_totales=False
    ) + 2

    for r in range(5, cursor):
        c1_val = str(ws.cell(row=r, column=1).value or '')
        if c1_val == 'Subtotal Tarjetas Visa':
            ws.row_dimensions[r].height = 20
            for c in range(1, len(headers_entidad) + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = FONT_BOLD
                cell.fill = FILL_SUBTOTAL
        elif c1_val == 'TOTAL CONSOLIDADO':
            ws.row_dimensions[r].height = 22
            for c in range(1, len(headers_entidad) + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = FONT_TOTAL
                cell.fill = FILL_TOTAL
                cell.border = BORDER_TOTAL

    # 2. Tabla de Estado de Cartera Contable ERP
    erp_nom = _nombre_erp()
    col_concepto_erp = f'Concepto Contable ({erp_nom})'
    headers_erp = [
        col_concepto_erp, 'Importe ($)', 'Cantidad Facturas', '% del Total Facturado'
    ]

    monto_sp_tot = float(df_sp_total['Monto Contable ($)'].sum()) if not df_sp_total.empty else 0.0
    cant_sp_tot = len(df_sp_total) if not df_sp_total.empty else 0
    tot_fact_erp = tot_visa_conc + conc_mp + monto_sp_tot
    cant_fact_erp = cant_visa_conc + c_conc_mp + cant_sp_tot

    pct_conc_visa = (tot_visa_conc / tot_fact_erp) if tot_fact_erp > 0 else 0.0
    pct_conc_mp = (conc_mp / tot_fact_erp) if tot_fact_erp > 0 else 0.0
    pct_pend_erp = (monto_sp_tot / tot_fact_erp) if tot_fact_erp > 0 else 0.0

    total_label_erp = f'TOTAL FACTURAS REGISTRADAS EN {erp_nom.upper()}'
    filas_erp = [
        {
            col_concepto_erp: 'Facturas Conciliadas (Débito en Tarjetas Visa)',
            'Importe ($)': round(tot_visa_conc, 2),
            'Cantidad Facturas': cant_visa_conc,
            '% del Total Facturado': pct_conc_visa
        },
        {
            col_concepto_erp: 'Facturas Conciliadas (Cobro en Mercado Pago)',
            'Importe ($)': round(conc_mp, 2),
            'Cantidad Facturas': c_conc_mp,
            '% del Total Facturado': pct_conc_mp
        },
        {
            col_concepto_erp: f'Facturas Pendientes de Cancelar ({erp_nom})',
            'Importe ($)': round(monto_sp_tot, 2),
            'Cantidad Facturas': cant_sp_tot,
            '% del Total Facturado': pct_pend_erp
        },
        {
            col_concepto_erp: total_label_erp,
            'Importe ($)': round(tot_fact_erp, 2),
            'Cantidad Facturas': cant_fact_erp,
            '% del Total Facturado': 1.0
        }
    ]

    df_res_erp = pd.DataFrame(filas_erp)
    cursor = escribir_seccion_tabla(
        ws,
        f"2. ESTADO DE CARTERA {erp_nom.upper()} (FACTURAS CORREO ANDREANI S.A.)",
        df_res_erp,
        headers_erp,
        cursor,
        incluir_totales=False
    )

    for r in range(cursor - len(filas_erp) - 1, cursor):
        c1_val = str(ws.cell(row=r, column=1).value or '')
        if c1_val == total_label_erp:
            ws.row_dimensions[r].height = 22
            for c in range(1, len(headers_erp) + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = FONT_TOTAL
                cell.fill = FILL_TOTAL
                cell.border = BORDER_TOTAL


def construir_hoja_matches_unificados(ws, datos_core: dict, mes_str: str, anio_str: str):
    ws.title = "Matches"
    ws.views.sheetView[0].showGridLines = True

    df_match_visa = datos_core.get('df_match_visa', pd.DataFrame())
    df_match_mp = datos_core.get('df_match_mp', pd.DataFrame())

    rows = []
    if df_match_visa is not None and not df_match_visa.empty:
        for _, r in df_match_visa.iterrows():
            rows.append({
                'Entidad / Canal': r.get('Banco', ''),
                'Fecha Débito': r.get('Fecha Visa', ''),
                'Comprobante / Cupón': r.get('Comprobante Visa', ''),
                'Monto Débito ($)': r.get('Monto Visa ($)', 0.0),
                'Fecha Contable': r.get('Fecha Contable', ''),
                'Nro Factura': r.get('Nro Factura', ''),
                'Monto Contable ($)': r.get('Monto Contable ($)', 0.0),
                'Diferencia Monto ($)': r.get('Diferencia Monto ($)', 0.0),
                'Diferencia Días': r.get('Diferencia Días', 0)
            })

    if df_match_mp is not None and not df_match_mp.empty:
        for _, r in df_match_mp.iterrows():
            rows.append({
                'Entidad / Canal': 'Mercado Pago',
                'Fecha Débito': r.get('Fecha MP', ''),
                'Comprobante / Cupón': r.get('Operación MP', ''),
                'Monto Débito ($)': r.get('Monto MP ($)', 0.0),
                'Fecha Contable': r.get('Fecha Contable', ''),
                'Nro Factura': r.get('Nro Factura', ''),
                'Monto Contable ($)': r.get('Monto Contable ($)', 0.0),
                'Diferencia Monto ($)': r.get('Diferencia Monto ($)', 0.0),
                'Diferencia Días': r.get('Diferencia Días', 0)
            })

    df_matches = pd.DataFrame(rows)
    tot_conc = float(df_matches['Monto Débito ($)'].sum()) if not df_matches.empty else 0.0
    cant_matches = len(df_matches)

    ws.cell(row=1, column=1, value="CONCILIACIÓN FLETES ANDREANI - TRANSACCIONES CONCILIADAS (MATCHES)").font = FONT_TITLE
    ws.cell(
        row=2, column=1,
        value=f"Período: {mes_str}/{anio_str} | Total Conciliadas: {cant_matches} transacciones | Importe: ${tot_conc:,.2f}"
    ).font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 25

    headers_match = [
        'Entidad / Canal', 'Fecha Débito', 'Comprobante / Cupón', 'Monto Débito ($)',
        'Fecha Contable', 'Nro Factura', 'Monto Contable ($)',
        'Diferencia Monto ($)', 'Diferencia Días'
    ]

    erp_nom = _nombre_erp().upper()
    escribir_seccion_tabla(
        ws,
        f"TRANSACCIONES CONCILIADAS (TARJETAS VISA Y MERCADO PAGO vs FACTURAS {erp_nom})",
        df_matches,
        headers_match,
        4,
        incluir_totales=True,
        col_totales_nombre='Total Conciliado'
    )


def construir_hoja_pendientes(ws, datos_core: dict, mes_str: str, anio_str: str):
    ws.title = "Pendientes"
    ws.views.sheetView[0].showGridLines = True

    df_sp_total = datos_core.get('df_sp_total', pd.DataFrame())
    if df_sp_total.empty:
        # Fallback defensivo si no vino df_sp_total
        df_sp_visa = datos_core.get('df_sp_visa', pd.DataFrame())
        df_match_mp = datos_core.get('df_match_mp', pd.DataFrame())
        mp_invs = set(df_match_mp['Nro Factura'].dropna()) if not df_match_mp.empty else set()
        df_sp_total = df_sp_visa[~df_sp_visa['Nro Factura'].isin(mp_invs)].copy() if not df_sp_visa.empty else pd.DataFrame()

    df_sv_visa = datos_core.get('df_sv_visa', pd.DataFrame())
    df_s_mp = datos_core.get('df_s_mp', pd.DataFrame())

    # Movimientos sin cancelar unificados
    movs_rows = []
    if df_sv_visa is not None and not df_sv_visa.empty:
        for _, r in df_sv_visa.iterrows():
            movs_rows.append({
                'Entidad / Canal': r.get('Banco', ''),
                'Fecha Débito': r.get('Fecha Visa', ''),
                'Comprobante / Cupón': r.get('Comprobante', ''),
                'Monto Débito ($)': r.get('Monto Visa ($)', 0.0)
            })

    if df_s_mp is not None and not df_s_mp.empty:
        for _, r in df_s_mp.iterrows():
            movs_rows.append({
                'Entidad / Canal': 'Mercado Pago',
                'Fecha Débito': r.get('Fecha MP', ''),
                'Comprobante / Cupón': r.get('Operación MP', ''),
                'Monto Débito ($)': r.get('Monto MP ($)', 0.0)
            })

    df_movs_pend = pd.DataFrame(movs_rows)

    ws.cell(row=1, column=1, value="CONCILIACIÓN FLETES ANDREANI - COMPROBANTES Y MOVIMIENTOS PENDIENTES").font = FONT_TITLE
    ws.cell(row=2, column=1, value=f"Período: {mes_str}/{anio_str}").font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 25

    # 1. Tabla Facturas Andreani Pendientes en ERP
    erp_nom = _nombre_erp().upper()
    headers_facturas = ['Fecha Contable', 'Nro Factura', 'Monto Contable ($)']
    cursor = 4
    cursor = escribir_seccion_tabla(
        ws,
        f"1. FACTURAS ANDREANI PENDIENTES DE CANCELAR (REGISTRADAS EN {erp_nom})",
        df_sp_total,
        headers_facturas,
        cursor,
        incluir_totales=True,
        col_totales_nombre='Total Facturas Pendientes'
    ) + 2

    # 2. Tabla Movimientos Sin Cancelar en Bancos / MP
    headers_movs = ['Entidad / Canal', 'Fecha Débito', 'Comprobante / Cupón', 'Monto Débito ($)']
    escribir_seccion_tabla(
        ws,
        "2. MOVIMIENTOS SIN CANCELAR (EXTRACTOS BANCARIOS Y MERCADO PAGO)",
        df_movs_pend,
        headers_movs,
        cursor,
        incluir_totales=True,
        col_totales_nombre='Total Movimientos Pendientes'
    )


def generar_excel_visa_envios(datos_core: dict, mes: str, anio: str) -> bool:
    """
    Genera el informe Excel corporativo de Conciliación de Envíos Andreani.
    Estructurado en 3 solapas ejecutivas de alta calidad visual:
      1. Resumen General: KPIs financieros por entidad y estado de cartera ERP.
      2. Matches: Unificada con todas las transacciones conciliadas (Visa multi-banco y MP).
      3. Pendientes: 2 tablas limpias: Facturas de Andreani pendientes y Movimientos sin cancelar.
    """
    mes_str = str(mes).zfill(2)
    anio_str = str(anio)

    path_out = obtener_ruta('matcheo_envios')
    os.makedirs(path_out, exist_ok=True)

    file_out = os.path.join(path_out, f"{anio_str}_{mes_str} - Conciliacion Envios Andreani.xlsx")

    workbook = Workbook()

    # 1. Solapa Resumen General
    ws_resumen = workbook.active
    construir_hoja_resumen(ws_resumen, datos_core, mes_str, anio_str)

    # 2. Solapa Matches Unificados
    ws_matches = workbook.create_sheet()
    construir_hoja_matches_unificados(ws_matches, datos_core, mes_str, anio_str)

    # 3. Solapa Pendientes (2 tablas)
    ws_pendientes = workbook.create_sheet()
    construir_hoja_pendientes(ws_pendientes, datos_core, mes_str, anio_str)

    # Autoajuste balanceado de columnas
    autoajustar_columnas_profesional(ws_resumen, min_width=14, max_width=40, ignore_rows_before=5)
    autoajustar_columnas_profesional(ws_matches, min_width=13, max_width=25, ignore_rows_before=5)
    autoajustar_columnas_profesional(ws_pendientes, min_width=14, max_width=25, ignore_rows_before=5)

    try:
        workbook.save(file_out)
        print(f"\n[ÉXITO] Informe Conciliación Envíos Andreani guardado en:")
        print(f"        {file_out}")
        return True
    except PermissionError:
        file_out_alt = os.path.join(path_out, f"{anio_str}_{mes_str} - Conciliacion Envios Andreani_actualizado.xlsx")
        print(f"\n[ADVERTENCIA] El archivo principal está abierto o bloqueado por otra aplicación:")
        print(f"              {file_out}")
        print(f"[INFO] Guardando copia alternativa en:")
        print(f"       {file_out_alt}")
        workbook.save(file_out_alt)
        print(f"[ÉXITO] Archivo alternativo guardado exitosamente.")
        return True
