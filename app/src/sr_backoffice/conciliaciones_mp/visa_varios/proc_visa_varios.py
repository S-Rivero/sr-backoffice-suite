import os
import sys
from pathlib import Path

import warnings
import pandas as pd
from datetime import datetime
from sr_backoffice.conciliaciones_mp.ingesta_mp.in_movimientos import obtener_cuentas_billetera
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.simplefilter(action='ignore', category=UserWarning)

def read_visa_varios(file_path):
    """
    Lee el archivo de VISA_MP_Varios.xlsx detectando dinámicamente la fila de cabecera.
    """
    if not os.path.exists(file_path):
        print(f"[ERROR] Archivo no encontrado: {file_path}")
        return pd.DataFrame()

    try:
        raw = pd.read_excel(file_path, header=None)
        header_row = 4  # Default en caso de no hallar la cabecera
        for idx, row in raw.iterrows():
            row_cells = [str(cell).lower() for cell in row.values if pd.notna(cell)]
            if any('banco' in c for c in row_cells):
                header_row = idx
                break

        df = pd.read_excel(file_path, skiprows=header_row)
        
        # Renombrar/Normalizar columnas
        cols_map = {}
        for c in df.columns:
            c_str = str(c).strip()
            if 'banco' in c_str.lower():
                cols_map[c] = 'Banco'
            elif 'fecha' in c_str.lower():
                cols_map[c] = 'Fecha'
            elif 'comprobante' in c_str.lower():
                cols_map[c] = 'Comprobante'
            elif 'tipogasto' in c_str.lower() or 'gasto' in c_str.lower():
                cols_map[c] = 'TipoGasto'
            elif 'pesos' in c_str.lower():
                cols_map[c] = 'Pesos ($)'
            elif 'dolares' in c_str.lower() or 'dólares' in c_str.lower():
                cols_map[c] = 'Dólares (U$S)'

        df.rename(columns=cols_map, inplace=True)
        
        if 'Banco' in df.columns:
            df = df.dropna(subset=['Banco'])
            df = df[~df['Banco'].astype(str).str.strip().str.lower().isin(['total', 'banco', 'nan'])].copy()
            
        return df
    except Exception as e:
        print(f"[ERROR] Error al leer {file_path}: {e}")
        return pd.DataFrame()

def read_mp_varios(file_path):
    """
    Lee el archivo MP_Leido-YYYY-MM.xlsx y extrae las filas de Grupo 'VARIOS', 'TRANSFERENCIAS' y 'MLNe'.
    """
    if not os.path.exists(file_path):
        print(f"[ERROR] Archivo no encontrado: {file_path}")
        return pd.DataFrame()

    try:
        xl = pd.ExcelFile(file_path)
        sheet_target = "MP_Leido" if "MP_Leido" in xl.sheet_names else xl.sheet_names[0]
        df = pd.read_excel(file_path, sheet_name=sheet_target)
        
        if 'Grupo' in df.columns:
            grupos_validos = ['VARIOS', 'TRANSFERENCIAS', 'MLNE']
            df_varios = df[df['Grupo'].astype(str).str.strip().str.upper().isin(grupos_validos)].copy()
        else:
            df_varios = df.copy()
            
        return df_varios
    except Exception as e:
        print(f"[ERROR] Error al leer {file_path}: {e}")
        return pd.DataFrame()

def ejecutar_matcheo_visa_varios(mes, anio):
    path_visa_clas = obtener_ruta('visa_clasificados')
    path_mp_clas = obtener_ruta('movs_mp_clasificados')
    path_out = obtener_ruta('matcheo_varios')

    os.makedirs(path_out, exist_ok=True)
    
    file_visa = os.path.join(path_visa_clas, f"{anio}-{mes}-VISA_MP_Varios.xlsx")
    file_mp = os.path.join(path_mp_clas, f"MP_Leido-{anio}-{mes}.xlsx")
    file_out = os.path.join(path_out, f"{anio}_{str(mes).zfill(2)} - Conciliacion Visa Varios.xlsx")
    
    print(f"====================================================")
    print(f"  SKILL: MATCHEO VISA VARIOS VS MP (VARIOS / TRANSFERENCIAS / MLNe) ({mes}/{anio})")
    print(f"====================================================")
    print(f"Archivo Visa Varios: {file_visa}")
    print(f"Archivo MP Leído   : {file_mp}")
    print(f"Archivo Salida     : {file_out}")
    print(f"----------------------------------------------------\n")

    df_visa_raw = read_visa_varios(file_visa)
    df_mp_raw = read_mp_varios(file_mp)
    
    if df_visa_raw.empty:
        print(f"[ALERTA] No hay datos válidos en el archivo de Visa Varios.")
    if df_mp_raw.empty:
        print(f"[ALERTA] No hay movimientos de VARIOS/TRANSFERENCIAS/MLNe en Mercado Pago.")

    # Normalización de datos Visa
    df_visa = df_visa_raw.copy()
    if not df_visa.empty:
        df_visa['Fecha_dt'] = pd.to_datetime(df_visa['Fecha'], errors='coerce')
        df_visa['Monto_Visa'] = pd.to_numeric(df_visa['Pesos ($)'], errors='coerce').fillna(0)
    else:
        df_visa = pd.DataFrame(columns=['Banco', 'Fecha', 'Comprobante', 'TipoGasto', 'Pesos ($)', 'Fecha_dt', 'Monto_Visa'])

    col_neto, col_ret, _ = obtener_cuentas_billetera()
    col_neto_lbl = f"{col_neto} ($)"
    col_ret_lbl = f"{col_ret} ($)"

    # Normalización de datos MP
    df_mp = df_mp_raw.copy()
    if not df_mp.empty:
        df_mp['Fecha_dt'] = pd.to_datetime(df_mp['Fecha'], errors='coerce')
        df_mp['Monto_Neto_MP'] = pd.to_numeric(df_mp.get(col_neto, 0), errors='coerce').fillna(0).abs()
        df_mp['Monto_Bruto'] = pd.to_numeric(df_mp.get('Bruto_MP', 0), errors='coerce').fillna(0).abs()
        df_mp['Monto_Ret'] = pd.to_numeric(df_mp.get(col_ret, 0), errors='coerce').fillna(0).abs()
        df_mp['Monto_Neto'] = (df_mp['Monto_Neto_MP'] + df_mp['Monto_Ret']).abs()
    else:
        df_mp = pd.DataFrame(columns=['Grupo', 'ID', 'ID_MP', 'Detalle', 'Fecha', 'Bruto_MP', col_neto, col_ret, 'Fecha_dt', 'Monto_Neto_MP', 'Monto_Bruto', 'Monto_Ret', 'Monto_Neto'])

    visa_records = df_visa.to_dict('records')
    mp_records = df_mp.to_dict('records')

    matches = []
    
    # ----------------------------------------------------
    # ALGORITMO DE MATCHEO MULTI-PASADA
    # ----------------------------------------------------
    # Pasada 1: Coincidencia exacta por monto (+- $5.00)
    for v in visa_records:
        v_amt = v['Monto_Visa']
        v_date = v.get('Fecha_dt')
        
        candidates = []
        for idx_p, p in enumerate(mp_records):
            if p.get('used'):
                continue
            
            diff_neto_mp = abs(p['Monto_Neto_MP'] - v_amt)
            diff_bruto = abs(p['Monto_Bruto'] - v_amt)
            diff_neto = abs(p['Monto_Neto'] - v_amt)
            
            min_diff = min(diff_neto_mp, diff_bruto, diff_neto)
            
            if min_diff <= 5.0:
                if min_diff == diff_bruto:
                    motivo = "Match por Bruto (Exacto)"
                elif min_diff == diff_neto_mp:
                    motivo = "Match por Neto (Exacto)"
                else:
                    motivo = f"Match por Neto+{col_ret} (Exacto)"

                p_date = p.get('Fecha_dt')
                days_diff = abs((p_date - v_date).days) if pd.notna(p_date) and pd.notna(v_date) else 999
                candidates.append((min_diff, days_diff, idx_p, p, motivo))
                
        if candidates:
            candidates.sort(key=lambda x: (x[1], x[0]))
            best_cand = candidates[0]
            best_p = best_cand[3]
            
            best_p['used'] = True
            v['matched'] = True
            
            matches.append({
                'Banco': v.get('Banco', ''),
                'Fecha Visa': v.get('Fecha', ''),
                'Comprobante': v.get('Comprobante', ''),
                'Monto': v.get('Monto_Visa', 0.0),
                'Fecha MP': best_p.get('Fecha', ''),
                'Bruto': best_p.get('Monto_Bruto', 0.0),
                'Neto': best_p.get('Monto_Neto_MP', 0.0),
                col_ret: best_p.get('Monto_Ret', 0.0),
                'Diff': round(best_cand[0], 2),
                'vacio': '',
                'Motivo de match (Bruto/Neto)': best_cand[4]
            })

    # Pasada 2: Coincidencia por tolerancia porcentual (hasta 3% o $1000) si están en un rango de 15 días
    for v in visa_records:
        if v.get('matched'):
            continue
        v_amt = v['Monto_Visa']
        v_date = v.get('Fecha_dt')
        
        candidates = []
        for idx_p, p in enumerate(mp_records):
            if p.get('used'):
                continue
            
            p_date = p.get('Fecha_dt')
            days_diff = abs((p_date - v_date).days) if pd.notna(p_date) and pd.notna(v_date) else 999
            
            if days_diff <= 15:
                diff_neto_mp = abs(p['Monto_Neto_MP'] - v_amt)
                diff_bruto = abs(p['Monto_Bruto'] - v_amt)
                diff_neto = abs(p['Monto_Neto'] - v_amt)
                min_diff = min(diff_neto_mp, diff_bruto, diff_neto)
                
                if min_diff == diff_bruto:
                    motivo = "Match por Bruto (Aproximado)"
                elif min_diff == diff_neto_mp:
                    motivo = "Match por Neto (Aproximado)"
                else:
                    motivo = f"Match por Neto+{col_ret} (Aproximado)"
                
                if (v_amt > 0 and (min_diff / v_amt) <= 0.03) or min_diff <= 1000.0:
                    candidates.append((min_diff, days_diff, idx_p, p, motivo))

        if candidates:
            candidates.sort(key=lambda x: (x[1], x[0]))
            best_cand = candidates[0]
            best_p = best_cand[3]
            
            best_p['used'] = True
            v['matched'] = True
            
            matches.append({
                'Banco': v.get('Banco', ''),
                'Fecha Visa': v.get('Fecha', ''),
                'Comprobante': v.get('Comprobante', ''),
                'Monto': v.get('Monto_Visa', 0.0),
                'Fecha MP': best_p.get('Fecha', ''),
                'Bruto': best_p.get('Monto_Bruto', 0.0),
                'Neto': best_p.get('Monto_Neto_MP', 0.0),
                col_ret: best_p.get('Monto_Ret', 0.0),
                'Diff': round(best_cand[0], 2),
                'vacio': '',
                'Motivo de match (Bruto/Neto)': best_cand[4]
            })

    # Registros solo en Visa
    solo_visa = [
        {
            'Banco': v.get('Banco', ''),
            'Fecha Visa': v.get('Fecha', ''),
            'Comprobante': v.get('Comprobante', ''),
            'Tipo Gasto': v.get('TipoGasto', ''),
            'Monto Visa ($)': v.get('Monto_Visa', 0.0)
        }
        for v in visa_records if not v.get('matched')
    ]

    # Registros solo en MP (VARIOS / TRANSFERENCIAS / MLNe)
    solo_mp = [
        {
            'Grupo': p.get('Grupo', ''),
            'ID': p.get('ID', ''),
            'ID_MP': p.get('ID_MP', ''),
            'Detalle': p.get('Detalle', ''),
            'Fecha MP': p.get('Fecha', ''),
            'Bruto MP ($)': p.get('Bruto_MP', 0.0),
            col_neto_lbl: p.get(col_neto, 0.0),
            col_ret_lbl: p.get(col_ret, 0.0),
            'DIF ($)': p.get('DIF', 0.0)
        }
        for p in mp_records if not p.get('used')
    ]

    df_matches = pd.DataFrame(matches)
    df_solo_visa = pd.DataFrame(solo_visa)
    df_solo_mp = pd.DataFrame(solo_mp)

    # Totales para el resumen
    tot_visa_general = df_visa['Monto_Visa'].sum() if not df_visa.empty else 0.0
    tot_mp_neto_general = df_mp['Monto_Neto_MP'].sum() if not df_mp.empty else 0.0
    
    tot_matched_visa = df_matches['Monto'].sum() if not df_matches.empty else 0.0
    tot_matched_mp = df_matches['Neto'].sum() if not df_matches.empty else 0.0
    
    tot_solo_visa = df_solo_visa['Monto Visa ($)'].sum() if not df_solo_visa.empty else 0.0
    tot_solo_mp = df_solo_mp[col_neto_lbl].abs().sum() if not df_solo_mp.empty else 0.0

    df_resumen = pd.DataFrame([
        {'Concepto': 'Total Registros en Resumen Visa Varios', 'Cantidad': len(df_visa), 'Monto Total ($)': tot_visa_general},
        {'Concepto': 'Total Movimientos (VARIOS + TRANSFERENCIAS + MLNe) MP', 'Cantidad': len(df_mp), 'Monto Total ($)': tot_mp_neto_general},
        {'Concepto': 'Transacciones Conciliadas (Match 1a1)', 'Cantidad': len(df_matches), 'Monto Total ($)': tot_matched_visa},
        {'Concepto': 'Diferencia: Solo en Visa (Pendiente en MP)', 'Cantidad': len(df_solo_visa), 'Monto Total ($)': tot_solo_visa},
        {'Concepto': 'Diferencia: Solo en MP (Sin correspondencia en Visa)', 'Cantidad': len(df_solo_mp), 'Monto Total ($)': tot_solo_mp}
    ])

    # ----------------------------------------------------
    # GENERACIÓN DE EXCEL CON OPENPYXL
    # ----------------------------------------------------
    wb = Workbook()
    
    font_family = "Segoe UI"
    primary_color = "1B365D"  # Azul corporativo
    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    data_font = Font(name=font_family, size=10, color="000000")
    bold_font = Font(name=font_family, size=10, bold=True, color="000000")
    title_font = Font(name=font_family, size=14, bold=True, color=primary_color)
    
    header_fill = PatternFill(start_color=primary_color, end_color=primary_color, fill_type="solid")
    zebra_fill = PatternFill(start_color="F7F9FB", end_color="F7F9FB", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    green_fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    green_font = Font(name=font_family, size=10, bold=True, color="137333")
    
    red_fill = PatternFill(start_color="FCE8E6", end_color="FCE8E6", fill_type="solid")
    red_font = Font(name=font_family, size=10, bold=True, color="C5221F")
    
    border_thin = Border(
        left=Side(style='thin', color='E0E0E0'),
        right=Side(style='thin', color='E0E0E0'),
        top=Side(style='thin', color='E0E0E0'),
        bottom=Side(style='thin', color='E0E0E0')
    )
    border_total = Border(
        top=Side(style='thin', color=primary_color),
        bottom=Side(style='double', color=primary_color)
    )

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    currency_fmt = '$#,##0.00'

    def auto_fit_columns(ws):
        ws.views.sheetView[0].showGridLines = True
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or '')
                if cell.number_format == currency_fmt and isinstance(cell.value, (int, float)):
                    val_str = f"${cell.value:,.2f}"
                max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    # HOJA 1: RESUMEN
    ws_res = wb.active
    ws_res.title = "Resumen"
    ws_res.cell(row=1, column=1, value=f"CONCILIACIÓN VISA VARIOS vs MP (VARIOS / TRANSFERENCIAS / MLNe) ({mes}/{anio})").font = title_font
    
    headers_res = ["Concepto", "Cantidad", "Monto Total ($)"]
    for c_idx, h in enumerate(headers_res, 1):
        cell = ws_res.cell(row=3, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = border_thin
        
    for r_idx, row in enumerate(df_resumen.itertuples(index=False), 4):
        c_fill = zebra_fill if r_idx % 2 == 0 else white_fill
        c1 = ws_res.cell(row=r_idx, column=1, value=row.Concepto)
        c2 = ws_res.cell(row=r_idx, column=2, value=row.Cantidad)
        c3 = ws_res.cell(row=r_idx, column=3, value=float(row._2))
        
        c1.font = bold_font if "Total" in str(row.Concepto) or "Match" in str(row.Concepto) else data_font
        c2.font = bold_font if "Total" in str(row.Concepto) or "Match" in str(row.Concepto) else data_font
        c3.font = bold_font if "Total" in str(row.Concepto) or "Match" in str(row.Concepto) else data_font
        
        c1.alignment = align_left
        c2.alignment = align_center
        c3.alignment = align_right
        c3.number_format = currency_fmt
        
        c1.fill, c2.fill, c3.fill = c_fill, c_fill, c_fill
        c1.border, c2.border, c3.border = border_thin, border_thin, border_thin

    auto_fit_columns(ws_res)

    # HOJA 2: CONCILIADOS 1A1 (con columna Diff y columnas exactas solicitadas)
    ws_match = wb.create_sheet(title="Conciliados 1a1")
    ws_match.cell(row=1, column=1, value="MOVIMIENTOS CONCILIADOS (MATCH 1A1)").font = title_font
    
    headers_m = ["Banco", "Fecha Visa", "Comprobante", "Monto", "Fecha MP", "Bruto", "Neto", col_ret, "Diff", "vacio", "Motivo de match (Bruto/Neto)"]

    if not df_matches.empty:
        for c_idx, h in enumerate(headers_m, 1):
            cell = ws_match.cell(row=3, column=c_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = align_center
            cell.border = border_thin
            
        for r_idx, row in enumerate(df_matches[headers_m].itertuples(index=False), 4):
            c_fill = zebra_fill if r_idx % 2 == 0 else white_fill
            for c_idx, val in enumerate(row, 1):
                cell = ws_match.cell(row=r_idx, column=c_idx, value=val)
                cell.font = data_font
                cell.fill = c_fill
                cell.border = border_thin
                
                col_name = headers_m[c_idx - 1]
                if col_name in ['Monto', 'Bruto', 'Neto', col_ret, 'Diff']:
                    cell.alignment = align_right
                    cell.number_format = currency_fmt
                    if isinstance(val, (int, float)):
                        cell.value = float(val)
                elif col_name in ['Comprobante', 'Fecha Visa', 'Fecha MP', 'vacio']:
                    cell.alignment = align_center
                elif 'Motivo' in col_name:
                    cell.alignment = align_left
                    cell.fill = green_fill
                    cell.font = green_font
                else:
                    cell.alignment = align_left

        # Fila Total Match
        tot_row = len(df_matches) + 4
        ws_match.cell(row=tot_row, column=1, value="TOTAL CONCILIADO").font = title_font
        c_v_tot = ws_match.cell(row=tot_row, column=4, value=tot_matched_visa)
        c_v_tot.font = bold_font
        c_v_tot.number_format = currency_fmt
        c_v_tot.alignment = align_right
        c_v_tot.border = border_total
        
        c_m_tot = ws_match.cell(row=tot_row, column=7, value=tot_matched_mp)
        c_m_tot.font = bold_font
        c_m_tot.number_format = currency_fmt
        c_m_tot.alignment = align_right
        c_m_tot.border = border_total
    else:
        ws_match.cell(row=3, column=1, value="No se encontraron coincidencias directas.").font = data_font

    auto_fit_columns(ws_match)

    # HOJA 3: SOLO EN VISA
    ws_sv = wb.create_sheet(title="Solo en Visa")
    ws_sv.cell(row=1, column=1, value="MOVIMIENTOS PENDIENTES EN RESUMEN VISA").font = title_font
    if not df_solo_visa.empty:
        headers_sv = list(df_solo_visa.columns)
        for c_idx, h in enumerate(headers_sv, 1):
            cell = ws_sv.cell(row=3, column=c_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = align_center
            cell.border = border_thin
            
        for r_idx, row in enumerate(df_solo_visa.itertuples(index=False), 4):
            c_fill = zebra_fill if r_idx % 2 == 0 else white_fill
            for c_idx, val in enumerate(row, 1):
                cell = ws_sv.cell(row=r_idx, column=c_idx, value=val)
                cell.font = data_font
                cell.fill = c_fill
                cell.border = border_thin
                
                col_name = headers_sv[c_idx - 1]
                if 'Monto' in col_name:
                    cell.alignment = align_right
                    cell.number_format = currency_fmt
                    if isinstance(val, (int, float)):
                        cell.value = float(val)
                elif 'Comprobante' in col_name or 'Fecha' in col_name:
                    cell.alignment = align_center
                else:
                    cell.alignment = align_left

        tot_row = len(df_solo_visa) + 4
        ws_sv.cell(row=tot_row, column=1, value="TOTAL PENDIENTE VISA").font = title_font
        c_tot = ws_sv.cell(row=tot_row, column=5, value=tot_solo_visa)
        c_tot.font = red_font
        c_tot.number_format = currency_fmt
        c_tot.alignment = align_right
        c_tot.border = border_total
    else:
        ws_sv.cell(row=3, column=1, value="Todos los movimientos de Visa Varios fueron conciliados.").font = green_font

    auto_fit_columns(ws_sv)

    # HOJA 4: SOLO EN MP
    ws_smp = wb.create_sheet(title="Solo en MP")
    ws_smp.cell(row=1, column=1, value="MOVIMIENTOS (VARIOS / TRANSFERENCIAS / MLNe) EN MP SIN CORRESPONDENCIA EN VISA").font = title_font
    if not df_solo_mp.empty:
        headers_smp = list(df_solo_mp.columns)
        for c_idx, h in enumerate(headers_smp, 1):
            cell = ws_smp.cell(row=3, column=c_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = align_center
            cell.border = border_thin
            
        for r_idx, row in enumerate(df_solo_mp.itertuples(index=False), 4):
            c_fill = zebra_fill if r_idx % 2 == 0 else white_fill
            for c_idx, val in enumerate(row, 1):
                cell = ws_smp.cell(row=r_idx, column=c_idx, value=val)
                cell.font = data_font
                cell.fill = c_fill
                cell.border = border_thin
                
                col_name = headers_smp[c_idx - 1]
                if '($)' in col_name:
                    cell.alignment = align_right
                    cell.number_format = currency_fmt
                    if isinstance(val, (int, float)):
                        cell.value = float(val)
                elif 'ID' in col_name or 'Fecha' in col_name or 'Grupo' in col_name:
                    cell.alignment = align_center
                else:
                    cell.alignment = align_left

        tot_row = len(df_solo_mp) + 4
        ws_smp.cell(row=tot_row, column=1, value="TOTAL SIN CORRESPONDENCIA MP").font = title_font
        c_tot = ws_smp.cell(row=tot_row, column=7, value=tot_solo_mp)
        c_tot.font = red_font
        c_tot.number_format = currency_fmt
        c_tot.alignment = align_right
        c_tot.border = border_total
    else:
        ws_smp.cell(row=3, column=1, value="Todos los movimientos VARIOS/TRANSFERENCIAS/MLNe de Mercado Pago fueron conciliados.").font = green_font

    auto_fit_columns(ws_smp)

    try:
        wb.save(file_out)
        print(f"[ÉXITO] Archivo de conciliación guardado correctamente en:")
        print(f"       -> {file_out}\n")
    except PermissionError:
        print(f"\n[ALERTA] El archivo está abierto en Excel u otro programa: {file_out}")
        print(f"Por favor, CÉRRELO y vuelva a ejecutar el proceso.\n")
        sys.exit(1)

    print(f"Resumen de Matcheo:")
    print(f"  - Total Visa Varios                     : {len(df_visa)} (${tot_visa_general:,.2f})")
    print(f"  - Total MP VARIOS/TRANSFERENCIAS/MLNe   : {len(df_mp)} (${tot_mp_neto_general:,.2f})")
    print(f"  - Transacciones Conciliadas             : {len(df_matches)} (${tot_matched_visa:,.2f})")
    print(f"  - Pendientes Solo Visa                  : {len(df_solo_visa)} (${tot_solo_visa:,.2f})")
    print(f"  - Pendientes Solo MP                    : {len(df_solo_mp)} (${tot_solo_mp:,.2f})\n")
    return True

ejecutar_conciliacion_visa_varios = ejecutar_matcheo_visa_varios

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        mes_arg = sys.argv[1].zfill(2)
        anio_arg = sys.argv[2]
    else:
        print("Uso: python matchear_visa_varios.py <MES> <ANIO>")
        print("Ejemplo: python matchear_visa_varios.py 07 2026")
        mes_arg = input("Ingrese el MES (MM) [07]: ").strip() or "07"
        anio_arg = input("Ingrese el ANIO (AAAA) [2026]: ").strip() or "2026"
        mes_arg = mes_arg.zfill(2)

    ejecutar_matcheo_visa_varios(mes_arg, anio_arg)
