import os
import re
import tempfile
import subprocess
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import warnings
warnings.filterwarnings('ignore')

import sys
import io
import json

from sr_backoffice.analytics_ecommerce import cfg_analytics

def cargar_excel_mayor(ruta_archivo):
    """
    Carga un archivo Excel de Mayor (BIFF8 .xls o .xlsx).
    Redirige stdout y stderr para silenciar los avisos internos de xlrd.
    """
    ext = os.path.splitext(ruta_archivo)[1].lower()
    
    if ext == '.xlsx':
        return pd.read_excel(ruta_archivo, header=None)

    old_stdout = sys.stdout
    old_stderr = sys.stderr
    try:
        sys.stdout = io.StringIO()
        sys.stderr = io.StringIO()
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            df = pd.read_excel(ruta_archivo, header=None)
            sys.stdout = old_stdout
            sys.stderr = old_stderr
            return df
    except Exception:
        sys.stdout = old_stdout
        sys.stderr = old_stderr
    finally:
        sys.stdout = old_stdout
        sys.stderr = old_stderr

    # Conversión limpia por PowerShell COM si el formato BIFF8 es inconsistente
    temp_dir = tempfile.gettempdir()
    unique_id = f"{os.getpid()}_{abs(hash(ruta_archivo))}"
    temp_xlsx = os.path.join(temp_dir, f"temp_mayor_{unique_id}.xlsx")
    temp_ps1 = os.path.join(temp_dir, f"convert_excel_{unique_id}.ps1")
    
    abs_path = os.path.abspath(ruta_archivo)
    
    ps_content = f"""$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open('{abs_path}')
$wb.SaveAs('{temp_xlsx}', 51)
$wb.Close($false)
$excel.Quit()
"""
    with open(temp_ps1, "w", encoding="utf-8") as f:
        f.write(ps_content)
        
    subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", temp_ps1], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    
    df = pd.read_excel(temp_xlsx, header=None)
    
    if os.path.exists(temp_xlsx):
        try: os.remove(temp_xlsx)
        except Exception: pass
    if os.path.exists(temp_ps1):
        try: os.remove(temp_ps1)
        except Exception: pass
        
    return df

def obtener_tipo_gasto(cuenta):
    """
    Clasifica la cuenta contable en Tipo de Gasto:
    - Envíos (621116.2 / ENVIOS)
    - Publicidad (621116.3 / PUBLICIDAD)
    - Cargos-Comisiones (621116.1 / GASTOS Y COMISIONES, o por defecto)
    """
    c = str(cuenta).upper()
    if '621116.2' in c or 'ENVIOS' in c or 'ENVÍOS' in c:
        return 'Envíos'
    if '621116.3' in c or 'PUBLICIDAD' in c:
        return 'Publicidad'
    return 'Cargos-Comisiones'

def obtener_grupo_tienda(plataforma, concepto=''):
    """
    Agrupa la plataforma en Grupo de Tiendas de forma dinámica desde `core/config_negocio.py`:
    - Marketplace (ML): MERCALIBRE, MELILOG, MELI, etc. -> código de plataforma `mercadolibre`
    - Plataforma e-commerce (TN): TIENDANUBE, LINKEDSTORE, DLOCAL -> código de plataforma `tiendanube`
    - Logística compartida (`get_logistica_mp()` + `get_proveedores()`): -> clave de envío compartido
    """
    cfg_tok = cfg_analytics.get_tokens_plataforma_gastos()
    p = (str(plataforma) + ' ' + str(concepto)).upper().replace(' ', '').replace('_', '')
    if any(k in p for k in cfg_tok['tokens_ml']):
        return cfg_tok['cod_ml']
    if any(k in p for k in cfg_tok['tokens_tn']):
        return cfg_tok['cod_tn']
    if any(k in p for k in cfg_tok['tokens_logistica']):
        return cfg_tok['clave_compartido']
    return 'OTRO'

def parsear_movimientos_mayor(df):
    """
    Parsea las filas del dataframe de Mayor, identificando secciones de cuentas,
    movimientos de comprobantes y etiquetas de plataformas entre paréntesis.
    """
    current_account = None
    records = []

    for idx, row in df.iterrows():
        val0 = str(row[0]) if pd.notna(row[0]) else ''
        val2 = str(row[2]) if pd.notna(row[2]) else ''
        
        if 'Cuenta :' in val0:
            current_account = val0.strip()
        elif '***   Totales    ***' in val2:
            pass
        elif current_account and pd.notna(row[0]) and str(row[0]).strip() not in ['Fecha', 'nan']:
            fecha = pd.to_datetime(row[0], errors='coerce')
            centro = str(row[1]).strip() if pd.notna(row[1]) else ''
            concepto = str(row[2]).strip() if pd.notna(row[2]) else ''
            debe = float(row[3]) if pd.notna(row[3]) else 0.0
            haber = float(row[4]) if pd.notna(row[4]) else 0.0
            saldo = float(row[5]) if pd.notna(row[5]) else 0.0
            mv_origen = str(row[6]).strip() if pd.notna(row[6]) else ''
            
            # Extraer etiqueta de plataforma dentro de paréntesis (buscando en concepto y en toda la fila para archivos manuales)
            row_full_text = " ".join([str(v) for v in row.values if pd.notna(v)])
            platform_match = re.search(r'\((.*?)\)', concepto)
            if not platform_match:
                platform_match = re.search(r'\((.*?)\)', row_full_text)
            platform = platform_match.group(1).strip() if platform_match else 'OTRO/SIN_TAG'
            
            # Clasificaciones automáticas
            tipo_gasto = obtener_tipo_gasto(current_account)
            grupo_tienda = obtener_grupo_tienda(platform, row_full_text)
            
            # Clasificar tipo de comprobante
            if 'N/C' in concepto or 'N/C' in row_full_text:
                doc_type = 'Nota de Crédito'
            elif 'FACPA' in concepto or 'FACPA' in row_full_text:
                doc_type = 'Factura'
            else:
                doc_type = 'Otro'
                
            records.append({
                'Cuenta': current_account,
                'TipoGasto': tipo_gasto,
                'Fecha': fecha,
                'Centro': centro,
                'Concepto': concepto,
                'Plataforma': platform,
                'GrupoTienda': grupo_tienda,
                'TipoDoc': doc_type,
                'Debe': debe,
                'Haber': haber,
                'Neto': debe - haber,
                'SaldoAcumulado': saldo,
                'MvOrigen': mv_origen
            })

    return pd.DataFrame(records)

def aplicar_estilos_excel(wb):
    """
    Aplica diseño profesional, colores, bordes y formatos numéricos a todas las pestañas.
    """
    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True
        
        # Ajustar ancho de columnas
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or '')
                if cell.number_format and ('$' in cell.number_format or '%' in cell.number_format):
                    val_str += '   '
                max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

def generar_json_gastos_servicios(df_rec, ruta_archivo_json, duplicados_removidos=0):
    """
    Genera la versión JSON estructurada de gastos de servicios (Variante A: Jerárquica por Grupo -> Mes -> Tipo Gasto).
    Aplica dinámicamente el split de gastos de Linkedstore declarado en `tiendas[].analytics.split_gastos`
    mediante `core/config_negocio.py`.
    """
    df_rec['Mes'] = df_rec['Fecha'].dt.strftime('%Y-%m')
    meses_disponibles = sorted(df_rec['Mes'].dropna().unique().tolist())
    grand_total = float(df_rec['Neto'].sum())

    cod_tn = cfg_analytics.get_codigo_por_plataforma("tiendanube") or "TN"
    splits_linked = cfg_analytics.get_splits_gastos_proveedor("linkedstore")
    split_por_cod = {s["codigo"]: s for s in splits_linked}
    sum_pct_linked = sum(s["pct"] for s in splits_linked)

    if splits_linked:
        regla_desc = ", ".join(
            f"{s['pct'] * 100:.1f}% para {s['nombre']} ({s['codigo']})" for s in splits_linked
        )
    else:
        regla_desc = f"100.0% para {cfg_analytics.obtener_nombre_tienda(cod_tn)} ({cod_tn})"

    # Identificar tienda titular de linkedstore (para compensación exacta al centavo cuando sum_pct == 1.0)
    cod_titular_linked = None
    if splits_linked:
        if cod_tn in split_por_cod:
            cod_titular_linked = cod_tn
        else:
            cod_titular_linked = max(splits_linked, key=lambda s: s["pct"])["codigo"]

    json_structure = {
        "metadatos": {
            "fecha_generacion": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"),
            "periodo": f"{meses_disponibles[0]} a {meses_disponibles[-1]}" if meses_disponibles else "",
            "total_movimientos_unicos": int(len(df_rec)),
            "duplicados_filtrados": int(duplicados_removidos),
            "total_neto_general": round(grand_total, 2),
            "meses_disponibles": meses_disponibles,
            "regla_linkedstore": regla_desc,
        },
        "grupos": {}
    }

    # Pre-calcular totales mensuales de Linkedstore y montos asignados a cada tienda en el split
    linked_por_mes = {}
    cargos_linked_asignados = {s["codigo"]: {} for s in splits_linked}
    for m in meses_disponibles:
        df_m = df_rec[df_rec['Mes'] == m]
        df_linked = df_m[
            (df_m['TipoGasto'] == 'Cargos-Comisiones') &
            (df_m['Plataforma'].str.upper().str.contains('TIENDANUBE|LINKED', regex=True, na=False))
        ]
        tot_linked = round(float(df_linked['Neto'].sum()), 2)
        linked_por_mes[m] = tot_linked

        if splits_linked:
            asignado_secundarias = 0.0
            for s in splits_linked:
                if s["codigo"] == cod_titular_linked:
                    continue
                val_s = round(tot_linked * s["pct"], 2)
                cargos_linked_asignados[s["codigo"]][m] = val_s
                asignado_secundarias = round(asignado_secundarias + val_s, 2)

            if abs(sum_pct_linked - 1.0) < 1e-6:
                val_tit = round(tot_linked - asignado_secundarias, 2)
            else:
                val_tit = round(tot_linked * split_por_cod[cod_titular_linked]["pct"], 2)
            cargos_linked_asignados[cod_titular_linked][m] = val_tit

    grupos_candidatos = list(df_rec['GrupoTienda'].dropna().unique())
    for s in splits_linked:
        if s["codigo"] not in grupos_candidatos:
            grupos_candidatos.append(s["codigo"])
    grupos_orden = cfg_analytics.get_orden_grupos_gastos(grupos_candidatos)

    for g in grupos_orden:
        df_g = df_rec[df_rec['GrupoTienda'] == g]
        es_en_split = g in split_por_cod
        if df_g.empty and not es_en_split:
            continue

        mensual_dict = {}
        for m in meses_disponibles:
            df_gm = df_g[df_g['Mes'] == m] if not df_g.empty else df_g
            tot_linked = linked_por_mes.get(m, 0.0)

            if es_en_split:
                # Excluir los movimientos Linkedstore de df_gm (si g == cod_tn) para sumarlos con el split exacto
                if not df_gm.empty:
                    mask_linked_gm = df_gm['Plataforma'].str.upper().str.contains('TIENDANUBE|LINKED', regex=True, na=False)
                    df_otros = df_gm[(df_gm['TipoGasto'] == 'Cargos-Comisiones') & (~mask_linked_gm)]
                    tot_otros = round(float(df_otros['Neto'].sum()), 2)
                    publicidad = round(float(df_gm[df_gm['TipoGasto'] == 'Publicidad']['Neto'].sum()), 2)
                    envios = round(float(df_gm[df_gm['TipoGasto'] == 'Envíos']['Neto'].sum()), 2)
                else:
                    tot_otros = 0.0
                    publicidad = 0.0
                    envios = 0.0

                cargos_split = cargos_linked_asignados[g].get(m, 0.0)
                cargos = round(cargos_split + tot_otros, 2)
                tot_mes = round(float(cargos + publicidad + envios), 2)
                entrada_mes = {
                    "Cargos-Comisiones": cargos,
                    "Publicidad": publicidad,
                    "Envíos": envios,
                    "total_mes": tot_mes,
                }
                if len(splits_linked) > 1 or g != cod_tn:
                    entrada_mes["detalle"] = {
                        "Linkedstore_Bruto": tot_linked,
                        f"Porcentaje_{g}": f"{split_por_cod[g]['pct'] * 100:.1f}%",
                    }
                mensual_dict[m] = entrada_mes
            else:
                cargos = round(float(df_gm[df_gm['TipoGasto'] == 'Cargos-Comisiones']['Neto'].sum()), 2)
                publicidad = round(float(df_gm[df_gm['TipoGasto'] == 'Publicidad']['Neto'].sum()), 2)
                envios = round(float(df_gm[df_gm['TipoGasto'] == 'Envíos']['Neto'].sum()), 2)
                tot_mes = round(float(cargos + publicidad + envios), 2)
                mensual_dict[m] = {
                    "Cargos-Comisiones": cargos,
                    "Publicidad": publicidad,
                    "Envíos": envios,
                    "total_mes": tot_mes,
                }

        tot_grupo = round(sum(d['total_mes'] for d in mensual_dict.values()), 2)
        json_structure["grupos"][g] = {
            "total_acumulado": tot_grupo,
            "mensual": mensual_dict,
        }

    with open(ruta_archivo_json, 'w', encoding='utf-8') as f:
        json.dump(json_structure, f, indent=2, ensure_ascii=False)

    print(f"[OK] Archivo JSON estructurado guardado con éxito en: {ruta_archivo_json}")
    return ruta_archivo_json

def generar_analisis_gastos_servicios(ruta_archivo_entrada, ruta_archivo_salida):
    """
    Función principal estándar del skill para generar el reporte analítico consolidado en Excel y el JSON estructurado.
    """
    if isinstance(ruta_archivo_entrada, (str, bytes)) or not hasattr(ruta_archivo_entrada, '__iter__'):
        archivos_entrada = [str(ruta_archivo_entrada)]
    else:
        archivos_entrada = [str(f) for f in ruta_archivo_entrada]

    print(f"[INFO] Leyendo {len(archivos_entrada)} archivo(s) de origen...")
    dfs = []
    for f in archivos_entrada:
        print(f"  - Cargando: {os.path.basename(f)}")
        df_raw = cargar_excel_mayor(f)
        df_sub = parsear_movimientos_mayor(df_raw)
        if not df_sub.empty:
            df_sub['ArchivoOrigen'] = os.path.basename(f)
            dfs.append(df_sub)

    if not dfs:
        raise ValueError("No se pudieron parsear movimientos de los archivos especificados.")

    df_combined = pd.concat(dfs, ignore_index=True)
    total_leidos = len(df_combined)

    # De-duplicación basada en campos clave del comprobante
    subset_cols = ['Fecha', 'Cuenta', 'Concepto', 'Debe', 'Haber', 'MvOrigen']
    df_rec = df_combined.drop_duplicates(subset=subset_cols).reset_index(drop=True)
    total_unicos = len(df_rec)
    duplicados_removidos = total_leidos - total_unicos

    print(f"[INFO] Total movimientos leídos: {total_leidos}")
    print(f"[INFO] Movimientos únicos (deduplicados): {total_unicos} ({duplicados_removidos} duplicados removidos)")

    # Crear archivo Excel con OpenPyXL
    wb = openpyxl.Workbook()
    wb.remove(wb.active) # Eliminar hoja por defecto
    
    # Estilos
    fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    font_header = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_title = Font(name="Calibri", size=17, bold=True, color="1F4E79")
    font_bold = Font(name="Calibri", size=14, bold=True)
    font_regular = Font(name="Calibri", size=11)
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    total_border = Border(
        top=Side(style='thin', color='000000'),
        bottom=Side(style='double', color='000000')
    )
    
    grand_total_neto = df_rec['Neto'].sum()

    # =========================================================
    # HOJA 1: RESUMEN GENERAL (POR GRUPO DE TIENDAS Y TIPO GASTO)
    # =========================================================
    ws1 = wb.create_sheet(title="Resumen General")
    ws1.append(["ANÁLISIS CONSOLIDADO DE GASTOS Y SERVICIOS POR GRUPO DE TIENDAS"])
    ws1.cell(row=1, column=1).font = font_title
    fuentes_str = f"Fuentes: {len(archivos_entrada)} archivo(s) | Movimientos únicos: {total_unicos} (Duplicados filtrados: {duplicados_removidos})"
    ws1.append([fuentes_str])
    ws1.append([])
    
    # Tabla 1: Resumen por Grupo de Tiendas y Tipo de Gasto
    ws1.append(["RESUMEN POR GRUPO DE TIENDAS Y TIPO DE GASTO"])
    ws1.cell(row=4, column=1).font = font_bold
    
    headers_grupo = ["Grupo de Tiendas", "Cargos-Comisiones", "Publicidad", "Envíos", "Total Neto", "% del Total"]
    ws1.append(headers_grupo)
    for col_idx in range(1, len(headers_grupo) + 1):
        cell = ws1.cell(row=5, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left")
        
    pivot_grupo = df_rec.pivot_table(
        index='GrupoTienda',
        columns='TipoGasto',
        values='Neto',
        aggfunc='sum',
        fill_value=0
    )
    for col in ['Cargos-Comisiones', 'Publicidad', 'Envíos']:
        if col not in pivot_grupo.columns:
            pivot_grupo[col] = 0.0

    current_row = 6
    grupos_orden = cfg_analytics.get_orden_grupos_gastos(list(pivot_grupo.index))
    
    for g in grupos_orden:
        row_data = pivot_grupo.loc[g]
        cargos = row_data['Cargos-Comisiones']
        pub = row_data['Publicidad']
        envios = row_data['Envíos']
        tot_g = cargos + pub + envios
        pct = (tot_g / grand_total_neto) if grand_total_neto else 0
        
        ws1.append([g, cargos, pub, envios, tot_g, pct])
        ws1.cell(row=current_row, column=1).font = font_bold
        ws1.cell(row=current_row, column=1).alignment = Alignment(horizontal="center")
        
        for c in range(2, 6):
            ws1.cell(row=current_row, column=c).number_format = '$ #,##0.00'
            ws1.cell(row=current_row, column=c).font = font_regular
            
        ws1.cell(row=current_row, column=6).number_format = '0.00%'
        ws1.cell(row=current_row, column=6).font = font_regular
        
        for c in range(1, 7):
            ws1.cell(row=current_row, column=c).border = thin_border
        current_row += 1
        
    # Fila Total General Grupos
    tot_cargos = pivot_grupo['Cargos-Comisiones'].sum()
    tot_pub = pivot_grupo['Publicidad'].sum()
    tot_envios = pivot_grupo['Envíos'].sum()
    ws1.append(["TOTAL GENERAL", tot_cargos, tot_pub, tot_envios, grand_total_neto, 1.0])
    for c in range(1, 7):
        cell = ws1.cell(row=current_row, column=c)
        cell.font = font_bold
        cell.fill = fill_total
        cell.border = total_border
        if c == 1:
            cell.alignment = Alignment(horizontal="center")
        elif c in [2, 3, 4, 5]:
            cell.number_format = '$ #,##0.00'
        elif c == 6:
            cell.number_format = '0.00%'
            
    current_row += 3
    
    # Tabla 2: Resumen por Plataforma / Proveedor
    ws1.cell(row=current_row, column=1, value="DESGLOSE POR PLATAFORMA / PROVEEDOR").font = font_bold
    current_row += 1
    
    headers_plat = ["Plataforma / Proveedor", "Grupo", "Cant. Movs", "Total Debe", "Total Haber", "Total Neto", "% del Total"]
    ws1.append(headers_plat)
    for col_idx in range(1, len(headers_plat) + 1):
        cell = ws1.cell(row=current_row, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if col_idx in [2, 3] else "left")
        
    current_row += 1
    
    summary_plat = df_rec.groupby(['Plataforma', 'GrupoTienda']).agg(
        Cant=('Neto', 'count'),
        Debe=('Debe', 'sum'),
        Haber=('Haber', 'sum'),
        Neto=('Neto', 'sum')
    ).reset_index().sort_values(by='Neto', ascending=False)
    
    for _, r in summary_plat.iterrows():
        pct = (r['Neto'] / grand_total_neto) if grand_total_neto else 0
        ws1.append([r['Plataforma'], r['GrupoTienda'], r['Cant'], r['Debe'], r['Haber'], r['Neto'], pct])
        
        ws1.cell(row=current_row, column=1).font = font_regular
        ws1.cell(row=current_row, column=2).font = font_bold
        ws1.cell(row=current_row, column=2).alignment = Alignment(horizontal="center")
        ws1.cell(row=current_row, column=3).font = font_regular
        ws1.cell(row=current_row, column=3).alignment = Alignment(horizontal="center")
        
        for c in range(4, 7):
            ws1.cell(row=current_row, column=c).number_format = '$ #,##0.00'
            ws1.cell(row=current_row, column=c).font = font_regular
            
        ws1.cell(row=current_row, column=7).number_format = '0.00%'
        ws1.cell(row=current_row, column=7).font = font_regular
        
        for c in range(1, 8):
            ws1.cell(row=current_row, column=c).border = thin_border
        current_row += 1
        
    # Fila Total Plataformas
    ws1.append(["TOTAL GENERAL", "", summary_plat['Cant'].sum(), summary_plat['Debe'].sum(), summary_plat['Haber'].sum(), grand_total_neto, 1.0])
    for c in range(1, 8):
        cell = ws1.cell(row=current_row, column=c)
        cell.font = font_bold
        cell.fill = fill_total
        cell.border = total_border
        if c in [2, 3]:
            cell.alignment = Alignment(horizontal="center")
        elif c in [4, 5, 6]:
            cell.number_format = '$ #,##0.00'
        elif c == 7:
            cell.number_format = '0.00%'

    # =========================================================
    # HOJA 2: EVOLUCIÓN MENSUAL
    # =========================================================
    ws2 = wb.create_sheet(title="Evolucion Mensual")
    ws2.append(["EVOLUCIÓN MENSUAL DE GASTOS POR GRUPO DE TIENDAS ($ ARS)"])
    ws2.cell(row=1, column=1).font = font_title
    ws2.append([])
    
    df_rec['Mes'] = df_rec['Fecha'].dt.strftime('%Y-%m')
    
    # Tabla 1: Evolución por Grupo de Tiendas
    ws2.cell(row=3, column=1, value="1. EVOLUCIÓN MENSUAL POR GRUPO DE TIENDAS").font = font_bold
    
    pivot_mes_grupo = df_rec.pivot_table(
        index='GrupoTienda',
        columns='Mes',
        values='Neto',
        aggfunc='sum',
        fill_value=0
    )
    grupos_orden = cfg_analytics.get_orden_grupos_gastos(list(pivot_mes_grupo.index))
    pivot_mes_grupo = pivot_mes_grupo.loc[grupos_orden]
    pivot_mes_grupo['Total Acumulado'] = pivot_mes_grupo.sum(axis=1)
    
    headers_mes_grupo = ["Grupo de Tiendas"] + list(pivot_mes_grupo.columns)
    ws2.append(headers_mes_grupo)
    
    for col_idx in range(1, len(headers_mes_grupo) + 1):
        cell = ws2.cell(row=4, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left")
        
    r_idx = 5
    for g_name, row_data in pivot_mes_grupo.iterrows():
        row_vals = [g_name] + list(row_data.values)
        ws2.append(row_vals)
        
        ws2.cell(row=r_idx, column=1).font = font_bold
        ws2.cell(row=r_idx, column=1).alignment = Alignment(horizontal="center")
        for c in range(2, len(row_vals) + 1):
            cell = ws2.cell(row=r_idx, column=c)
            cell.number_format = '$ #,##0.00'
            cell.font = font_regular
            cell.border = thin_border
            if c == len(row_vals):
                cell.font = font_bold
                cell.fill = fill_total
        r_idx += 1
        
    total_cols_grupo = ["TOTAL GENERAL"] + list(pivot_mes_grupo.sum(axis=0).values)
    ws2.append(total_cols_grupo)
    for c in range(1, len(total_cols_grupo) + 1):
        cell = ws2.cell(row=r_idx, column=c)
        cell.font = font_bold
        cell.fill = fill_total
        cell.border = total_border
        if c == 1:
            cell.alignment = Alignment(horizontal="center")
        else:
            cell.number_format = '$ #,##0.00'
            
    r_idx += 3
    
    # Tabla 2: Evolución Mensual por Grupo y Tipo de Gasto
    ws2.cell(row=r_idx, column=1, value="2. DESGLOSE MENSUAL POR GRUPO Y TIPO DE GASTO").font = font_bold
    r_idx += 1
    
    pivot_mes_gt = df_rec.pivot_table(
        index=['GrupoTienda', 'TipoGasto'],
        columns='Mes',
        values='Neto',
        aggfunc='sum',
        fill_value=0
    )
    pivot_mes_gt['Total Acumulado'] = pivot_mes_gt.sum(axis=1)
    
    headers_mes_gt = ["Grupo", "Tipo de Gasto"] + list(pivot_mes_gt.columns)
    ws2.append(headers_mes_gt)
    
    for col_idx in range(1, len(headers_mes_gt) + 1):
        cell = ws2.cell(row=r_idx, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if col_idx in [1, 2] else "left")
    r_idx += 1
    
    for (g_name, tg_name), row_data in pivot_mes_gt.iterrows():
        row_vals = [g_name, tg_name] + list(row_data.values)
        ws2.append(row_vals)
        
        ws2.cell(row=r_idx, column=1).font = font_bold
        ws2.cell(row=r_idx, column=1).alignment = Alignment(horizontal="center")
        ws2.cell(row=r_idx, column=2).font = font_regular
        for c in range(3, len(row_vals) + 1):
            cell = ws2.cell(row=r_idx, column=c)
            cell.number_format = '$ #,##0.00'
            cell.font = font_regular
            cell.border = thin_border
            if c == len(row_vals):
                cell.font = font_bold
                cell.fill = fill_total
        r_idx += 1
        
    total_cols_gt = ["TOTAL GENERAL", ""] + list(pivot_mes_gt.sum(axis=0).values)
    ws2.append(total_cols_gt)
    for c in range(1, len(total_cols_gt) + 1):
        cell = ws2.cell(row=r_idx, column=c)
        cell.font = font_bold
        cell.fill = fill_total
        cell.border = total_border
        if c in [1, 2]:
            cell.alignment = Alignment(horizontal="center")
        else:
            cell.number_format = '$ #,##0.00'

    # =========================================================
    # HOJA 3: MATRIZ GRUPO VS PLATAFORMA
    # =========================================================
    ws3 = wb.create_sheet(title="Matriz Grupo vs Plataforma")
    ws3.append(["MATRIZ CRUZADA POR GRUPO, PLATAFORMA Y MES ($ ARS)"])
    ws3.cell(row=1, column=1).font = font_title
    ws3.append([])
    
    pivot_matrix = df_rec.pivot_table(
        index=['GrupoTienda', 'Plataforma', 'TipoGasto'],
        columns='Mes',
        values='Neto',
        aggfunc='sum',
        fill_value=0
    )
    pivot_matrix['Total Acumulado'] = pivot_matrix.sum(axis=1)
    
    headers_mat = ["Grupo", "Plataforma / Proveedor", "Tipo Gasto"] + list(pivot_matrix.columns)
    ws3.append(headers_mat)
    
    for col_idx in range(1, len(headers_mat) + 1):
        cell = ws3.cell(row=3, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if col_idx in [1, 3] else "left")
        
    r_idx = 4
    for (g_name, plat_name, tg_name), row_data in pivot_matrix.iterrows():
        row_vals = [g_name, plat_name, tg_name] + list(row_data.values)
        ws3.append(row_vals)
        
        ws3.cell(row=r_idx, column=1).font = font_bold
        ws3.cell(row=r_idx, column=1).alignment = Alignment(horizontal="center")
        ws3.cell(row=r_idx, column=2).font = font_regular
        ws3.cell(row=r_idx, column=3).font = font_regular
        
        for c in range(4, len(row_vals) + 1):
            cell = ws3.cell(row=r_idx, column=c)
            cell.number_format = '$ #,##0.00'
            cell.font = font_regular
            cell.border = thin_border
            if c == len(row_vals):
                cell.font = font_bold
                cell.fill = fill_total
        r_idx += 1
        
    total_mat_vals = ["TOTAL GENERAL", "", ""] + list(pivot_matrix.sum(axis=0).values)
    ws3.append(total_mat_vals)
    for c in range(1, len(total_mat_vals) + 1):
        cell = ws3.cell(row=r_idx, column=c)
        cell.font = font_bold
        cell.fill = fill_total
        cell.border = total_border
        if c in [1, 2, 3]:
            cell.alignment = Alignment(horizontal="center")
        else:
            cell.number_format = '$ #,##0.00'

    # =========================================================
    # HOJA 4: DETALLE DE MOVIMIENTOS (INTACTA CON METADATA COMPLETA)
    # =========================================================
    ws4 = wb.create_sheet(title="Detalle Movimientos")
    headers_det = [
        "Fecha", "Cuenta Contable", "Grupo Tienda", "Tipo Gasto", "Plataforma", "Tipo Doc.", 
        "Concepto Comprobante", "Debe", "Haber", "Monto Neto", "Saldo Acumulado", "Mv Origen", "Archivo Origen"
    ]
    ws4.append(headers_det)
    for col_idx in range(1, len(headers_det) + 1):
        cell = ws4.cell(row=1, column=col_idx)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if col_idx in [1, 3, 4, 6, 12, 13] else "left")
        
    r_idx = 2
    for _, r in df_rec.iterrows():
        fecha_str = r['Fecha'].strftime('%Y-%m-%d') if pd.notna(r['Fecha']) else ''
        ws4.append([
            fecha_str, r['Cuenta'], r['GrupoTienda'], r['TipoGasto'], r['Plataforma'], r['TipoDoc'],
            r['Concepto'], r['Debe'], r['Haber'], r['Neto'], r['SaldoAcumulado'], r['MvOrigen'],
            r.get('ArchivoOrigen', '')
        ])
        
        ws4.cell(row=r_idx, column=1).alignment = Alignment(horizontal="center")
        ws4.cell(row=r_idx, column=3).alignment = Alignment(horizontal="center")
        ws4.cell(row=r_idx, column=3).font = font_bold
        ws4.cell(row=r_idx, column=4).alignment = Alignment(horizontal="center")
        ws4.cell(row=r_idx, column=6).alignment = Alignment(horizontal="center")
        ws4.cell(row=r_idx, column=12).alignment = Alignment(horizontal="center")
        ws4.cell(row=r_idx, column=13).alignment = Alignment(horizontal="center")
        
        for c in range(8, 12):
            ws4.cell(row=r_idx, column=c).number_format = '$ #,##0.00'
            
        for c in range(1, 14):
            ws4.cell(row=r_idx, column=c).font = font_regular if c != 3 else font_bold
            ws4.cell(row=r_idx, column=c).border = thin_border
            
        r_idx += 1
        
    # Aplicar anchos y formato visual
    aplicar_estilos_excel(wb)
    
    # Guardar libro Excel (si no está bloqueado por el usuario en Excel)
    try:
        wb.save(ruta_archivo_salida)
        print(f"[OK] Archivo Excel analítico guardado con éxito en: {ruta_archivo_salida}")
    except Exception as e_save:
        print(f"[AVISO] No se pudo guardar el Excel consolidado de gastos ({e_save}). Continuando con la generación del JSON...")
    
    # Generar JSON de datos estructurado (Variante A)
    ruta_archivo_json = os.path.join(os.path.dirname(ruta_archivo_salida), "gastos_servicios.json")
    generar_json_gastos_servicios(df_rec, ruta_archivo_json, duplicados_removidos=duplicados_removidos)
    
    return ruta_archivo_salida, len(df_rec)
