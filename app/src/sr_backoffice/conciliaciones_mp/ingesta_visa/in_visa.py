import os
import sys
import pandas as pd
from datetime import datetime
from pathlib import Path

from sr_backoffice.conciliaciones_mp.ingesta_visa.in_pdf_visa import extraer_dataframe_pdfs_visa
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def guardar_reporte_filtrado(df_data, file_path, title_text, sin_titulos=False):
    """
    Genera un archivo Excel premium con una sola hoja conteniendo el detalle
    de los movimientos pasados en df_data, con totales abajo.
    """
    print(f"Generando reporte en: {file_path}...")
    wb = Workbook()
    
    # Trabajamos sobre la primera hoja activa
    ws = wb.active
    ws.title = "Detalle MP"
    ws.views.sheetView[0].showGridLines = True
    
    font_family = "Segoe UI"
    
    # Paleta de colores: Slate Blue / Mercado Pago cyan (#009EE3)
    primary_color = "009EE3"
    primary_fill = PatternFill(start_color=primary_color, end_color=primary_color, fill_type="solid")
    zebra_fill = PatternFill(start_color="F0FAFE", end_color="F0FAFE", fill_type="solid") # Celeste muy sutil
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    # Fuentes
    title_font = Font(name=font_family, size=16, bold=True, color=primary_color)
    subtitle_font = Font(name=font_family, size=10, italic=True, color="595959")
    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    data_font = Font(name=font_family, size=11, color="000000")
    total_label_font = Font(name=font_family, size=11, bold=True, color=primary_color)
    total_value_font = Font(name=font_family, size=11, bold=True, color="000000")
    
    # Alineaciones
    left_align = Alignment(horizontal="left", vertical="center")
    right_align = Alignment(horizontal="right", vertical="center")
    center_align = Alignment(horizontal="center", vertical="center")
    
    # Bordes
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    double_bottom_border = Border(
        top=Side(style='thin', color=primary_color),
        bottom=Side(style='double', color=primary_color)
    )

    currency_fmt = '$#,##0.00'
    date_fmt = 'yyyy-mm-dd'
    
    # ----------------------------------------------------
    # DISEÑO DE CABECERA Y TABLA
    # ----------------------------------------------------
    start_row = 1 if sin_titulos else 5
    
    if not sin_titulos:
        ws.cell(row=2, column=1, value=title_text).font = title_font
        ws.cell(row=3, column=1, value="Listado ordenado por Tipo de Gasto y Fecha").font = subtitle_font
    
    # Cabeceras de la tabla
    headers = ["Banco", "Fecha", "Comprobante", "TipoGasto", "Pesos ($)", "Dólares (U$S)"]
    for c_idx, head in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=head)
        cell.font = header_font
        cell.fill = primary_fill
        cell.alignment = center_align
        cell.border = thin_border
        
    # Escribir filas de datos
    data_start_row = start_row + 1
    for r_idx, (_, row) in enumerate(df_data.iterrows(), data_start_row):
        c_fill = zebra_fill if r_idx % 2 == 0 else white_fill
        
        # Fecha en formato datetime para Excel
        fecha_dt = datetime.strptime(str(row["Fecha"]).split()[0], "%Y-%m-%d").date()
        
        c_banco = ws.cell(row=r_idx, column=1, value=row["Banco"])
        c_fecha = ws.cell(row=r_idx, column=2, value=fecha_dt)
        c_comp = ws.cell(row=r_idx, column=3, value=row["Comprobante"])
        c_gasto = ws.cell(row=r_idx, column=4, value=row["TipoGasto"])
        c_pesos = ws.cell(row=r_idx, column=5, value=float(row["Pesos"]))
        c_dolares = ws.cell(row=r_idx, column=6, value=float(row["Dolares"]))
        
        c_fecha.number_format = date_fmt
        c_pesos.number_format = currency_fmt
        c_dolares.number_format = currency_fmt
        
        c_banco.alignment = left_align
        c_fecha.alignment = center_align
        c_comp.alignment = center_align
        c_gasto.alignment = left_align
        c_pesos.alignment = right_align
        c_dolares.alignment = right_align
        
        for c_idx in range(1, 7):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = data_font
            cell.fill = c_fill
            cell.border = thin_border
            
    tot_row = data_start_row + len(df_data)
    
    # Fila de totales
    ws.cell(row=tot_row, column=1, value="Total").font = total_label_font
    ws.cell(row=tot_row, column=1).alignment = left_align
    ws.cell(row=tot_row, column=2, value="").font = total_value_font
    ws.cell(row=tot_row, column=3, value="").font = total_value_font
    
    ws.cell(row=tot_row, column=4, value=f"{len(df_data)} transacciones").font = Font(name=font_family, size=11, italic=True, color="595959")
    ws.cell(row=tot_row, column=4).alignment = left_align
    
    c_tot_pesos = ws.cell(row=tot_row, column=5, value=f"=SUM(E{data_start_row}:E{tot_row-1})")
    c_tot_pesos.font = total_value_font
    c_tot_pesos.number_format = currency_fmt
    c_tot_pesos.alignment = right_align
    
    c_tot_dolares = ws.cell(row=tot_row, column=6, value=f"=SUM(F{data_start_row}:F{tot_row-1})")
    c_tot_dolares.font = total_value_font
    c_tot_dolares.number_format = currency_fmt
    c_tot_dolares.alignment = right_align
    
    for c_idx in range(1, 7):
        cell = ws.cell(row=tot_row, column=c_idx)
        cell.border = double_bottom_border
        
    # Auto-ajuste de columnas
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if not sin_titulos and cell.row < 5:
                continue
            if cell.value:
                val_str = str(cell.value)
                if val_str.startswith('='):
                    max_len = max(max_len, 12)
                elif isinstance(cell.value, datetime) or hasattr(cell.value, 'strftime'):
                    max_len = max(max_len, 10)
                else:
                    max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    ws.row_dimensions[start_row].height = 25
    for r in range(data_start_row, tot_row + 1):
        ws.row_dimensions[r].height = 20
        
    wb.save(file_path)
    print(f"Reporte guardado con éxito en: {os.path.basename(file_path)}")


def clasificar_movimientos_visa(df_raw: pd.DataFrame) -> dict:
    """
    Procesa y clasifica un DataFrame de movimientos de Visa en memoria,
    separando en envíos (Andreani/Envia), gastos varios de Mercado Pago y movimientos normales.
    Retorna a dictionary with DataFrames in memory.
    """
    if df_raw.empty:
        return {'df_envios': pd.DataFrame(), 'df_varios': pd.DataFrame(), 'df_normales': pd.DataFrame(), 'df_completo': pd.DataFrame()}

    df = df_raw.copy()
    if 'Pesos ($)' in df.columns:
        df = df.rename(columns={'Pesos ($)': 'Pesos', 'Dólares (U$S)': 'Dolares'})

    import re
    if 'Categoría' not in df.columns:
        df['Categoría'] = 'VARIOS'

    mask_mp = df['Categoría'].astype(str).str.upper().isin(['ANDREANI', 'ENVIA', 'MERCADO PAGO'])
    df_filtered = df[mask_mp].copy()
    df_normales = df[~mask_mp].copy()

    tipo_gasto_list = []
    for _, row in df_filtered.iterrows():
        cat = str(row['Categoría']).upper()
        det = str(row['Detalle']) if 'Detalle' in row else ''
        if cat == 'ANDREANI':
            tipo_gasto_list.append('ANDREANI')
        elif cat == 'ENVIA':
            tipo_gasto_list.append('ENVIA')
        else:
            tipo_gasto_list.append(re.sub(r'^MERPAGO\*', '', det, flags=re.IGNORECASE).strip())

    df_filtered['TipoGasto'] = tipo_gasto_list
    mask_envios = df_filtered['TipoGasto'].astype(str).str.upper().isin(['ANDREANI', 'ENVIA'])
    df_envios = df_filtered[mask_envios].copy()
    df_varios = df_filtered[~mask_envios].copy()

    if not df_envios.empty and 'Banco' in df_envios.columns and 'Fecha' in df_envios.columns:
        df_envios = df_envios.sort_values(by=['TipoGasto', 'Banco', 'Fecha']).reset_index(drop=True)
    if not df_varios.empty and 'Banco' in df_varios.columns and 'Fecha' in df_varios.columns:
        df_varios = df_varios.sort_values(by=['Banco', 'Fecha']).reset_index(drop=True)

    return {
        'df_envios': df_envios,
        'df_varios': df_varios,
        'df_normales': df_normales,
        'df_completo': df_filtered
    }

def procesar_visa_mp(mes: str, anio: str):
    """
    Ingesta los movimientos de Visa para el mes/año (desde los PDFs en memoria o desde VISA_Extraido.xlsx),
    los clasifica y retorna las clasificaciones en memoria.
    """
    df_raw, _ = extraer_dataframe_pdfs_visa(mes, anio)

    if df_raw.empty:
        clas_dir = obtener_ruta('visa_clasificados')
        input_excel = os.path.join(clas_dir, f"{anio}-{str(mes).zfill(2)}-VISA_Extraido.xlsx")
        if not os.path.exists(input_excel):
            movs_dir = obtener_ruta('movs_visa')
            input_excel = os.path.join(movs_dir, f"{anio}-{str(mes).zfill(2)}-VISA_Extraido.xlsx")
        if os.path.exists(input_excel):
            try:
                df_raw = pd.read_excel(input_excel, sheet_name="Todos los Movimientos", header=4)
            except Exception:
                pass

    return clasificar_movimientos_visa(df_raw)

def main():
    if len(sys.argv) >= 3:
        procesar_visa_mp(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python entrada_leer_visa.py <MM> <AAAA>")
    
    output_envios = os.path.join(clas_dir, f"{anio}-{mes}-VISA_MP_Envios.xlsx")
    output_varios = os.path.join(clas_dir, f"{anio}-{mes}-VISA_MP_Varios.xlsx")
    
    if not os.path.exists(input_excel):
        print(f"[ERROR] No se pudo encontrar el archivo origen: {input_excel}")
        print("Asegurate de haber ejecutado el script 'extraer_movs_visa.py' primero.")
        sys.exit(1)
        
    print(f"Leyendo movimientos consolidados desde {os.path.basename(input_excel)}...")
    
    try:
        # Cargamos la hoja de todos los movimientos (cabecera en fila 5, índice 4)
        df = pd.read_excel(input_excel, sheet_name="Todos los Movimientos", header=4)
        # Normalizamos los nombres de las columnas para los cálculos
        df = df.rename(columns={
            'Pesos ($)': 'Pesos',
            'Dólares (U$S)': 'Dolares'
        })
    except Exception as e:
        print(f"[ERROR] Error al abrir el archivo Excel: {e}")
        sys.exit(1)
        
    if df.empty:
        print("[ALERTA] El archivo de origen está vacío o no contiene la hoja 'Todos los Movimientos'.")
        sys.exit(0)
        
    # Filtrar según la columna Categoría que definimos en extraer_movs_visa
    # Incluye "Andreani", "Envia" y "Mercado Pago"
    df_filtered = df[df['Categoría'].astype(str).str.upper().isin(['ANDREANI', 'ENVIA', 'MERCADO PAGO'])].copy()
    
    # Asignar o limpiar la columna TipoGasto para separar envíos y gastos varios
    import re
    tipo_gasto_list = []
    for _, row in df_filtered.iterrows():
        cat = str(row['Categoría']).upper()
        det = str(row['Detalle'])
        if cat == 'ANDREANI':
            tipo_gasto_list.append('ANDREANI')
        elif cat == 'ENVIA':
            tipo_gasto_list.append('ENVIA')
        else:
            # Limpiar prefijo MERPAGO* si existe
            tipo_gasto_list.append(re.sub(r'^MERPAGO\*', '', det, flags=re.IGNORECASE).strip())
            
    df_filtered['TipoGasto'] = tipo_gasto_list
    
    # Separar en Envíos (ANDREANI o ENVIA) y Varios (el resto)
    mask_envios = df_filtered['TipoGasto'].astype(str).str.upper().isin(['ANDREANI', 'ENVIA'])
    df_envios = df_filtered[mask_envios].copy()
    df_varios = df_filtered[~mask_envios].copy()
    
    # Ordenar los dataframes según los requerimientos específicos de cada reporte
    df_envios = df_envios.sort_values(by=['TipoGasto', 'Banco', 'Fecha']).reset_index(drop=True)
    df_varios = df_varios.sort_values(by=['Banco', 'Fecha']).reset_index(drop=True)
    
    print(f"Total movimientos MP detectados: {len(df_filtered)}")
    print(f" -> Envíos (ANDREANI / ENVIA): {len(df_envios)}")
    print(f" -> Varios (resto): {len(df_varios)}")
    
    # Generar ambos archivos de salida Excel con el diseño premium
    guardar_reporte_filtrado(df_envios, output_envios, "DETALLE DE ENVÍOS MP (VISA)", sin_titulos=True)
    guardar_reporte_filtrado(df_varios, output_varios, "DETALLE DE GASTOS VARIOS MP (VISA)", sin_titulos=False)
    
    # Limpiar el reporte consolidado anterior de envíos si existía para evitar archivos viejos
    old_envios_file = os.path.join(movs_dir, "Movimientos_Visa_Envios.xlsx")
    if os.path.exists(old_envios_file):
        try:
            os.remove(old_envios_file)
        except:
            pass
            
    print("\n====================================================")
    print("PROCESO TERMINADO CON ÉXITO")
    print("Se han generado los dos archivos correspondientes:")
    print(f"1. Envíos: {output_envios}")
    print(f"2. Varios: {output_varios}")
    print("====================================================")

if __name__ == "__main__":
    main()
