import os
import sys
from pathlib import Path

import logging
import re
import pypdf
import pandas as pd
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Silenciar las advertencias (warnings) internas de pypdf sobre PDFs mal formados por el banco
logging.getLogger("pypdf").setLevel(logging.ERROR)

# Mapeo de meses en español a números de mes
MESES_MAP = {
    "enero": "01", "ene": "01",
    "febrero": "02", "feb": "02",
    "marzo": "03", "mar": "03",
    "abril": "04", "abr": "04",
    "mayo": "05", "may": "05",
    "junio": "06", "jun": "06",
    "julio": "07", "jul": "07",
    "agosto": "08", "ago": "08",
    "septiembre": "09", "setiembre": "09", "setiem": "09", "sep": "09", "set": "09",
    "octubre": "10", "oct": "10",
    "noviembre": "11", "nov": "11",
    "diciembre": "12", "dic": "12"
}

def clean_amount(val_str):
    if not val_str:
        return 0.0
    val_str = val_str.strip()
    is_neg = val_str.startswith('-') or val_str.endswith('-')
    clean_str = val_str.lstrip('-').rstrip('-').replace('.', '').replace(',', '.')
    try:
        val = float(clean_str)
        return -val if is_neg else val
    except ValueError:
        return 0.0

def parse_comafi_pdf(pdf_path, bank_name):
    print(f"[{bank_name.upper()}] Procesando {os.path.basename(pdf_path)}...")
    movements = []
    
    try:
        with open(pdf_path, "rb") as f:
            reader = pypdf.PdfReader(f)
            for page_num, page in enumerate(reader.pages):
                text = page.extract_text()
                lines = text.split("\n")
                
                for line in lines:
                    m = re.match(r"^\s*(\d{2})\.(\d{2})\.(\d{2})\b", line)
                    if not m:
                        continue
                    
                    day, month, year = m.groups()
                    fecha_str = f"20{year}-{month}-{day}"
                    
                    rest = line[m.end():]
                    
                    comp_m = re.search(r"^\s*(\d{6})\*?", rest)
                    if comp_m:
                        comprobante = comp_m.group(1)
                        rest_after_comp = rest[comp_m.end():]
                    else:
                        comprobante = ""
                        rest_after_comp = rest
                    
                    amount_matches = list(re.finditer(r"\b\d+(?:\.\d{3})*,\d{2}-?\b", rest_after_comp))
                    
                    pesos_val = 0.0
                    dolares_val = 0.0
                    detail = rest_after_comp.strip()
                    
                    if amount_matches:
                        original_matches = []
                        for am in amount_matches:
                            start_pos = m.end() + (comp_m.end() if comp_m else 0) + am.start()
                            original_matches.append((start_pos, am.group(0)))
                        
                        col_amounts = [x for x in original_matches if x[0] >= 80]
                        
                        pesos_str = None
                        dolares_str = None
                        
                        for pos, val_str in col_amounts:
                            if pos >= 105:
                                dolares_str = val_str
                            else:
                                pesos_str = val_str
                        
                        if pesos_str:
                            pesos_val = clean_amount(pesos_str)
                        if dolares_str:
                            dolares_val = clean_amount(dolares_str)
                            
                        if col_amounts:
                            first_col_pos = col_amounts[0][0]
                            first_col_pos_in_rest = first_col_pos - m.end() - (comp_m.end() if comp_m else 0)
                            detail = rest_after_comp[:first_col_pos_in_rest].strip()
                    
                    detail = re.sub(r'\s+\$\s*$', '', detail).strip()
                    
                    if "TOTAL CONSUMOS DE" in detail.upper() or "SALDO ANTERIOR" in detail.upper() or "SALDO ACTUAL" in detail.upper():
                        continue
                        
                    detail_upper = detail.upper()
                    if "ANDREANI" in detail_upper:
                        categoria = "Andreani"
                    elif "ENVIA" in detail_upper:
                        categoria = "Envia"
                    elif "MERPAGO" in detail_upper:
                        categoria = "Mercado Pago"
                    else:
                        categoria = "Varios"

                    movements.append({
                        "Banco": bank_name,
                        "Fecha": fecha_str,
                        "Comprobante": comprobante,
                        "Detalle": detail,
                        "Categoría": categoria,
                        "Pesos": pesos_val,
                        "Dolares": dolares_val
                    })
    except Exception as e:
        print(f"[ERROR {bank_name.upper()}] Error en {pdf_path}: {e}")
        
    print(f"[{bank_name.upper()}] Extraídos {len(movements)} movimientos de Visa.")
    return movements

def parse_rio_pdf(pdf_path, bank_name, anio, mes):
    print(f"[{bank_name.upper()}] Procesando {os.path.basename(pdf_path)}...")
    movements = []
    
    current_year = anio
    current_month = mes
    
    try:
        with open(pdf_path, "rb") as f:
            reader = pypdf.PdfReader(f)
            for page_num, page in enumerate(reader.pages):
                text = page.extract_text()
                lines = text.split("\n")
                
                for line in lines:
                    if len(line) < 25:
                        continue
                    
                    day_str = line[11:13]
                    if not day_str.isdigit():
                        continue
                    
                    day = int(day_str)
                    
                    group_label = line[0:11].strip()
                    if group_label:
                        clean_label = re.sub(r'[^\w\s]', '', group_label).strip()
                        label_m = re.match(r"^(\d{2,4})\s+([a-zA-ZáéíóúÁÉÍÓÚ]+)$", clean_label)
                        if label_m:
                            yy, mes_nombre = label_m.groups()
                            current_year = f"20{yy}" if len(yy) == 2 else yy
                            mes_key = mes_nombre.lower()
                            if mes_key in MESES_MAP:
                                current_month = MESES_MAP[mes_key]
                            else:
                                for m_prefix, m_num in MESES_MAP.items():
                                    if mes_key.startswith(m_prefix) or m_prefix.startswith(mes_key):
                                        current_month = m_num
                                        break
                        else:
                            clean_lower = clean_label.lower()
                            for m_name, m_num in MESES_MAP.items():
                                if m_name in clean_lower:
                                    current_month = m_num
                                    break
                    
                    fecha_str = f"{current_year}-{current_month}-{day_str}"
                    
                    comprobante = line[14:20].strip()
                    comprobante = re.sub(r'\D', '', comprobante)
                    
                    flag = line[21].strip()
                    rest_after_comp = line[24:]
                    
                    amount_matches = list(re.finditer(r"\b\d+(?:\.\d{3})*,\d{2}-?\b", rest_after_comp))
                    
                    pesos_val = 0.0
                    dolares_val = 0.0
                    detail = rest_after_comp.strip()
                    
                    if amount_matches:
                        original_matches = []
                        for am in amount_matches:
                            start_pos = 24 + am.start()
                            original_matches.append((start_pos, am.group(0)))
                        
                        col_amounts = [x for x in original_matches if x[0] >= 80]
                        
                        pesos_str = None
                        dolares_str = None
                        
                        for pos, val_str in col_amounts:
                            if pos >= 105:
                                dolares_str = val_str
                            else:
                                pesos_str = val_str
                                
                        if pesos_str:
                            pesos_val = clean_amount(pesos_str)
                        if dolares_str:
                            dolares_val = clean_amount(dolares_str)
                            
                        if col_amounts:
                            first_col_pos = col_amounts[0][0]
                            first_col_pos_in_rest = first_col_pos - 24
                            detail = rest_after_comp[:first_col_pos_in_rest].strip()
                    
                    detail = re.sub(r'\s+\$\s*$', '', detail).strip()
                    
                    if "TOTAL CONSUMOS DE" in detail.upper() or "SALDO ANTERIOR" in detail.upper() or "SALDO ACTUAL" in detail.upper():
                        continue
                        
                    detail_upper = detail.upper()
                    if "ANDREANI" in detail_upper:
                        categoria = "Andreani"
                    elif "ENVIA" in detail_upper:
                        categoria = "Envia"
                    elif "MERPAGO" in detail_upper:
                        categoria = "Mercado Pago"
                    else:
                        categoria = "Varios"

                    movements.append({
                        "Banco": bank_name,
                        "Fecha": fecha_str,
                        "Comprobante": comprobante,
                        "Detalle": detail,
                        "Categoría": categoria,
                        "Pesos": pesos_val,
                        "Dolares": dolares_val
                    })
    except Exception as e:
        print(f"[ERROR {bank_name.upper()}] Error en {pdf_path}: {e}")
        
    print(f"[{bank_name.upper()}] Extraídos {len(movements)} movimientos de Visa.")
    return movements

def parse_galicia_pdf(pdf_path, bank_name, anio, mes):
    print(f"[{bank_name.upper()}] Procesando {os.path.basename(pdf_path)}...")
    movements = []
    
    try:
        with open(pdf_path, "rb") as f:
            reader = pypdf.PdfReader(f)
            for page_num, page in enumerate(reader.pages):
                text = page.extract_text()
                if not text:
                    continue
                lines = text.split("\n")
                
                for line in lines:
                    m = re.match(r"^\s*(\d{2})-(\d{2})-(\d{2})\b", line)
                    if not m:
                        continue
                    
                    day, month, year = m.groups()
                    fecha_str = f"20{year}-{month}-{day}"
                    
                    rest = line[m.end():].strip()
                    
                    # Detectar si la línea corresponde a moneda extranjera (USD / U$S)
                    is_usd = bool(re.search(r"(?:USD|U\$S)", rest, re.IGNORECASE))
                    
                    # Limpiar flags de referencia iniciales de Galicia ('K ', '* ', 'F ')
                    clean_rest = re.sub(r"^[K\*F]\s+", "", rest)
                    
                    amounts = list(re.finditer(r"-?\d+(?:\.\d{3})*,\d{2}-?", clean_rest))
                    pesos_val = 0.0
                    dolares_val = 0.0
                    comprobante = ""
                    detail = clean_rest
                    
                    if amounts:
                        final_amt_match = amounts[-1]
                        final_amt_str = final_amt_match.group(0)
                        amt_val = clean_amount(final_amt_str)
                        
                        if is_usd:
                            dolares_val = amt_val
                        else:
                            pesos_val = amt_val
                            
                        text_before_amt = clean_rest[:final_amt_match.start()].strip()
                        
                        # Comprobante de 6 dígitos que precede al monto final
                        comp_match = re.search(r"\b(\d{6})\b\s*$", text_before_amt)
                        if comp_match:
                            comprobante = comp_match.group(1)
                            detail = text_before_amt[:comp_match.start()].strip()
                        else:
                            detail = text_before_amt
                            
                    detail = re.sub(r"\s+[\$]\s*$", "", detail).strip()
                    if is_usd:
                        detail = re.sub(r"\s+[a-zA-Z0-9]*USD\s+[\d\.,]+", "", detail, flags=re.IGNORECASE).strip()
                    detail = re.sub(r"\s+", " ", detail).strip()
                    
                    if "TOTAL CONSUMOS DE" in detail.upper() or "SALDO ANTERIOR" in detail.upper() or "SALDO ACTUAL" in detail.upper() or "TOTAL A PAGAR" in detail.upper():
                        continue
                        
                    detail_upper = detail.upper()
                    if "ANDREANI" in detail_upper:
                        categoria = "Andreani"
                    elif "ENVIA" in detail_upper:
                        categoria = "Envia"
                    elif "MERPAGO" in detail_upper:
                        categoria = "Mercado Pago"
                    else:
                        categoria = "Varios"
                        
                    movements.append({
                        "Banco": bank_name,
                        "Fecha": fecha_str,
                        "Comprobante": comprobante,
                        "Detalle": detail,
                        "Categoría": categoria,
                        "Pesos": pesos_val,
                        "Dolares": dolares_val
                    })
    except Exception as e:
        print(f"[ERROR {bank_name.upper()}] Error en {pdf_path}: {e}")
        
    print(f"[{bank_name.upper()}] Extraídos {len(movements)} movimientos de Visa.")
    return movements

def parse_nacion_pdf(pdf_path, bank_name, anio, mes):
    print(f"[{bank_name.upper()}] Procesando {os.path.basename(pdf_path)}...")
    movements = []
    
    try:
        with open(pdf_path, "rb") as f:
            reader = pypdf.PdfReader(f)
            for page_num, page in enumerate(reader.pages):
                text = page.extract_text()
                if not text:
                    continue
                lines = text.split("\n")
                
                for line in lines:
                    m = re.match(r"^\s*(\d{2})/(\d{2})/(\d{4})\b", line)
                    if not m:
                        continue
                    
                    day, month, year = m.groups()
                    fecha_str = f"{year}-{month}-{day}"
                    
                    rest = line[m.end():].strip()
                    
                    amounts = list(re.finditer(r"-?\d+(?:\.\d{3})*,\d{2}-?", rest))
                    if not amounts:
                        continue
                        
                    final_amt_match = amounts[-1]
                    final_amt_str = final_amt_match.group(0)
                    amt_val = clean_amount(final_amt_str)
                    
                    text_before_amt = rest[:final_amt_match.start()].strip()
                    
                    # Formato Nación: [COMERCIO] [CUPÓN 4-6 DÍGITOS] [AUTORIZACIÓN / LIQUIDACIÓN 8-16 DÍGITOS]
                    comp_match = re.search(r"\b(\d{4,6})\s+(\d{8,16})\s*$", text_before_amt)
                    if comp_match:
                        comprobante = comp_match.group(1)
                        detail = text_before_amt[:comp_match.start()].strip()
                    else:
                        comp_alt = re.search(r"\b(\d{4,6})\b\s*$", text_before_amt)
                        if comp_alt:
                            comprobante = comp_alt.group(1)
                            detail = text_before_amt[:comp_alt.start()].strip()
                        else:
                            comprobante = ""
                            detail = text_before_amt
                            
                    detail = re.sub(r"\s+", " ", detail).strip()
                    
                    if "TOTAL CONSUMOS" in detail.upper() or "SALDO ANTERIOR" in detail.upper() or "SALDO ACTUAL" in detail.upper():
                        continue
                        
                    detail_upper = detail.upper()
                    if "ANDREANI" in detail_upper:
                        categoria = "Andreani"
                    elif "ENVIA" in detail_upper:
                        categoria = "Envia"
                    elif "MERPAGO" in detail_upper:
                        categoria = "Mercado Pago"
                    else:
                        categoria = "Varios"
                        
                    movements.append({
                        "Banco": bank_name,
                        "Fecha": fecha_str,
                        "Comprobante": comprobante,
                        "Detalle": detail,
                        "Categoría": categoria,
                        "Pesos": amt_val,
                        "Dolares": 0.0
                    })
    except Exception as e:
        print(f"[ERROR {bank_name.upper()}] Error en {pdf_path}: {e}")
        
    print(f"[{bank_name.upper()}] Extraídos {len(movements)} movimientos de Visa.")
    return movements

def parse_pdf_dynamic(pdf_path, bank_name, anio, mes):
    # 1. Identificar por el nombre del banco (extraído del nombre del archivo)
    bank_clean = bank_name.lower()
    if "comafi" in bank_clean:
        return parse_comafi_pdf(pdf_path, bank_name)
    elif "rio" in bank_clean or "santander" in bank_clean:
        return parse_rio_pdf(pdf_path, bank_name, anio, mes)
    elif "galicia" in bank_clean:
        return parse_galicia_pdf(pdf_path, bank_name, anio, mes)
    elif "nacion" in bank_clean:
        return parse_nacion_pdf(pdf_path, bank_name, anio, mes)

    # 2. Si no es concluyente por el nombre del archivo, leer el PDF
    text = ""
    try:
        with open(pdf_path, "rb") as f:
            reader = pypdf.PdfReader(f)
            # Analizar hasta las primeras 2 páginas para detectar el banco
            for page in reader.pages[:2]:
                text += page.extract_text() or ""
    except Exception as e:
        print(f"[ERROR] No se pudo leer el archivo PDF {pdf_path}: {e}")
        return []

    text_upper = text.upper()
    
    # Heurística 1: Buscar palabras clave específicas de los bancos con límites de palabra (\b)
    # para evitar falsos positivos con palabras como "ANTERIOR" o "CONTRARIO".
    if "COMAFI" in text_upper:
        return parse_comafi_pdf(pdf_path, bank_name)
    elif "SANTANDER" in text_upper or re.search(r"\bRIO\b", text_upper) or re.search(r"\bBSR\b", text_upper):
        return parse_rio_pdf(pdf_path, bank_name, anio, mes)
    elif "GALICIA" in text_upper:
        return parse_galicia_pdf(pdf_path, bank_name, anio, mes)
    elif "NACION" in text_upper or "CORP NACIÓN" in text_upper or "BANCO DE LA NACION" in text_upper:
        return parse_nacion_pdf(pdf_path, bank_name, anio, mes)
        
    # Heurística 2: Buscar patrones de fecha típicos
    if re.search(r"\b\d{2}\.\d{2}\.\d{2}\b", text_upper):
        return parse_comafi_pdf(pdf_path, bank_name)
    elif re.search(r"\b\d{2}-\d{2}-\d{2}\b", text_upper):
        return parse_galicia_pdf(pdf_path, bank_name, anio, mes)
    elif re.search(r"\b\d{2}/\d{2}/\d{4}\b", text_upper):
        return parse_nacion_pdf(pdf_path, bank_name, anio, mes)
        
    # Heurística 3: Intentar parsers en orden
    print(f"[AVISO] No se detectó formato claro en {os.path.basename(pdf_path)}. Intentando métodos...")
    for parser_fn in [
        lambda: parse_comafi_pdf(pdf_path, bank_name),
        lambda: parse_rio_pdf(pdf_path, bank_name, anio, mes),
        lambda: parse_galicia_pdf(pdf_path, bank_name, anio, mes),
        lambda: parse_nacion_pdf(pdf_path, bank_name, anio, mes)
    ]:
        movs = parser_fn()
        if movs:
            return movs
    return []

def extract_period_dates(pdf_path, bank_name, anio, mes):
    text = ""
    try:
        with open(pdf_path, "rb") as f:
            reader = pypdf.PdfReader(f)
            if reader.pages:
                text = reader.pages[0].extract_text() or ""
    except Exception as e:
        print(f"[ERROR] No se pudo leer {pdf_path} para extraer plazos: {e}")
        return {}

    text_upper = text.upper()
    bank_clean = bank_name.lower()
    is_comafi = "comafi" in bank_clean or "COMAFI" in text_upper or re.search(r"\b\d{2}\.\d{2}\.\d{2}\b", text_upper)
    is_galicia = "galicia" in bank_clean or "GALICIA" in text_upper
    is_nacion = "nacion" in bank_clean or "NACION" in text_upper or "CORP NACIÓN" in text_upper or "BANCO DE LA NACION" in text_upper
    
    dates = {
        "cierre_anterior": "-",
        "vto_anterior": "-",
        "cierre_actual": "-",
        "vencimiento": "-"
    }
    
    MONTH_REGEX = r"(?:ene|feb|mar|abr|may|jun|jul|ago|sep|set|oct|nov|dic)[a-zA-Z]*"
    
    try:
        if is_galicia:
            dates_g = re.findall(r"\b\d{2}-[a-zA-Z]{3}-\d{2}\b", text)
            if len(dates_g) >= 4:
                dates["cierre_anterior"] = dates_g[0]
                dates["vto_anterior"] = dates_g[1]
                dates["cierre_actual"] = dates_g[2]
                dates["vencimiento"] = dates_g[3]
        elif is_nacion:
            m_ant = re.search(r"Cierre Anterior:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
            if m_ant:
                dates["cierre_anterior"] = m_ant.group(1)
            m_vto_ant = re.search(r"Vencimiento Anterior:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
            if m_vto_ant:
                dates["vto_anterior"] = m_vto_ant.group(1)
            m_act = re.search(r"Estado de Cuenta al:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
            if m_act:
                dates["cierre_actual"] = m_act.group(1)
            m_vto = re.search(r"Vencimiento Actual:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
            if m_vto:
                dates["vencimiento"] = m_vto.group(1)
        elif is_comafi:
            m_actual = re.search(r"CIERRE ACTUAL:\s*(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", text, re.IGNORECASE)
            if m_actual:
                dates["cierre_actual"] = m_actual.group(1)
                
            m_ant = re.search(r"CIERRE ANTERIOR\s+(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", text, re.IGNORECASE)
            if m_ant:
                dates["cierre_anterior"] = m_ant.group(1)
                
            m_vto_ant = re.search(r"VTO\.ANTERIOR\s+(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", text, re.IGNORECASE)
            if m_vto_ant:
                dates["vto_anterior"] = m_vto_ant.group(1)
                
            lines = text.split("\n")
            for idx, line in enumerate(lines):
                if "VENCIMIENTO" in line and idx + 1 < len(lines):
                    m_v = re.search(r"(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", lines[idx+1], re.IGNORECASE)
                    if m_v:
                        dates["vencimiento"] = m_v.group(1)
                        break
        else:
            m_act_vto = re.search(r"CIERRE\s+(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})\s*VENCIMIENTO\s+(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", text, re.IGNORECASE)
            if m_act_vto:
                dates["cierre_actual"] = m_act_vto.group(1)
                dates["vencimiento"] = m_act_vto.group(2)
                
            m_ant = re.search(r"Cierre Ant\.:\s*(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", text, re.IGNORECASE)
            if m_ant:
                dates["cierre_anterior"] = m_ant.group(1)
                
            m_vto_ant = re.search(r"Vto\. Ant\.:\s*(\d{2}\s+" + MONTH_REGEX + r"\s+\d{2})", text, re.IGNORECASE)
            if m_vto_ant:
                dates["vto_anterior"] = m_vto_ant.group(1)
    except Exception as e:
        print(f"[WARN] Error al procesar regex de plazos: {e}")
        
    return dates

def crear_excel_premium(all_movements, bank_dates, out_path):
    print(f"Generando Excel premium en: {out_path}...")
    wb = Workbook()
    
    font_family = "Segoe UI"
    
    # Fuentes
    title_font = Font(name=font_family, size=16, bold=True, color="1F4E78")
    subtitle_font = Font(name=font_family, size=10, italic=True, color="595959")
    header_font = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    data_font = Font(name=font_family, size=11, color="000000")
    total_label_font = Font(name=font_family, size=11, bold=True, color="1F4E78")
    total_value_font = Font(name=font_family, size=11, bold=True, color="000000")
    kpi_title_font = Font(name=font_family, size=9, bold=True, color="595959")
    kpi_value_font = Font(name=font_family, size=18, bold=True, color="1F4E78")
    
    # Rellenos (Fills)
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F6F9", end_color="F2F6F9", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    kpi_fill = PatternFill(start_color="EAEFF4", end_color="EAEFF4", fill_type="solid")
    
    # Colores pasteles para bancos dinámicos
    pastel_colors = [
        "E9F0E8",  # Verde claro
        "FCEAEB",  # Rojo/Rosa claro
        "EAEFF4",  # Azul/Gris claro
        "FFF2CC",  # Amarillo claro
        "F3E6F5",  # Púrpura claro
        "E0F7FA",  # Cian claro
        "FFE0B2",  # Naranja claro
    ]
    
    # Alineaciones
    left_align = Alignment(horizontal="left", vertical="center")
    right_align = Alignment(horizontal="right", vertical="center")
    center_align = Alignment(horizontal="center", vertical="center")
    kpi_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Bordes
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    double_bottom_border = Border(
        top=Side(style='thin', color='1F4E78'),
        bottom=Side(style='double', color='1F4E78')
    )
    
    kpi_border = Border(
        left=Side(style='medium', color='1F4E78'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    currency_fmt = '$#,##0.00'
    date_fmt = 'yyyy-mm-dd'
    
    # Obtener bancos únicos presentes en los movimientos
    unique_banks = sorted(list(set(m["Banco"] for m in all_movements)))
    if not unique_banks:
        unique_banks = ["Sin Datos"]
        
    bank_fills = {}
    for idx, bank in enumerate(unique_banks):
        color = pastel_colors[idx % len(pastel_colors)]
        bank_fills[bank] = PatternFill(start_color=color, end_color=color, fill_type="solid")
    
    # ----------------------------------------------------
    # HOJA 1: RESUMEN / DASHBOARD
    # ----------------------------------------------------
    ws_res = wb.active
    ws_res.title = "Resumen General"
    ws_res.views.sheetView[0].showGridLines = True
    
    ws_res.cell(row=2, column=2, value="EXTRACCIÓN DE MOVIMIENTOS VISA").font = title_font
    ws_res.cell(row=3, column=2, value="Resumen consolidado de movimientos de tarjetas de crédito Visa corporativas").font = subtitle_font
    
    # KPIs dinámicos para cada banco, seguidos de un total general
    for idx, bank in enumerate(unique_banks):
        col_start = 2 + 3 * idx
        col_end = col_start + 1
        start_let = get_column_letter(col_start)
        end_let = get_column_letter(col_end)
        
        ws_res.merge_cells(f"{start_let}5:{end_let}5")
        ws_res.cell(row=5, column=col_start, value=f"MOVIMIENTOS {bank.upper()}").font = kpi_title_font
        ws_res.cell(row=5, column=col_start).alignment = kpi_align
        ws_res.cell(row=5, column=col_start).fill = kpi_fill
        
        ws_res.merge_cells(f"{start_let}6:{end_let}6")
        bank_count = sum(1 for m in all_movements if m["Banco"] == bank)
        ws_res.cell(row=6, column=col_start, value=bank_count).font = kpi_value_font
        ws_res.cell(row=6, column=col_start).alignment = kpi_align
        ws_res.cell(row=6, column=col_start).fill = kpi_fill
        
        # Borde para celdas fusionadas
        ws_res.cell(row=5, column=col_start).border = kpi_border
        ws_res.cell(row=6, column=col_start).border = kpi_border
        ws_res.cell(row=5, column=col_end).border = thin_border
        ws_res.cell(row=6, column=col_end).border = thin_border
        
    # KPI de Total Consolidado
    col_start = 2 + 3 * len(unique_banks)
    col_end = col_start + 1
    start_let = get_column_letter(col_start)
    end_let = get_column_letter(col_end)
    
    ws_res.merge_cells(f"{start_let}5:{end_let}5")
    ws_res.cell(row=5, column=col_start, value="TOTAL CONSOLIDADO").font = kpi_title_font
    ws_res.cell(row=5, column=col_start).alignment = kpi_align
    ws_res.cell(row=5, column=col_start).fill = kpi_fill
    
    ws_res.merge_cells(f"{start_let}6:{end_let}6")
    ws_res.cell(row=6, column=col_start, value=len(all_movements)).font = kpi_value_font
    ws_res.cell(row=6, column=col_start).alignment = kpi_align
    ws_res.cell(row=6, column=col_start).fill = kpi_fill
    
    ws_res.cell(row=5, column=col_start).border = kpi_border
    ws_res.cell(row=6, column=col_start).border = kpi_border
    ws_res.cell(row=5, column=col_end).border = thin_border
    ws_res.cell(row=6, column=col_end).border = thin_border
    
    # Tabla Resumen Financiero por Entidad (con plazos)
    ws_res.cell(row=9, column=2, value="RESUMEN FINANCIERO POR ENTIDAD").font = Font(name=font_family, size=12, bold=True, color="1F4E78")
    
    res_headers = ["Banco", "Cierre Anterior", "Cierre Actual", "Vencimiento", "Cantidad Movs", "Total Pesos ($)", "Total Dólares (U$S)"]
    for c_idx, head in enumerate(res_headers, 2):
        cell = ws_res.cell(row=10, column=c_idx, value=head)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border
        
    current_row = 11
    for bank in unique_banks:
        bank_movs = [m for m in all_movements if m["Banco"] == bank]
        pesos_tot = sum(m["Pesos"] for m in bank_movs)
        dolares_tot = sum(m["Dolares"] for m in bank_movs)
        dates = bank_dates.get(bank, {"cierre_anterior": "-", "cierre_actual": "-", "vencimiento": "-"})
        
        ws_res.cell(row=current_row, column=2, value=bank).font = data_font
        ws_res.cell(row=current_row, column=3, value=dates.get("cierre_anterior", "-")).font = data_font
        ws_res.cell(row=current_row, column=4, value=dates.get("cierre_actual", "-")).font = data_font
        ws_res.cell(row=current_row, column=5, value=dates.get("vencimiento", "-")).font = data_font
        ws_res.cell(row=current_row, column=6, value=len(bank_movs)).font = data_font
        ws_res.cell(row=current_row, column=7, value=pesos_tot).font = data_font
        ws_res.cell(row=current_row, column=7).number_format = currency_fmt
        ws_res.cell(row=current_row, column=8, value=dolares_tot).font = data_font
        ws_res.cell(row=current_row, column=8).number_format = currency_fmt
        
        for c in range(2, 9):
            cell = ws_res.cell(row=current_row, column=c)
            cell.border = thin_border
            if c in [3, 4, 5]:
                cell.alignment = center_align
            elif c in [6, 7, 8]:
                cell.alignment = right_align
            else:
                cell.alignment = left_align
        current_row += 1
        
    # Fila de Total General de la tabla resumen
    total_row = current_row
    ws_res.cell(row=total_row, column=2, value="Total").font = total_label_font
    ws_res.cell(row=total_row, column=3, value="").font = total_value_font
    ws_res.cell(row=total_row, column=4, value="").font = total_value_font
    ws_res.cell(row=total_row, column=5, value="").font = total_value_font
    ws_res.cell(row=total_row, column=6, value=f"=SUM(F11:F{total_row-1})").font = total_value_font
    ws_res.cell(row=total_row, column=7, value=f"=SUM(G11:G{total_row-1})").font = total_value_font
    ws_res.cell(row=total_row, column=7).number_format = currency_fmt
    ws_res.cell(row=total_row, column=8, value=f"=SUM(H11:H{total_row-1})").font = total_value_font
    ws_res.cell(row=total_row, column=8).number_format = currency_fmt
    
    for c in range(2, 9):
        cell = ws_res.cell(row=total_row, column=c)
        cell.border = double_bottom_border
        if c in [3, 4, 5]:
            cell.alignment = center_align
        elif c in [6, 7, 8]:
            cell.alignment = right_align
        else:
            cell.alignment = left_align
            
    # Listas de detalles por solapa
    detalles_hojas = []
    for bank in unique_banks:
        if bank != "Sin Datos":
            bank_movs = [m for m in all_movements if m["Banco"] == bank]
            detalles_hojas.append((bank, bank_movs, bank_fills[bank]))
            
    # Añadir solapa consolidada
    detalles_hojas.append(("Todos los Movimientos", all_movements, zebra_fill))
    
    headers = ["Banco", "Fecha", "Comprobante", "Detalle", "Categoría", "Pesos ($)", "Dólares (U$S)"]
    
    for sheet_name, movs_list, fill_color in detalles_hojas:
        # Acortar el título a un máximo de 30 caracteres para que Excel lo admita
        ws = wb.create_sheet(title=sheet_name[:30])
        ws.views.sheetView[0].showGridLines = True
        
        ws.cell(row=2, column=1, value=f"DETALLE DE MOVIMIENTOS - {sheet_name.upper()}").font = title_font
        ws.cell(row=3, column=1, value="Listado completo de movimientos extraídos").font = subtitle_font
        
        for c_idx, head in enumerate(headers, 1):
            cell = ws.cell(row=5, column=c_idx, value=head)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            
        sorted_movs = sorted(movs_list, key=lambda x: x["Fecha"])
        
        for r_idx, m in enumerate(sorted_movs, 6):
            c_fill = fill_color if r_idx % 2 == 0 else white_fill
            
            c_banco = ws.cell(row=r_idx, column=1, value=m["Banco"])
            try:
                date_val = datetime.strptime(m["Fecha"], "%Y-%m-%d").date()
            except ValueError:
                date_val = m["Fecha"]
                
            c_fecha = ws.cell(row=r_idx, column=2, value=date_val)
            c_comp = ws.cell(row=r_idx, column=3, value=m["Comprobante"])
            c_detail = ws.cell(row=r_idx, column=4, value=m["Detalle"])
            c_cat = ws.cell(row=r_idx, column=5, value=m["Categoría"])
            c_pesos = ws.cell(row=r_idx, column=6, value=m["Pesos"])
            c_dolares = ws.cell(row=r_idx, column=7, value=m["Dolares"])
            
            c_fecha.number_format = date_fmt
            c_pesos.number_format = currency_fmt
            c_dolares.number_format = currency_fmt
            
            c_banco.alignment = left_align
            c_fecha.alignment = center_align
            c_comp.alignment = center_align
            c_detail.alignment = left_align
            c_cat.alignment = left_align
            c_pesos.alignment = right_align
            c_dolares.alignment = right_align
            
            for c_idx in range(1, 8):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = data_font
                cell.fill = c_fill
                cell.border = thin_border
                
        tot_row = 6 + len(sorted_movs)
        
        ws.cell(row=tot_row, column=1, value="Total").font = total_label_font
        ws.cell(row=tot_row, column=1).alignment = left_align
        ws.cell(row=tot_row, column=2, value="").font = total_value_font
        ws.cell(row=tot_row, column=3, value="").font = total_value_font
        ws.cell(row=tot_row, column=4, value=f"{len(sorted_movs)} transacciones").font = Font(name=font_family, size=11, italic=True, color="595959")
        ws.cell(row=tot_row, column=4).alignment = left_align
        ws.cell(row=tot_row, column=5, value="").font = total_value_font
        
        c_tot_pesos = ws.cell(row=tot_row, column=6, value=f"=SUM(F6:F{tot_row-1})")
        c_tot_pesos.font = total_value_font
        c_tot_pesos.number_format = currency_fmt
        c_tot_pesos.alignment = right_align
        
        c_tot_dolares = ws.cell(row=tot_row, column=7, value=f"=SUM(G6:G{tot_row-1})")
        c_tot_dolares.font = total_value_font
        c_tot_dolares.number_format = currency_fmt
        c_tot_dolares.alignment = right_align
        
        for c_idx in range(1, 8):
            cell = ws.cell(row=tot_row, column=c_idx)
            cell.border = double_bottom_border
            
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row < 5:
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
            
        ws.row_dimensions[5].height = 25
        for r in range(6, tot_row + 1):
            ws.row_dimensions[r].height = 20
            
    for col in ws_res.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws_res.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    wb.save(out_path)
    print("Excel de Visa guardado con éxito.")

def extraer_dataframe_pdfs_visa(mes: str, anio: str):
    """
    Parsea los PDFs de Visa para el mes/año indicado y retorna (df_movements, bank_dates) en memoria.
    """
    mes = str(mes).zfill(2)
    anio = str(anio)
    
    movs_dir = obtener_ruta('movs_visa')
    if not movs_dir or not os.path.exists(movs_dir):
        print(f"[ERROR] No existe la carpeta {movs_dir}")
        return pd.DataFrame(), {}
        
    prefix_new = f"{anio}_{mes} - "
    prefix_legacy = f"{anio}-{mes}-"
    
    files = [
        f for f in os.listdir(movs_dir)
        if (f.lower().startswith(prefix_new.lower()) or f.lower().startswith(prefix_legacy.lower()))
        and f.lower().endswith(".pdf")
    ]
    
    if not files:
        print(f"[ALERTA] No se encontraron archivos PDF para el periodo {mes}/{anio} en {movs_dir}")
        return pd.DataFrame(), {}

    all_movements = []
    bank_dates = {}
    
    for file in files:
        file_path = os.path.join(movs_dir, file)
        base_name = os.path.splitext(file)[0]
        
        if " - " in base_name:
            desc = base_name.split(" - ", 1)[1].strip()
            # Si dice "Visa Comafi" o "Visa Santander Rio", extraer el nombre del banco
            bank_name = re.sub(r'(?i)^visa\s*', '', desc).strip() or desc
        else:
            parts = base_name.split("-")
            bank_name = "-".join(parts[2:]).strip() if len(parts) >= 3 else base_name.strip()
            
        if bank_name:
            bank_name = bank_name[0].upper() + bank_name[1:]
            
        dates = extract_period_dates(file_path, bank_name, anio, mes)
        if dates:
            bank_dates[bank_name] = dates
            
        movs = parse_pdf_dynamic(file_path, bank_name, anio, mes)
        all_movements.extend(movs)

    df_movs = pd.DataFrame(all_movements)
    return df_movs, bank_dates

def procesar_todos_los_pdfs_visa(mes: str, anio: str):
    """
    Parsea los PDFs y opcionalmente guarda el Excel crudo extraído VISA_Extraido.xlsx.
    """
    df_movs, bank_dates = extraer_dataframe_pdfs_visa(mes, anio)
    if df_movs.empty:
        return False

    movs_dir = obtener_ruta('visa_clasificados')
    os.makedirs(movs_dir, exist_ok=True)
    excel_path = os.path.join(movs_dir, f"{anio}-{str(mes).zfill(2)}-VISA_Extraido.xlsx")
    crear_excel_premium(df_movs.to_dict('records'), bank_dates, excel_path)
    return True

def main():
    if len(sys.argv) >= 3:
        procesar_todos_los_pdfs_visa(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python entrada_pdfs_visa.py <MM> <AAAA>")

if __name__ == "__main__":
    main()
