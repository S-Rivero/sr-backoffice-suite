"""
subdiarios_iva/proc_correlatividad_ventas.py
Auditoría de Correlatividad, Saltos, Duplicados y Cronología en Subdiarios de Ventas ERP.
"""

from __future__ import annotations

import os
import re
import sys
import warnings
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Silenciar warnings estéticos
warnings.simplefilter(action="ignore", category=UserWarning)
warnings.simplefilter(action="ignore", category=FutureWarning)

# ====================================================
# INFRAESTRUCTURA DE RUTAS Y SKILLS
# ====================================================
from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.excel_writer import (
    ALIGN_CENTER as align_center,
    ALIGN_LEFT as align_left,
    ALIGN_RIGHT as align_right,
)
from sr_backoffice.core.paths import get_path


def _erp_prefijos() -> List[str]:
    """Retorna la lista de prefijos de archivo del ERP configurados en negocio.json."""
    erp_cfg = get_erp_config()
    raw = erp_cfg.get("prefijos_archivo") or ["erp"]
    prefijos = [str(p).strip().lower() for p in raw if str(p).strip()]
    return prefijos or ["erp"]

# Paleta y Estilos Corporativos
COLOR_PRIMARY = "1F497D"      # Azul Marino
COLOR_ZEBRA = "F2F5F9"        # Fondo suave cebra
COLOR_SUCCESS_BG = "E2EFDA"   # Verde pastel
COLOR_SUCCESS_FG = "375623"   # Verde oscuro
COLOR_WARNING_BG = "FFF2CC"   # Amarillo pastel
COLOR_WARNING_FG = "7F6000"   # Mostaza oscuro
COLOR_DANGER_BG = "FCE4D6"    # Rojo suave
COLOR_DANGER_FG = "C65911"    # Rojo oscuro
COLOR_BORDER = "D9D9D9"       # Gris suave

font_title = Font(name="Segoe UI", size=15, bold=True, color=COLOR_PRIMARY)
font_subtitle = Font(name="Segoe UI", size=10, italic=True, color="595959")
font_section = Font(name="Segoe UI", size=11, bold=True, color=COLOR_PRIMARY)
font_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
font_data = Font(name="Segoe UI", size=10)
font_data_bold = Font(name="Segoe UI", size=10, bold=True)
font_success = Font(name="Segoe UI", size=10, bold=True, color=COLOR_SUCCESS_FG)
font_warning = Font(name="Segoe UI", size=10, bold=True, color=COLOR_WARNING_FG)
font_danger = Font(name="Segoe UI", size=10, bold=True, color=COLOR_DANGER_FG)

fill_header = PatternFill(start_color=COLOR_PRIMARY, end_color=COLOR_PRIMARY, fill_type="solid")
fill_zebra = PatternFill(start_color=COLOR_ZEBRA, end_color=COLOR_ZEBRA, fill_type="solid")
fill_success = PatternFill(start_color=COLOR_SUCCESS_BG, end_color=COLOR_SUCCESS_BG, fill_type="solid")
fill_warning = PatternFill(start_color=COLOR_WARNING_BG, end_color=COLOR_WARNING_BG, fill_type="solid")
fill_danger = PatternFill(start_color=COLOR_DANGER_BG, end_color=COLOR_DANGER_BG, fill_type="solid")

thin_border_side = Side(style="thin", color=COLOR_BORDER)
cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
header_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=Side(style="medium", color=COLOR_PRIMARY))
total_border = Border(top=Side(style="thin", color=COLOR_PRIMARY), bottom=Side(style="double", color=COLOR_PRIMARY))


def parse_filename_periodo(filename: Union[str, Path]) -> Tuple[Optional[str], Optional[str]]:
    """
    Parsea un archivo mensual individual como '07_2026-Sub_Ventas.xlsx',
    '2026_07 - subdiario ventas erp.xls' o 'ERP_Ventas_2026_01.xlsx'.
    Retorna (mes, anio) o (None, None).
    """
    name = Path(filename).name
    if (
        not (name.lower().endswith(".xlsx") or name.lower().endswith(".xls"))
        or name.startswith("~$")
        or "resultado" in name.lower()
        or "compra" in name.lower()
    ):
        return None, None

    # Caso MM_AAAA (ej. 07_2026-Sub_Ventas.xlsx o 07_2026_SubVentas.xlsx)
    m = re.match(r"^(\d{2})_(\d{4})[-_\s]", name)
    if m:
        return m.group(1).zfill(2), m.group(2)

    # Caso AAAA_MM (ej. 2026_07-Sub_Ventas.xlsx)
    m2 = re.match(r"^(\d{4})_(\d{2})[-_\s]", name)
    if m2:
        return m2.group(2).zfill(2), m2.group(1)

    # Caso convención oficial <Emisor>_Ventas_AAAA_MM.xlsx (ej. ERP_Ventas_2026_01.xlsx)
    m3 = re.search(r"(?:^|[-_\s])(20\d{2})[-_\s](0[1-9]|1[0-2])(?:\.|[-_\s]|$)", name)
    if m3 and "venta" in name.lower():
        return m3.group(2), m3.group(1)

    return None, None


def parse_comprobante_string(comp_str: Any) -> Tuple[Optional[str], Optional[str], Optional[int], int]:
    """
    Extrae el prefijo, cadena de número y valor entero de un comprobante (ej: 'NCAPY 00003-00000373').
    Retorna (prefix, number_str, val, padding).
    """
    if not comp_str:
        return None, None, None, 8

    s = str(comp_str).strip()
    match = re.search(r"[-_\s](\d+)\D*$", s)
    if not match:
        match = re.search(r"(\d+)\D*$", s)

    if match:
        start_idx = match.start(1)
        end_idx = match.end(1)
        prefix = s[:start_idx]
        number_str = s[start_idx:end_idx]
        try:
            val = int(number_str)
            padding = max(len(number_str), 8)
            return prefix, number_str, val, padding
        except ValueError:
            pass

    return None, None, None, 8


def buscar_archivos_mensuales(dir_entrada: Optional[Union[str, Path]] = None) -> List[Dict[str, Any]]:
    """
    Busca y cataloga todos los Excels mensuales individuales en la carpeta de entrada.
    Retorna una lista ordenada cronológicamente de dicts.
    """
    carpeta = Path(dir_entrada) if dir_entrada else get_path("subdiarios_iva", "1_Entrada/erp")
    if not carpeta.exists():
        return []

    prefijos_erp = _erp_prefijos()
    archivos_map: Dict[Tuple[str, str], Dict[str, Any]] = {}
    candidatos = sorted(
        list(carpeta.rglob("*.xlsx")) + list(carpeta.rglob("*.xls")),
        key=lambda x: (
            any(p in x.name.lower() for p in prefijos_erp),
            "libro" in x.name.lower(),
            x.suffix.lower() == ".xlsx",
        ),
        reverse=True,
    )
    for f in candidatos:
        mes, anio = parse_filename_periodo(f.name)
        if mes and anio:
            key = (anio, mes)
            if key not in archivos_map:
                archivos_map[key] = {
                    "mes": mes,
                    "anio": anio,
                    "serial": int(anio) * 12 + int(mes),
                    "filepath": f,
                    "filename": f.name,
                }
    archivos = list(archivos_map.values())
    archivos.sort(key=lambda x: x["serial"])
    return archivos


def leer_subdiario_excel(filepath: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Lee un archivo Excel de Subdiario de Ventas (.xls o .xlsx, con o sin encabezados) y extrae registros.
    """
    p = Path(filepath)
    try:
        if p.suffix.lower() == ".xls":
            df = pd.read_excel(p, header=None, engine="calamine").dropna(how="all")
        else:
            df = pd.read_excel(p, header=None, engine="openpyxl")
    except Exception as e:
        print(f"[ERROR] No se pudo leer {filepath}: {e}")
        return []

    if df.empty or df.shape[1] < 2:
        return []

    registros: List[Dict[str, Any]] = []
    for idx in range(len(df)):
        row = df.iloc[idx]

        comp_col = None
        for c_idx in range(min(5, len(row))):
            val = row[c_idx]
            if pd.notna(val) and re.search(r"\d+-\d+", str(val)):
                comp_col = c_idx
                break
        if comp_col is None:
            continue

        comp_raw = row[comp_col]
        if pd.isna(comp_raw):
            continue

        comp_str = str(comp_raw).strip()
        if not comp_str:
            continue

        prefix, num_str, val_int, padding = parse_comprobante_string(comp_str)
        if prefix is None or val_int is None:
            continue

        fecha_raw = row[comp_col - 1] if comp_col > 0 else row[0]
        fecha_dt = None
        if pd.notna(fecha_raw):
            try:
                if isinstance(fecha_raw, (int, float)) and fecha_raw > 30000:
                    fecha_dt = datetime(1899, 12, 30) + timedelta(days=int(fecha_raw))
                elif isinstance(fecha_raw, (pd.Timestamp, datetime)):
                    fecha_dt = fecha_raw
                else:
                    fecha_dt = pd.to_datetime(fecha_raw, dayfirst=True)
            except Exception:
                fecha_dt = None

        cliente_str = str(row[comp_col + 1]).strip() if len(row) > comp_col + 1 and pd.notna(row[comp_col + 1]) else ""
        cuit_str = str(row[comp_col + 2]).strip() if len(row) > comp_col + 2 and pd.notna(row[comp_col + 2]) else ""
        total_val = float(row[len(row) - 1]) if pd.notna(row[len(row) - 1]) and isinstance(row[len(row) - 1], (int, float)) else 0.0

        registros.append({
            "prefix": prefix.strip(),
            "nro_int": val_int,
            "nro_str": f"{val_int:0{padding}d}",
            "padding": padding,
            "fecha": fecha_dt,
            "fecha_str": fecha_dt.strftime("%d/%m/%Y") if fecha_dt else "",
            "cliente": cliente_str,
            "cuit": cuit_str,
            "total": total_val,
            "origen_file": Path(filepath).name,
            "row_idx": idx + 1,
        })

    return registros


def analizar_correlatividad_datos(todos_registros: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """
    Agrupa registros por prefijo de comprobante y analiza secuencias numéricas y saltos.
    """
    grupos: Dict[str, Dict[str, Any]] = {}
    for r in todos_registros:
        pref = r["prefix"]
        if pref not in grupos:
            grupos[pref] = {
                "nums": {},
                "padding": r["padding"],
                "fechas": [],
            }

        num = r["nro_int"]
        if num not in grupos[pref]["nums"]:
            grupos[pref]["nums"][num] = []
        grupos[pref]["nums"][num].append(r)

        if r["fecha"]:
            grupos[pref]["fechas"].append((r["fecha"], num, r))

    return grupos


def generar_excel_resultados_ventas(
    grupos: Dict[str, Dict[str, Any]],
    label_periodo: str,
    archivos_procesados: List[str],
    ruta_salida: Union[str, Path],
) -> Tuple[int, int]:
    """
    Genera el informe Excel corporativo con hojas Resumen, Detalle de Saltos, Duplicados y Cronología.
    """
    wb = Workbook()

    # ----------------- HOJA 1: RESUMEN -----------------
    ws1 = wb.active
    ws1.title = "Resumen"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "CONTROL DE CORRELATIVIDAD - SUBDIARIO DE VENTAS"
    ws1["A1"].font = font_title
    ws1["A2"] = f"Período Analizado: {label_periodo} | Archivos Origen: {', '.join(archivos_procesados)} | Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws1["A2"].font = font_subtitle

    ws1["A4"] = "Resumen de Series / Puntos de Venta"
    ws1["A4"].font = font_section

    headers_resumen = ["Serie / Prefijo", "Comprobantes Únicos", "Mínimo", "Máximo", "Cantidad Esperada", "Faltantes (Saltos)", "Duplicados", "Estado"]
    for col_idx, h in enumerate(headers_resumen, 1):
        cell = ws1.cell(row=5, column=col_idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = header_border

    current_row = 6
    total_unique_all = 0
    total_expected_all = 0
    total_gaps_all = 0
    total_duplicates_all = 0

    lista_saltos: List[Dict[str, Any]] = []
    lista_duplicados: List[Dict[str, Any]] = []
    lista_cronologia: List[Dict[str, Any]] = []

    for prefix, data in sorted(grupos.items()):
        nums_dict = data["nums"]
        padding = data["padding"]
        unique_numbers = sorted(nums_dict.keys())

        if not unique_numbers:
            continue

        min_val = unique_numbers[0]
        max_val = unique_numbers[-1]
        expected_qty = max_val - min_val + 1

        teorica = set(range(min_val, max_val + 1))
        real = set(unique_numbers)
        gaps = sorted(list(teorica - real))
        gaps_qty = len(gaps)

        if gaps:
            r_start = gaps[0]
            r_prev = gaps[0]
            for g in gaps[1:]:
                if g == r_prev + 1:
                    r_prev = g
                else:
                    lista_saltos.append({
                        "prefix": prefix,
                        "desde": f"{r_start:0{padding}d}",
                        "hasta": f"{r_prev:0{padding}d}",
                        "cantidad": r_prev - r_start + 1,
                    })
                    r_start = g
                    r_prev = g
            lista_saltos.append({
                "prefix": prefix,
                "desde": f"{r_start:0{padding}d}",
                "hasta": f"{r_prev:0{padding}d}",
                "cantidad": r_prev - r_start + 1,
            })

        for val, items in nums_dict.items():
            if len(items) > 1:
                for it in items:
                    lista_duplicados.append(it)

        dups_qty = sum(1 for val, items in nums_dict.items() if len(items) > 1)

        fechas_seq = sorted(data["fechas"], key=lambda x: x[1])
        max_fecha_hasta_ahora = None
        for f_dt, n_int, it_reg in fechas_seq:
            if max_fecha_hasta_ahora is None:
                max_fecha_hasta_ahora = f_dt
            elif f_dt < max_fecha_hasta_ahora:
                lista_cronologia.append({
                    "prefix": prefix,
                    "numero": it_reg["nro_str"],
                    "fecha_comp": it_reg["fecha_str"],
                    "fecha_anterior": max_fecha_hasta_ahora.strftime("%d/%m/%Y"),
                    "cliente": it_reg["cliente"],
                })
            else:
                max_fecha_hasta_ahora = f_dt

        min_str = f"{min_val:0{padding}d}"
        max_str = f"{max_val:0{padding}d}"

        total_unique_all += len(unique_numbers)
        total_expected_all += expected_qty
        total_gaps_all += gaps_qty
        total_duplicates_all += dups_qty

        ws1.cell(row=current_row, column=1, value=prefix).alignment = align_left
        ws1.cell(row=current_row, column=2, value=len(unique_numbers)).alignment = align_right
        ws1.cell(row=current_row, column=3, value=min_str).alignment = align_center
        ws1.cell(row=current_row, column=4, value=max_str).alignment = align_center
        ws1.cell(row=current_row, column=5, value=expected_qty).alignment = align_right
        ws1.cell(row=current_row, column=6, value=gaps_qty).alignment = align_right
        ws1.cell(row=current_row, column=7, value=dups_qty).alignment = align_right

        cell_status = ws1.cell(row=current_row, column=8)
        if gaps_qty == 0 and dups_qty == 0:
            cell_status.value = "✔ Secuencia Completa"
            cell_status.fill = fill_success
            cell_status.font = font_success
        elif gaps_qty > 0 and dups_qty == 0:
            cell_status.value = f"⚠ {gaps_qty} Salto(s)"
            cell_status.fill = fill_warning
            cell_status.font = font_warning
        elif gaps_qty == 0 and dups_qty > 0:
            cell_status.value = f"⚠ {dups_qty} Duplicado(s)"
            cell_status.fill = fill_warning
            cell_status.font = font_warning
        else:
            cell_status.value = "✗ Saltos y Duplicados"
            cell_status.fill = fill_danger
            cell_status.font = font_danger

        cell_status.alignment = align_center

        for col_idx in range(1, 9):
            c = ws1.cell(row=current_row, column=col_idx)
            c.border = cell_border
            if col_idx < 8:
                c.font = font_data
                if current_row % 2 == 0:
                    c.fill = fill_zebra

        current_row += 1

    # Fila de Totales
    ws1.cell(row=current_row, column=1, value="TOTAL GENERAL").font = font_data_bold
    ws1.cell(row=current_row, column=1).alignment = align_left
    ws1.cell(row=current_row, column=1).border = total_border

    ws1.cell(row=current_row, column=2, value=total_unique_all).font = font_data_bold
    ws1.cell(row=current_row, column=2).alignment = align_right
    ws1.cell(row=current_row, column=2).border = total_border

    ws1.cell(row=current_row, column=3, value="-").font = font_data_bold
    ws1.cell(row=current_row, column=3).alignment = align_center
    ws1.cell(row=current_row, column=3).border = total_border

    ws1.cell(row=current_row, column=4, value="-").font = font_data_bold
    ws1.cell(row=current_row, column=4).alignment = align_center
    ws1.cell(row=current_row, column=4).border = total_border

    ws1.cell(row=current_row, column=5, value=total_expected_all).font = font_data_bold
    ws1.cell(row=current_row, column=5).alignment = align_right
    ws1.cell(row=current_row, column=5).border = total_border

    ws1.cell(row=current_row, column=6, value=total_gaps_all).font = font_data_bold
    ws1.cell(row=current_row, column=6).alignment = align_right
    ws1.cell(row=current_row, column=6).border = total_border

    ws1.cell(row=current_row, column=7, value=total_duplicates_all).font = font_data_bold
    ws1.cell(row=current_row, column=7).alignment = align_right
    ws1.cell(row=current_row, column=7).border = total_border

    cell_total_status = ws1.cell(row=current_row, column=8)
    cell_total_status.border = total_border
    cell_total_status.alignment = align_center
    if total_gaps_all == 0 and total_duplicates_all == 0:
        cell_total_status.value = "✔ Secuencia Correcta"
        cell_total_status.fill = fill_success
        cell_total_status.font = font_success
    else:
        cell_total_status.value = f"⚠ {total_gaps_all} Saltos / {total_duplicates_all} Dups"
        cell_total_status.fill = fill_warning
        cell_total_status.font = font_warning

    for col in ws1.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws1.column_dimensions[col_letter].width = max(max_len + 4, 12)

    # ----------------- HOJA 2: DETALLE DE SALTOS -----------------
    if lista_saltos:
        ws2 = wb.create_sheet(title="Detalle de Saltos")
        ws2.views.sheetView[0].showGridLines = True
        ws2["A1"] = "DETALLE DE COMPROBANTES FALTANTES (SALTOS)"
        ws2["A1"].font = font_title
        ws2["A2"] = f"Período: {label_periodo}"
        ws2["A2"].font = font_subtitle

        headers_saltos = ["Serie / Prefijo", "Desde Número", "Hasta Número", "Cantidad de Faltantes"]
        for col_idx, h in enumerate(headers_saltos, 1):
            c = ws2.cell(row=4, column=col_idx, value=h)
            c.font = font_header
            c.fill = fill_header
            c.alignment = align_center
            c.border = header_border

        for r_idx, s in enumerate(lista_saltos, 5):
            ws2.cell(row=r_idx, column=1, value=s["prefix"]).alignment = align_left
            ws2.cell(row=r_idx, column=2, value=s["desde"]).alignment = align_center
            ws2.cell(row=r_idx, column=3, value=s["hasta"]).alignment = align_center
            ws2.cell(row=r_idx, column=4, value=s["cantidad"]).alignment = align_right
            for col_idx in range(1, 5):
                cell_s = ws2.cell(row=r_idx, column=col_idx)
                cell_s.font = font_data
                cell_s.border = cell_border
                if r_idx % 2 == 0:
                    cell_s.fill = fill_zebra

        for col in ws2.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws2.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 14)

    # ----------------- HOJA 3: DUPLICADOS -----------------
    if lista_duplicados:
        ws3 = wb.create_sheet(title="Duplicados")
        ws3.views.sheetView[0].showGridLines = True
        ws3["A1"] = "COMPROBANTES DUPLICADOS DETECTADOS"
        ws3["A1"].font = font_title

        headers_dups = ["Serie / Prefijo", "Número", "Fecha", "Cliente", "CUIT", "Total", "Archivo Origen"]
        for col_idx, h in enumerate(headers_dups, 1):
            c = ws3.cell(row=4, column=col_idx, value=h)
            c.font = font_header
            c.fill = fill_header
            c.alignment = align_center
            c.border = header_border

        for r_idx, d in enumerate(lista_duplicados, 5):
            ws3.cell(row=r_idx, column=1, value=d["prefix"]).alignment = align_left
            ws3.cell(row=r_idx, column=2, value=d["nro_str"]).alignment = align_center
            ws3.cell(row=r_idx, column=3, value=d["fecha_str"]).alignment = align_center
            ws3.cell(row=r_idx, column=4, value=d["cliente"]).alignment = align_left
            ws3.cell(row=r_idx, column=5, value=d["cuit"]).alignment = align_center
            ws3.cell(row=r_idx, column=6, value=d["total"]).alignment = align_right
            ws3.cell(row=r_idx, column=7, value=d["origen_file"]).alignment = align_left
            for col_idx in range(1, 8):
                cell_d = ws3.cell(row=r_idx, column=col_idx)
                cell_d.font = font_data
                cell_d.border = cell_border
                if r_idx % 2 == 0:
                    cell_d.fill = fill_zebra

        for col in ws3.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws3.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 14)

    # ----------------- HOJA 4: CONTROL CRONOLÓGICO -----------------
    if lista_cronologia:
        ws4 = wb.create_sheet(title="Control Cronológico")
        ws4.views.sheetView[0].showGridLines = True
        ws4["A1"] = "INCONSISTENCIAS CRONOLÓGICAS DE FECHAS"
        ws4["A1"].font = font_title
        ws4["A2"] = "Comprobantes cuya fecha es anterior a comprobantes con número de serie menor."
        ws4["A2"].font = font_subtitle

        headers_crono = ["Serie / Prefijo", "Número", "Fecha Comprobante", "Fecha Anterior Esperada", "Cliente"]
        for col_idx, h in enumerate(headers_crono, 1):
            c = ws4.cell(row=4, column=col_idx, value=h)
            c.font = font_header
            c.fill = fill_header
            c.alignment = align_center
            c.border = header_border

        for r_idx, cr in enumerate(lista_cronologia, 5):
            ws4.cell(row=r_idx, column=1, value=cr["prefix"]).alignment = align_left
            ws4.cell(row=r_idx, column=2, value=cr["numero"]).alignment = align_center
            ws4.cell(row=r_idx, column=3, value=cr["fecha_comp"]).alignment = align_center
            ws4.cell(row=r_idx, column=4, value=cr["fecha_anterior"]).alignment = align_center
            ws4.cell(row=r_idx, column=5, value=cr["cliente"]).alignment = align_left
            for col_idx in range(1, 6):
                cell_cr = ws4.cell(row=r_idx, column=col_idx)
                cell_cr.font = font_data
                cell_cr.border = cell_border
                if r_idx % 2 == 0:
                    cell_cr.fill = fill_zebra

        for col in ws4.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws4.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 14)

    path_out = Path(ruta_salida)
    path_out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path_out)
    except PermissionError:
        stamp = datetime.now().strftime("%H%M%S")
        path_alt = path_out.parent / f"{path_out.stem}_{stamp}{path_out.suffix}"
        print(f"[AVISO] El archivo principal estaba bloqueado por Excel. Se guardó copia en: {path_alt.name}")
        wb.save(path_alt)
    return total_gaps_all, total_duplicates_all


def ejecutar_verificacion_ventas(
    mes: Optional[str] = None,
    anio: Optional[str] = None,
    modo: str = "individual",
    mes_desde: Optional[str] = None,
    anio_desde: Optional[str] = None,
    mes_hasta: Optional[str] = None,
    anio_hasta: Optional[str] = None,
) -> bool:
    """
    Función orquestadora principal para la verificación de correlatividad en Subdiarios de Ventas.
    Modos: 'individual', 'prev_1', 'prev_2', 'rango'.
    """
    print("====================================================")
    print("   VERIFICACIÓN DE CORRELATIVIDAD - SUBDIARIOS VENTAS")
    print("====================================================")

    dir_entrada = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_resultados = get_path("subdiarios_iva", "2_Resultados/ventas")

    todos_disponibles = buscar_archivos_mensuales(dir_entrada)
    if not todos_disponibles:
        print(f"[ERROR] No se encontraron archivos de Subdiarios de Ventas en:\n        {dir_entrada}")
        return False

    archivos_a_procesar: List[Dict[str, Any]] = []
    label_periodo = ""
    nombre_archivo_salida = ""

    if modo == "rango":
        m_d = int(mes_desde or 1)
        a_d = int(anio_desde or 2026)
        m_h = int(mes_hasta or 12)
        a_h = int(anio_hasta or 2026)
        serial_d = a_d * 12 + m_d
        serial_h = a_h * 12 + m_h

        archivos_a_procesar = [x for x in todos_disponibles if serial_d <= x["serial"] <= serial_h]
        label_periodo = f"{m_d:02d}/{a_d} al {m_h:02d}/{a_h}"
        nombre_archivo_salida = f"{a_d}_{m_d:02d}_a_{a_h}_{m_h:02d} - Correlatividad Ventas.xlsx"

    else:
        m_curr = int(mes or datetime.now().month)
        a_curr = int(anio or datetime.now().year)
        serial_curr = a_curr * 12 + m_curr

        if modo == "individual":
            archivos_a_procesar = [x for x in todos_disponibles if x["serial"] == serial_curr]
            label_periodo = f"{m_curr:02d}/{a_curr}"
            nombre_archivo_salida = f"{a_curr}_{m_curr:02d} - Correlatividad Ventas.xlsx"

        elif modo == "prev_1":
            serials_target = [serial_curr - 1, serial_curr]
            archivos_a_procesar = [x for x in todos_disponibles if x["serial"] in serials_target]
            m_prev = (m_curr - 1) if m_curr > 1 else 12
            a_prev = a_curr if m_curr > 1 else (a_curr - 1)
            label_periodo = f"{m_prev:02d}/{a_prev} y {m_curr:02d}/{a_curr} (Histórico 2 Meses)"
            nombre_archivo_salida = f"{a_curr}_{m_curr:02d} - Correlatividad Ventas (Ultimos 2 Meses).xlsx"

        elif modo == "prev_2":
            serials_target = [serial_curr - 2, serial_curr - 1, serial_curr]
            archivos_a_procesar = [x for x in todos_disponibles if x["serial"] in serials_target]
            m_prev2 = (m_curr - 2) if m_curr > 2 else (10 if m_curr == 1 else 11)
            a_prev2 = a_curr if m_curr > 2 else (a_curr - 1)
            label_periodo = f"{m_prev2:02d}/{a_prev2} a {m_curr:02d}/{a_curr} (Histórico 3 Meses)"
            nombre_archivo_salida = f"{a_curr}_{m_curr:02d} - Correlatividad Ventas (Ultimos 3 Meses).xlsx"

    if not archivos_a_procesar:
        print(f"[AVISO] No se encontraron archivos para el período solicitado ({label_periodo}).")
        print(f"        Archivos disponibles en entrada ({len(todos_disponibles)}):")
        for it in todos_disponibles:
            print(f"         - {it['filename']} ({it['mes']}/{it['anio']})")
        return False

    print(f"[INFO] Período a analizar:   {label_periodo}")
    print(f"[INFO] Archivos detectados:  {len(archivos_a_procesar)}")
    for arc in archivos_a_procesar:
        print(f"       • {arc['filename']}")

    todos_registros: List[Dict[str, Any]] = []
    archivos_nombres: List[str] = []
    for arc in archivos_a_procesar:
        regs = leer_subdiario_excel(arc["filepath"])
        todos_registros.extend(regs)
        archivos_nombres.append(arc["filename"])

    print(f"\n[PROCESO] Analizando {len(todos_registros)} comprobantes...")
    grupos = analizar_correlatividad_datos(todos_registros)

    ruta_salida = os.path.join(str(dir_resultados), nombre_archivo_salida)
    saltos, dups = generar_excel_resultados_ventas(grupos, label_periodo, archivos_nombres, ruta_salida)

    print(f"\n[RESULTADO] Series Analizadas:       {len(grupos)}")
    print(f"[RESULTADO] Total Saltos Faltantes:  {saltos}")
    print(f"[RESULTADO] Total Duplicados:        {dups}")
    print("\n[ÉXITO] Informe de Correlatividad guardado en:")
    print(f"        {ruta_salida}")
    print("====================================================\n")
    return True


if __name__ == "__main__":
    mes_arg = sys.argv[1] if len(sys.argv) >= 2 else "07"
    anio_arg = sys.argv[2] if len(sys.argv) >= 3 else "2026"
    modo_arg = sys.argv[3] if len(sys.argv) >= 4 else "individual"
    ejecutar_verificacion_ventas(mes_arg, anio_arg, modo_arg)
