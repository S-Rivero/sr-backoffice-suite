"""
subdiarios_iva/proc_compras.py
Conciliador de Subdiario de Compras: ARCA (Mis Comprobantes Recibidos) vs. ERP (Libro IVA Compras).
Reutiliza `core.erp_compras`, `core.comprobantes`, `core.config_negocio`, `core.excel_writer` y `core.paths`.
"""

from __future__ import annotations

import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ====================================================
# INFRAESTRUCTURA DE RUTAS Y SKILLS
# ====================================================
from sr_backoffice.core.comprobantes import (
    MAPEO_TIPO_ARCA_A_CANONICO,
    MAPEO_TIPO_ERP_A_FISCAL,
    normalizar_tipo_arca,
    normalizar_tipo_erp,
)
from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.erp_compras import clean_cuit, leer_erp, parse_erp_comp
from sr_backoffice.core.excel_writer import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    FONT_BOLD,
    FONT_HEADER,
    FONT_NORMAL,
    aplicar_estilo_cabecera,
    autoajustar_columnas,
    formatear_columna_moneda,
)
from sr_backoffice.core.paths import get_path


def _erp_nombre_y_prefijos() -> Tuple[str, List[str]]:
    """Retorna (nombre_erp, prefijos_upper) desde la configuración declarativa de negocio."""
    erp_cfg = get_erp_config()
    nombre = str(erp_cfg.get("nombre") or "ERP").strip() or "ERP"
    raw_prefijos = erp_cfg.get("prefijos_archivo") or ["erp"]
    prefijos = [str(p).strip().upper() for p in raw_prefijos if str(p).strip()]
    if not prefijos:
        prefijos = ["ERP"]
    return nombre, prefijos


def parse_arca_tipo(tipo_str: Any) -> str:
    """Normaliza el tipo de comprobante de ARCA a su clave canónica."""
    return normalizar_tipo_arca(tipo_str)


def extraer_periodo_de_nombre(nombre_archivo: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Extrae (anio, mes) del nombre de un archivo.
    Soporta patrones: '2025 03', '2025-03', '2025_03', '03-2025', '03_2025', '03 2025'.
    """
    m = re.search(r"\b(20\d{2})[\s_\-](0[1-9]|1[0-2])\b", nombre_archivo)
    if m:
        return m.group(1), m.group(2)
    m2 = re.search(r"\b(0[1-9]|1[0-2])[\s_\-](20\d{2})\b", nombre_archivo)
    if m2:
        return m2.group(2), m2.group(1)
    return None, None


# ====================================================
# BÚSQUEDA Y LECTURA DE ARCHIVOS DE ENTRADA
# ====================================================

def buscar_archivos_entrada(
    dir_erp: Union[str, Path],
    dir_arca: Union[str, Path],
    mes: Optional[str] = None,
    anio: Optional[str] = None,
) -> Tuple[Optional[Path], Optional[Path], Optional[str], Optional[str]]:
    """
    Busca los archivos de ERP y ARCA en sus respectivas carpetas de entrada.
    """
    erp_nombre, prefijos_erp = _erp_nombre_y_prefijos()
    path_erp = Path(dir_erp)
    path_arca = Path(dir_arca)

    if not path_erp.exists():
        raise FileNotFoundError(f"No existe el directorio de {erp_nombre}: {path_erp}")
    if not path_arca.exists():
        raise FileNotFoundError(f"No existe el directorio de ARCA: {path_arca}")

    exclusiones_arca = set(prefijos_erp) | {erp_nombre.upper()}

    archivos_erp = [
        f for f in path_erp.rglob("*")
        if f.is_file() and f.suffix.lower() in [".xlsx", ".xls"]
        and not f.name.startswith("~$")
        and not f.name.startswith("Resultado")
        and "ARCA" not in f.name.upper()
        and "COMPRA" in f.name.upper()
        and "VENTA" not in f.name.upper()
    ]
    archivos_arca = [
        f for f in path_arca.rglob("*")
        if f.is_file() and f.suffix.lower() in [".xlsx", ".xls"]
        and not f.name.startswith("~$")
        and not f.name.startswith("Resultado")
        and not any(p in f.name.upper() for p in exclusiones_arca)
        and "COMPRA" in f.name.upper()
        and "VENTA" not in f.name.upper()
    ]

    # Priorizar archivos estándar y los que matchean prefijos_archivo configurados sobre variantes 'Orig'
    archivos_arca.sort(key=lambda x: ("orig" in x.name.lower(), x.name))
    archivos_erp.sort(
        key=lambda x: (
            "orig" in x.name.lower(),
            not any(p in x.name.upper() for p in prefijos_erp),
            x.name,
        )
    )

    if not archivos_erp:
        print(f"[ERROR CRÍTICO] No se encontró ningún archivo en la carpeta de {erp_nombre}: {path_erp}")
        return None, None, None, None

    if not archivos_arca:
        print(f"[ERROR CRÍTICO] No se encontró ningún archivo en la carpeta de ARCA: {path_arca}")
        return None, None, None, None

    mes_str = str(mes).zfill(2) if mes else None
    anio_str = str(anio).strip() if anio else None

    file_erp = None
    file_arca = None

    # Caso 1: Filtro estricto por mes y año
    if mes_str and anio_str:
        tags = [
            f"{anio_str} {mes_str}", f"{anio_str}-{mes_str}", f"{anio_str}_{mes_str}",
            f"{mes_str}-{anio_str}", f"{mes_str}_{anio_str}", f"{mes_str} {anio_str}",
        ]

        for f in archivos_erp:
            if any(t in f.name for t in tags):
                file_erp = f
                break

        for f in archivos_arca:
            if any(t in f.name for t in tags):
                file_arca = f
                break

        if not file_erp or not file_arca:
            print(f"\n[ERROR DE PERÍODO] No se encontraron ambos archivos para el período {mes_str}/{anio_str}.")
            print(f"  - {erp_nombre}: {'ENCONTRADO (' + file_erp.name + ')' if file_erp else 'NO ENCONTRADO'}")
            print(f"  - ARCA:  {'ENCONTRADO (' + file_arca.name + ')' if file_arca else 'NO ENCONTRADO'}")
            return None, None, mes_str, anio_str

        return file_erp, file_arca, mes_str, anio_str

    # Caso 2: Auto-detección inteligente del período común más reciente
    periodos_erp: Dict[Tuple[str, str], Path] = {}
    for f in archivos_erp:
        a, m = extraer_periodo_de_nombre(f.name)
        if a and m and (a, m) not in periodos_erp:
            periodos_erp[(a, m)] = f

    periodos_arca: Dict[Tuple[str, str], Path] = {}
    for f in archivos_arca:
        a, m = extraer_periodo_de_nombre(f.name)
        if a and m and (a, m) not in periodos_arca:
            periodos_arca[(a, m)] = f

    comunes = sorted(list(set(periodos_erp.keys()).intersection(set(periodos_arca.keys()))), reverse=True)
    if comunes:
        anio_str, mes_str = comunes[0]
        file_erp = periodos_erp[(anio_str, mes_str)]
        file_arca = periodos_arca[(anio_str, mes_str)]
        return file_erp, file_arca, mes_str, anio_str

    # Fallback si no coinciden por nombre exacto
    file_erp = archivos_erp[0]
    file_arca = archivos_arca[0]
    a_er, m_er = extraer_periodo_de_nombre(file_erp.name)
    a_ar, m_ar = extraer_periodo_de_nombre(file_arca.name)
    anio_str = a_er or a_ar
    mes_str = m_er or m_ar
    return file_erp, file_arca, mes_str, anio_str


def leer_arca(file_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Lee el archivo de ARCA (Mis Comprobantes Recibidos de AFIP).
    Soporta formato nativo AFIP (15 columnas con título) y formatos simplificados.
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        sheet = wb.active
        rows = list(sheet.iter_rows(values_only=True))
    finally:
        wb.close()

    # Detectar dinámicamente la fila de cabeceras
    header_idx = -1
    for i, r in enumerate(rows):
        if not r:
            continue
        r_str = [str(c).strip().lower() for c in r if c is not None]
        if any("fecha" in c for c in r_str) and any("punto" in c or "tipo" in c for c in r_str):
            header_idx = i
            break

    if header_idx == -1:
        header_idx = 0

    headers_raw = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    col_map: Dict[str, int] = {}
    for idx, h in enumerate(headers_raw):
        h_norm = h.lower().replace("á", "a").replace("é", "e").replace("í", "i").replace("ó", "o").replace("ú", "u")
        if "fecha" in h_norm:
            col_map["fecha"] = idx
        elif "tipo" in h_norm and "doc" not in h_norm and "cambio" not in h_norm:
            col_map["tipo"] = idx
        elif "punto" in h_norm:
            col_map["pv"] = idx
        elif ("desde" in h_norm or "numero" in h_norm or "nro" in h_norm) and "hasta" not in h_norm and "doc" not in h_norm:
            if "num" not in col_map or "desde" in h_norm:
                col_map["num"] = idx
        elif "doc. vendedor" in h_norm or "nro. doc" in h_norm or "cuit" in h_norm:
            col_map["cuit"] = idx
        elif "denominacion" in h_norm or "vendedor" in h_norm or "proveedor" in h_norm:
            col_map["prov"] = idx
        elif "neto gravado" in h_norm or "neto" in h_norm:
            col_map["neto"] = idx
        elif "no gravado" in h_norm:
            col_map["no_grav"] = idx
        elif "exento" in h_norm:
            col_map["exento"] = idx
        elif "iva" in h_norm and "percep" not in h_norm:
            col_map["iva"] = idx
        elif "total" in h_norm:
            col_map["total"] = idx

    arca_list: List[Dict[str, Any]] = []
    for row_idx, r in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if not r or all(c is None for c in r):
            continue

        def get_val(key: str, default: Any = None) -> Any:
            idx = col_map.get(key)
            if idx is not None and idx < len(r):
                return r[idx]
            return default

        fecha_val = get_val("fecha")
        tipo_val = get_val("tipo")
        cuit_val = get_val("cuit")

        if fecha_val is None or tipo_val is None or cuit_val is None:
            continue

        pv_val = get_val("pv", 0)
        num_val = get_val("num", 0)
        pv_int = int(pv_val) if pv_val is not None and str(pv_val).strip().isdigit() else 0
        num_int = int(num_val) if num_val is not None and str(num_val).strip().isdigit() else 0

        cuit_clean = clean_cuit(cuit_val)
        tipo_canonico = parse_arca_tipo(tipo_val)

        arca_list.append({
            "row_excel": row_idx,
            "fecha": str(fecha_val).strip(),
            "tipo_raw": str(tipo_val).strip(),
            "tipo_canonico": tipo_canonico,
            "pv": pv_int,
            "num": num_int,
            "cuit": cuit_clean,
            "prov": str(get_val("prov", "") or "").strip(),
            "neto": float(get_val("neto", 0) or 0),
            "no_grav": float(get_val("no_grav", 0) or 0),
            "exento": float(get_val("exento", 0) or 0),
            "iva": float(get_val("iva", 0) or 0),
            "total": float(get_val("total", 0) or 0),
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })

    return arca_list


# ====================================================
# MOTOR DE CONCILIACIÓN JERÁRQUICO POR PROVEEDOR (CUIT)
# ====================================================

def ejecutar_matcheo_jerarquico(
    arca_list: List[Dict[str, Any]],
    erp_list: List[Dict[str, Any]],
) -> Dict[str, List[Dict[str, Any]]]:
    """
    Ejecuta el matcheo contable agrupado primero por CUIT (Proveedor).
    Jerarquía dentro de cada CUIT:
      Nivel 1: Matcheo por Comprobante (Tipo de Comprobante, Punto de Venta, Nro de Comprobante).
      Nivel 2: Matcheo por Monto Total (para los comprobantes pendientes de ese mismo CUIT).
    """
    cuits_arca = set(a["cuit"] for a in arca_list if a["cuit"])
    cuits_erp = set(p["cuit"] for p in erp_list if p["cuit"])
    todos_los_cuits = cuits_arca.union(cuits_erp)

    arca_by_cuit: Dict[str, List[Dict[str, Any]]] = {}
    for a in arca_list:
        arca_by_cuit.setdefault(a["cuit"], []).append(a)

    erp_by_cuit: Dict[str, List[Dict[str, Any]]] = {}
    for p in erp_list:
        erp_by_cuit.setdefault(p["cuit"], []).append(p)

    coincidentes_exactos: List[Dict[str, Any]] = []
    coincidentes_dif_montos: List[Dict[str, Any]] = []
    coincidentes_por_monto: List[Dict[str, Any]] = []

    for cuit in sorted(todos_los_cuits):
        items_arca = arca_by_cuit.get(cuit, [])
        items_erp = erp_by_cuit.get(cuit, [])

        if not items_arca or not items_erp:
            continue

        # --- NIVEL 1: Matcheo por Comprobante (Tipo + PV + Número) ---
        for a in items_arca:
            if a["matched"]:
                continue
            for p in items_erp:
                if p["matched"]:
                    continue
                if a["pv"] == p["pv"] and a["num"] == p["num"]:
                    a["matched"] = True
                    p["matched"] = True
                    a["match_method"] = "COMPROBANTE"
                    p["match_method"] = "COMPROBANTE"
                    a["match_ref"] = p
                    p["match_ref"] = a

                    diff_total = abs(abs(a["total"]) - abs(p["total"]))
                    diff_iva = abs(abs(a["iva"]) - abs(p["iva"]))
                    no_grav_arca_val = a["no_grav"] if a["no_grav"] else a["exento"]

                    match_data = {
                        "cuit": cuit,
                        "prov_arca": a["prov"],
                        "prov_erp": p["prov"],
                        "tipo_arca": a["tipo_raw"],
                        "tipo_erp": p["pfx_raw"],
                        "comp_erp": p["comp_raw"],
                        "comp_formateado": f"{a['tipo_raw']} {a['pv']:05d}-{a['num']:08d}",
                        "fecha_arca": a["fecha"],
                        "fecha_erp": p["fecha"],
                        "neto_arca": a["neto"],
                        "neto_erp": p["neto"],
                        "diff_neto": round(abs(a["neto"]) - abs(p["neto"]), 2),
                        "no_grav_arca": no_grav_arca_val,
                        "no_grav_erp": p["no_grav"],
                        "diff_no_grav": round(abs(no_grav_arca_val) - abs(p["no_grav"]), 2),
                        "iva_arca": a["iva"],
                        "iva_erp": p["iva"],
                        "diff_iva": round(abs(a["iva"]) - abs(p["iva"]), 2),
                        "total_arca": a["total"],
                        "total_erp": p["total"],
                        "diff_total": round(abs(a["total"]) - abs(p["total"]), 2),
                        "metodo": "Comprobante (PV + Nro)",
                    }

                    if diff_total < 0.05 and diff_iva < 0.05:
                        coincidentes_exactos.append(match_data)
                    else:
                        coincidentes_dif_montos.append(match_data)
                    break

        # --- NIVEL 2: Matcheo por Monto Total (para los pendientes del mismo CUIT) ---
        for a in items_arca:
            if a["matched"]:
                continue
            for p in items_erp:
                if p["matched"]:
                    continue
                if abs(abs(a["total"]) - abs(p["total"])) < 0.05:
                    a["matched"] = True
                    p["matched"] = True
                    a["match_method"] = "MONTO_TOTAL"
                    p["match_method"] = "MONTO_TOTAL"
                    a["match_ref"] = p
                    p["match_ref"] = a

                    no_grav_arca_val = a["no_grav"] if a["no_grav"] else a["exento"]
                    coincidentes_por_monto.append({
                        "cuit": cuit,
                        "prov_arca": a["prov"],
                        "prov_erp": p["prov"],
                        "tipo_arca": a["tipo_raw"],
                        "tipo_erp": p["pfx_raw"],
                        "pv_num_arca": f"{a['pv']:05d}-{a['num']:08d}",
                        "comp_erp": p["comp_raw"],
                        "fecha_arca": a["fecha"],
                        "fecha_erp": p["fecha"],
                        "neto_arca": a["neto"],
                        "neto_erp": p["neto"],
                        "diff_neto": round(abs(a["neto"]) - abs(p["neto"]), 2),
                        "no_grav_arca": no_grav_arca_val,
                        "no_grav_erp": p["no_grav"],
                        "diff_no_grav": round(abs(no_grav_arca_val) - abs(p["no_grav"]), 2),
                        "iva_arca": a["iva"],
                        "iva_erp": p["iva"],
                        "diff_iva": round(abs(a["iva"]) - abs(p["iva"]), 2),
                        "total_arca": a["total"],
                        "total_erp": p["total"],
                        "diff_total": round(abs(a["total"]) - abs(p["total"]), 2),
                        "metodo": "Monto Total (Mismo CUIT / Discrepancia de Comprobante)",
                    })
                    break

    solo_arca = [a for a in arca_list if not a["matched"]]
    solo_erp = [p for p in erp_list if not p["matched"]]

    return {
        "exactos": coincidentes_exactos,
        "dif_montos": coincidentes_dif_montos,
        "por_monto": coincidentes_por_monto,
        "solo_arca": solo_arca,
        "solo_erp": solo_erp,
    }


# ====================================================
# GENERACIÓN DE INFORME EXCEL CONSOLIDADO CON ALTA ESTÉTICA
# ====================================================

COLOR_NAVY = "1F4E79"
COLOR_STEEL_BLUE = "2E75B6"
COLOR_TEAL = "1B7E84"
COLOR_SLATE = "404040"
COLOR_LIGHT_GRAY = "F2F4F8"


def aplicar_supercabeceras_bloques(
    ws: Any,
    bloques: List[Tuple[str, int, int, str]],
    subheaders: List[str],
) -> None:
    """
    Aplica supercabeceras por bloques de color en Fila 1 y subcabeceras en Fila 2.
    """
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 22

    font_super = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, bold=True, color="1F4E79")
    fill_sub = PatternFill(start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid")

    border_super = Border(
        left=Side(style="thin", color="FFFFFF"),
        right=Side(style="thin", color="FFFFFF"),
        top=Side(style="thin", color="FFFFFF"),
        bottom=Side(style="medium", color="FFFFFF"),
    )
    border_sub = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="medium", color="1F4E79"),
    )

    for titulo, start_c, end_c, color_hex in bloques:
        fill_super = PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")
        if start_c != end_c:
            ws.merge_cells(start_row=1, start_column=start_c, end_row=1, end_column=end_c)
        c_top = ws.cell(row=1, column=start_c)
        c_top.value = titulo
        c_top.font = font_super
        c_top.alignment = Alignment(horizontal="center", vertical="center")
        for col_idx in range(start_c, end_c + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = fill_super
            cell.border = border_super

    for col_idx, sh in enumerate(subheaders, start=1):
        cell = ws.cell(row=2, column=col_idx)
        cell.value = sh
        cell.font = font_sub
        cell.fill = fill_sub
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_sub


def aplicar_cabecera_estandar_ui(ws: Any, headers: List[str], row_idx: int = 1) -> None:
    """Aplica cabecera simple estilizada en fila única."""
    ws.row_dimensions[row_idx].height = 24
    fill_hdr = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    border_hdr = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="1F4E79"),
        bottom=Side(style="medium", color="0D233A"),
    )
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.value = h
        cell.fill = fill_hdr
        cell.font = font_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr


def generar_excel_resultado(
    resultados: Dict[str, List[Dict[str, Any]]],
    dir_salida: Union[str, Path],
    mes_det: Optional[str],
    anio_det: Optional[str],
    total_arca_count: int,
    total_erp_count: int,
) -> Path:
    """Genera el informe Excel consolidado de 6 solapas para Conciliación de Compras."""
    erp_nombre, _ = _erp_nombre_y_prefijos()
    wb_res = openpyxl.Workbook()
    wb_res.remove(wb_res.active)

    coincidentes = resultados["exactos"]
    dif_montos = resultados["dif_montos"]
    por_monto = resultados["por_monto"]
    solo_arca = resultados["solo_arca"]
    solo_erp = resultados["solo_erp"]

    # ----------------------------------------------------
    # HOJA 1: RESUMEN GENERAL (Dashboard)
    # ----------------------------------------------------
    ws_res = wb_res.create_sheet(title="Resumen")
    ws_res.views.sheetView[0].showGridLines = True

    ws_res["A1"] = "DASHBOARD DE CONCILIACIÓN - SUBDIARIO DE COMPRAS"
    ws_res["A1"].font = Font(name="Calibri", size=14, bold=True, color=COLOR_NAVY)

    tag_periodo_str = f"{mes_det}/{anio_det}" if mes_det and anio_det else "Período Actual"
    ws_res["A2"] = f"Período auditado: {tag_periodo_str} | Fecha de generación: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    ws_res["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    headers_res = ["Estado / Categoría de Auditoría", "Cantidad", "Total ARCA ($)", f"Total {erp_nombre} ($)", "Diferencia ($)"]
    ws_res.append([])
    ws_res.append(headers_res)
    aplicar_cabecera_estandar_ui(ws_res, headers_res, row_idx=4)

    tot_exacto_arca = sum(abs(x["total_arca"]) for x in coincidentes)
    tot_exacto_erp = sum(abs(x["total_erp"]) for x in coincidentes)
    tot_dif_arca = sum(abs(x["total_arca"]) for x in dif_montos)
    tot_dif_erp = sum(abs(x["total_erp"]) for x in dif_montos)
    tot_pm_arca = sum(abs(x["total_arca"]) for x in por_monto)
    tot_pm_erp = sum(abs(x["total_erp"]) for x in por_monto)
    tot_solo_arca = sum(abs(x["total"]) for x in solo_arca)
    tot_solo_erp = sum(abs(x["total"]) for x in solo_erp)

    tot_general_arca = tot_exacto_arca + tot_dif_arca + tot_pm_arca + tot_solo_arca
    tot_general_erp = tot_exacto_erp + tot_dif_erp + tot_pm_erp + tot_solo_erp

    rows_resumen = [
        ["1. Conciliados Exactos (Comprobante + Monto)", len(coincidentes), tot_exacto_arca, tot_exacto_erp, 0.0],
        ["2. Coincide Comprobante (Dif. Montos)", len(dif_montos), tot_dif_arca, tot_dif_erp, tot_dif_arca - tot_dif_erp],
        ["3. Coincide Monto (Dif. Comprobante / Tipeo)", len(por_monto), tot_pm_arca, tot_pm_erp, tot_pm_arca - tot_pm_erp],
        ["4. Solo en ARCA (Pendientes de carga)", len(solo_arca), tot_solo_arca, 0.0, tot_solo_arca],
        [f"5. Solo en {erp_nombre} (Sin comprobante ARCA)", len(solo_erp), 0.0, tot_solo_erp, -tot_solo_erp],
        ["TOTALES GENERALES", total_arca_count + total_erp_count, tot_general_arca, tot_general_erp, tot_general_arca - tot_general_erp],
    ]

    for r_data in rows_resumen:
        ws_res.append(r_data)

    border_thin = Border(bottom=Side(style="thin", color="D9D9D9"), top=Side(style="thin", color="D9D9D9"))
    for row_idx in range(5, 5 + len(rows_resumen)):
        for col_idx in range(1, 6):
            cell = ws_res.cell(row=row_idx, column=col_idx)
            cell.border = border_thin
            if row_idx == 4 + len(rows_resumen):
                cell.font = FONT_BOLD
                cell.border = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))
            if col_idx == 1:
                cell.alignment = ALIGN_LEFT
            elif col_idx == 2:
                cell.alignment = ALIGN_CENTER
            else:
                cell.number_format = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
                cell.alignment = ALIGN_RIGHT

    ws_res.freeze_panes = "B5"
    ws_res.auto_filter.ref = f"A4:E{4 + len(rows_resumen)}"

    # ----------------------------------------------------
    # HOJA 2: CONCILIADOS EXACTOS
    # ----------------------------------------------------
    ws_conc = wb_res.create_sheet(title="Conciliados Exactos")
    ws_conc.views.sheetView[0].showGridLines = True
    headers_conc = ["CUIT", "Proveedor", "Comprobante", "Fecha", "Neto ($)", "No Gravado ($)", "IVA ($)", "Total ($)"]
    aplicar_cabecera_estandar_ui(ws_conc, headers_conc, row_idx=1)

    for c in coincidentes:
        no_grav_val = c["no_grav_erp"] if c["no_grav_erp"] else c["no_grav_arca"]
        ws_conc.append([
            c["cuit"],
            c["prov_erp"] or c["prov_arca"],
            c["comp_formateado"],
            c["fecha_erp"] or c["fecha_arca"],
            c["neto_arca"] or c["neto_erp"],
            no_grav_val,
            c["iva_arca"] or c["iva_erp"],
            c["total_arca"],
        ])

    for col in ["E", "F", "G", "H"]:
        formatear_columna_moneda(ws_conc, col)

    for row in range(2, ws_conc.max_row + 1):
        ws_conc[f"A{row}"].alignment = ALIGN_CENTER
        ws_conc[f"C{row}"].alignment = ALIGN_LEFT
        ws_conc[f"D{row}"].alignment = ALIGN_CENTER

    ws_conc.freeze_panes = "C2"
    ws_conc.auto_filter.ref = f"A1:H{ws_conc.max_row}"

    # ----------------------------------------------------
    # HOJA 3: DIFERENCIA EN MONTOS
    # ----------------------------------------------------
    ws_dif = wb_res.create_sheet(title="Diferencia en Montos")
    ws_dif.views.sheetView[0].showGridLines = True

    bloques_dif = [
        ("DATOS IDENTIFICATORIOS & DIAGNÓSTICO", 1, 5, COLOR_NAVY),
        ("MIS COMPROBANTES (ARCA)", 6, 9, COLOR_STEEL_BLUE),
        (f"LIBRO IVA COMPRAS ({erp_nombre})", 10, 13, COLOR_TEAL),
        ("DIFERENCIAS DE AUDITORÍA", 14, 17, COLOR_SLATE),
    ]
    subheaders_dif = [
        "Diagnóstico Auditoría", "CUIT", "Proveedor", f"Comprobante {erp_nombre}", "Fecha",
        "Neto ARCA", "No Grav ARCA", "IVA ARCA", "Total ARCA",
        f"Neto {erp_nombre}", f"No Grav {erp_nombre}", f"IVA {erp_nombre}", f"Total {erp_nombre}",
        "Dif. Neto", "Dif. No Grav", "Dif. IVA", "Dif. Total",
    ]
    aplicar_supercabeceras_bloques(ws_dif, bloques_dif, subheaders_dif)

    for d in dif_montos:
        tot_ar = abs(d["total_arca"])
        tot_er = abs(d["total_erp"])
        diff_tot = abs(tot_ar - tot_er)
        diff_iv = abs(abs(d["iva_arca"]) - abs(d["iva_erp"]))

        if (tot_ar > 0 and tot_er / tot_ar > 200) or (tot_er > 0 and tot_ar / tot_er > 200):
            tc = round(max(tot_er, tot_ar) / max(min(tot_er, tot_ar), 0.01), 2)
            diag = f"[MONEDA EXTRANJERA] USD vs ARS (~${tc})"
        elif diff_tot < 2.0 or (diff_tot < 0.05 and diff_iv < 5.0):
            diag = "[REDONDEO] Centavos en IVA / alícuota"
        elif diff_tot < 0.05 and diff_iv >= 0.05:
            diag = f"[DISCREPANCIA IVA] Difiere IVA (${diff_iv:,.2f})"
        else:
            diag = f"[DISCREPANCIA TOTAL] Diferencia ${diff_tot:,.2f}"

        ws_dif.append([
            diag,
            d["cuit"],
            d["prov_erp"],
            d["comp_erp"],
            d["fecha_erp"] or d["fecha_arca"],
            d["neto_arca"],
            d["no_grav_arca"],
            d["iva_arca"],
            d["total_arca"],
            d["neto_erp"],
            d["no_grav_erp"],
            d["iva_erp"],
            d["total_erp"],
            d["diff_neto"],
            d["diff_no_grav"],
            d["diff_iva"],
            d["diff_total"],
        ])

    for col in ["F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q"]:
        formatear_columna_moneda(ws_dif, col)

    for row in range(3, ws_dif.max_row + 1):
        ws_dif[f"A{row}"].alignment = ALIGN_LEFT
        ws_dif[f"B{row}"].alignment = ALIGN_CENTER
        ws_dif[f"E{row}"].alignment = ALIGN_CENTER

    ws_dif.freeze_panes = "D3"
    ws_dif.auto_filter.ref = f"A2:Q{ws_dif.max_row}"

    # ----------------------------------------------------
    # HOJA 4: COINCIDE MONTO (DIF COMP)
    # ----------------------------------------------------
    ws_pm = wb_res.create_sheet(title="Coincide Monto (Dif Comp)")
    ws_pm.views.sheetView[0].showGridLines = True

    bloques_pm = [
        ("DETECCIÓN ERROR DE TIPEO", 1, 3, COLOR_NAVY),
        ("COMPARATIVA DE NÚMEROS Y FECHAS", 4, 7, COLOR_STEEL_BLUE),
        ("IMPORTES CONCILIADOS", 8, 11, COLOR_TEAL),
    ]
    subheaders_pm = [
        "Diagnóstico de Tipeo", "CUIT", "Proveedor",
        "Comp. ARCA (PV-Num)", f"Comp. {erp_nombre}", "Fecha ARCA", f"Fecha {erp_nombre}",
        "Neto ($)", "No Gravado ($)", "IVA ($)", "Total ($)",
    ]
    aplicar_supercabeceras_bloques(ws_pm, bloques_pm, subheaders_pm)

    for p in por_monto:
        m_ar = re.search(r"(\d+)-(\d+)", str(p["pv_num_arca"]))
        m_er = re.search(r"(\d+)-(\d+)", str(p["comp_erp"]))
        if m_ar and m_er:
            pv_ar, num_ar = int(m_ar.group(1)), int(m_ar.group(2))
            pv_er, num_er = int(m_er.group(1)), int(m_er.group(2))
            if pv_ar != pv_er and num_ar == num_er:
                diag = f"[ERROR PTO VENTA] ARCA {pv_ar:05d} vs {erp_nombre} {pv_er:05d}"
            elif pv_ar == pv_er and num_ar != num_er:
                diag = f"[ERROR NRO COMP] ARCA {num_ar:08d} vs {erp_nombre} {num_er:08d}"
            else:
                diag = "[ERROR EN NUMERACIÓN]"
        else:
            diag = "[ERROR EN NUMERACIÓN]"

        ws_pm.append([
            diag,
            p["cuit"],
            p["prov_erp"] or p["prov_arca"],
            p["pv_num_arca"],
            p["comp_erp"],
            p["fecha_arca"],
            p["fecha_erp"],
            p["neto_arca"],
            p["no_grav_arca"] or p["no_grav_erp"],
            p["iva_arca"],
            p["total_arca"],
        ])

    for col in ["H", "I", "J", "K"]:
        formatear_columna_moneda(ws_pm, col)

    for row in range(3, ws_pm.max_row + 1):
        ws_pm[f"A{row}"].alignment = ALIGN_LEFT
        ws_pm[f"B{row}"].alignment = ALIGN_CENTER
        ws_pm[f"D{row}"].alignment = ALIGN_CENTER
        ws_pm[f"E{row}"].alignment = ALIGN_CENTER
        ws_pm[f"F{row}"].alignment = ALIGN_CENTER
        ws_pm[f"G{row}"].alignment = ALIGN_CENTER

    ws_pm.freeze_panes = "D3"
    ws_pm.auto_filter.ref = f"A2:K{ws_pm.max_row}"

    # ----------------------------------------------------
    # HOJA 5: SOLO EN ARCA (FALTA EN ERP)
    # ----------------------------------------------------
    ws_arca = wb_res.create_sheet(title="Solo en ARCA")
    ws_arca.views.sheetView[0].showGridLines = True
    headers_arca = [
        "Estado Auditoría", "Fila Excel", "Fecha", "Tipo Comprobante",
        "Punto Venta", "Número", "CUIT Vendedor", "Razón Social Vendedor",
        "Neto Gravado", "No Gravado", "Exento", "IVA", "Total",
    ]
    aplicar_cabecera_estandar_ui(ws_arca, headers_arca, row_idx=1)

    for a in solo_arca:
        ws_arca.append([
            f"[PENDIENTE EN {erp_nombre}]",
            a["row_excel"],
            a["fecha"],
            a["tipo_raw"],
            a["pv"],
            a["num"],
            a["cuit"],
            a["prov"],
            a["neto"],
            a["no_grav"],
            a["exento"],
            a["iva"],
            a["total"],
        ])

    for col in ["I", "J", "K", "L", "M"]:
        formatear_columna_moneda(ws_arca, col)

    for row in range(2, ws_arca.max_row + 1):
        ws_arca[f"A{row}"].alignment = ALIGN_CENTER
        ws_arca[f"C{row}"].alignment = ALIGN_CENTER
        ws_arca[f"E{row}"].alignment = ALIGN_CENTER
        ws_arca[f"F{row}"].alignment = ALIGN_CENTER
        ws_arca[f"G{row}"].alignment = ALIGN_CENTER

    ws_arca.freeze_panes = "D2"
    ws_arca.auto_filter.ref = f"A1:M{ws_arca.max_row}"

    # ----------------------------------------------------
    # HOJA 6: SOLO EN ERP (FALTA EN ARCA)
    # ----------------------------------------------------
    ws_erp = wb_res.create_sheet(title=f"Solo en {erp_nombre}")
    ws_erp.views.sheetView[0].showGridLines = True
    headers_erp = [
        "Diagnóstico AFIP", "Fila Excel", "Fecha", f"Comprobante {erp_nombre}",
        "CUIT Proveedor", "Razón Social", "Neto Gravado", "No Gravado", "IVA",
        "Percep. IVA", "Percep. IIBB", "Ret. GCIAS", "Total", "Cta Cte",
    ]
    aplicar_cabecera_estandar_ui(ws_erp, headers_erp, row_idx=1)

    for p in solo_erp:
        if "RCTAB" in p["comp_raw"]:
            diag_afip = "[RESUMEN BANCARIO - SIN AFIP]"
        elif "FPE" in p["comp_raw"]:
            diag_afip = "[FACTURA EXTERIOR - FPE]"
        else:
            diag_afip = "[PENDIENTE EN AFIP]"

        ws_erp.append([
            diag_afip,
            p["row_excel"],
            p["fecha"],
            p["comp_raw"],
            p["cuit"],
            p["prov"],
            p["neto"],
            p["no_grav"],
            p["iva"],
            p["perc_iva"],
            p["perc_iibb"],
            p["ret_gcias"],
            p["total"],
            p["cta_cte"],
        ])

    for col in ["G", "H", "I", "J", "K", "L", "M"]:
        formatear_columna_moneda(ws_erp, col)

    for row in range(2, ws_erp.max_row + 1):
        ws_erp[f"A{row}"].alignment = ALIGN_LEFT
        ws_erp[f"C{row}"].alignment = ALIGN_CENTER
        ws_erp[f"D{row}"].alignment = ALIGN_CENTER
        ws_erp[f"E{row}"].alignment = ALIGN_CENTER
        ws_erp[f"N{row}"].alignment = ALIGN_CENTER

    ws_erp.freeze_panes = "D2"
    ws_erp.auto_filter.ref = f"A1:N{ws_erp.max_row}"

    # Autoajustar columnas en todas las hojas
    for sheet in wb_res.worksheets:
        autoajustar_columnas(sheet)

    # Guardar archivo resultado con resiliencia ante PermissionError
    nombre_out = (
        f"{anio_det}_{mes_det} - Conciliacion Subdiario Compras.xlsx"
        if mes_det and anio_det
        else "Resultado_Conciliacion_Compras.xlsx"
    )
    path_out = Path(dir_salida) / nombre_out
    path_out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb_res.save(path_out)
    except PermissionError:
        nombre_alt = f"{anio_det}_{mes_det} - Conciliacion Subdiario Compras_{datetime.now().strftime('%H%M%S')}.xlsx"
        path_alt = Path(dir_salida) / nombre_alt
        print(f"[AVISO] El archivo principal estaba bloqueado por Excel. Se guardó copia en: {path_alt.name}")
        wb_res.save(path_alt)
        return path_alt

    return path_out


# ====================================================
# FUNCIÓN PRINCIPAL DE EJECUCIÓN
# ====================================================

def ejecutar_conciliacion_subdiario_compras(
    mes: Optional[str] = None,
    anio: Optional[str] = None,
) -> bool:
    """
    Punto de entrada principal para la conciliación de compras (ARCA vs ERP).
    """
    erp_nombre, _ = _erp_nombre_y_prefijos()
    print("====================================================")
    print(f"  CONCILIADOR DE SUBDIARIO DE COMPRAS (ARCA vs {erp_nombre})")
    print("====================================================")

    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
    dir_resultados = get_path("subdiarios_iva", "2_Resultados/compras")

    file_erp, file_arca, mes_det, anio_det = buscar_archivos_entrada(dir_erp, dir_arca, mes, anio)

    if not file_erp or not file_arca:
        print("\n[ERROR CRÍTICO] Se cancela la conciliación por no encontrar los archivos de entrada requeridos.")
        return False

    print(f"[INFO] Período a procesar:      {mes_det}/{anio_det}")
    print(f"[INFO] Archivo {erp_nombre} detectado: {file_erp.name}")
    print(f"[INFO] Archivo ARCA detectado:  {file_arca.name}")

    print("\n[PASO 1/3] Leyendo comprobantes de ARCA...")
    arca_list = leer_arca(file_arca)
    print(f" -> Total de comprobantes leídos de ARCA: {len(arca_list)}")

    print(f"\n[PASO 2/3] Leyendo comprobantes de {erp_nombre}...")
    erp_list = leer_erp(file_erp)
    print(f" -> Total de comprobantes leídos de {erp_nombre}: {len(erp_list)}")

    print("\n[PASO 3/3] Ejecutando matcheo jerárquico por Proveedor (CUIT)...")
    res = ejecutar_matcheo_jerarquico(arca_list, erp_list)

    print(f"  - [RESULTADO] Coincidentes Exactos (Comprobante):  {len(res['exactos'])}")
    print(f"  - [RESULTADO] Coincide Comprobante (Dif. Montos):   {len(res['dif_montos'])}")
    print(f"  - [RESULTADO] Coincide Monto (Dif. Comprobante):    {len(res['por_monto'])}")
    print(f"  - [RESULTADO] Solo en ARCA (Pendientes {erp_nombre}):      {len(res['solo_arca'])}")
    print(f"  - [RESULTADO] Solo en {erp_nombre} (Sin registro ARCA):    {len(res['solo_erp'])}")

    path_out = generar_excel_resultado(res, dir_resultados, mes_det, anio_det, len(arca_list), len(erp_list))

    print("\n[ÉXITO] Informe guardado exitosamente en:")
    print(f"        {path_out}")
    print("====================================================\n")
    return True


if __name__ == "__main__":
    mes_arg = sys.argv[1] if len(sys.argv) > 1 else None
    anio_arg = sys.argv[2] if len(sys.argv) > 2 else None
    ejecutar_conciliacion_subdiario_compras(mes_arg, anio_arg)
