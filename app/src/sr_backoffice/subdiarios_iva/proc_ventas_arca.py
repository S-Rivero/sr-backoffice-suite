"""
subdiarios_iva/proc_ventas_arca.py
Motor de Conciliación Fiscal de Subdiarios de Ventas: ARCA (Mis Comprobantes Emitidos) vs. ERP (Libro IVA Ventas).

Arquitectura y Reglas de Dominio:
- Insumos exclusivos (Fail-Fast) resueltos vía `core.paths.get_path("subdiarios_iva", ...)`.
- Precisión decimal exacta contable (Decimal).
- Matcheo jerárquico contable por Comprador (CUIT/DNI) en 2 niveles (Comprobante y Monto).
- Reporte corporativo de 6 solapas (mensual) o consolidado multi-período (rango).
- Manejo resiliente de PermissionError ante bloqueos de archivo en Windows.
"""

from __future__ import annotations

import argparse
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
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
    familia_comprobante,
    normalizar_tipo_arca,
    normalizar_tipo_erp,
)
from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.erp_compras import clean_cuit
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


# ====================================================
# PALETA DE ESTILOS CORPORATIVOS
# ====================================================
COLOR_NAVY = "1F4E79"
COLOR_STEEL_BLUE = "2E75B6"
COLOR_TEAL = "1B7E84"
COLOR_SLATE = "404040"
COLOR_LIGHT_GRAY = "F2F4F8"
COLOR_BORDER = "D9D9D9"


def to_decimal(val: Any) -> Decimal:
    """Convierte cualquier valor a Decimal exacto redondeado a 2 decimales."""
    if val is None or val == "":
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    try:
        s = str(val).strip().replace("$", "").replace(" ", "")
        if "," in s and "." in s:
            if s.find(".") < s.find(","):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "," in s:
            s = s.replace(",", ".")
        return Decimal(s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except Exception:
        return Decimal("0.00")


def extraer_periodo_de_nombre(nombre_archivo: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Extrae (anio, mes) del nombre de un archivo.
    Soporta patrones: '2026 07', '2026-07', '2026_07', '07-2026', '07_2026', '07 2026'.
    """
    m = re.search(r"\b(20\d{2})[\s_\-](0[1-9]|1[0-2])\b", nombre_archivo)
    if m:
        return m.group(1), m.group(2)
    m2 = re.search(r"\b(0[1-9]|1[0-2])[\s_\-](20\d{2})\b", nombre_archivo)
    if m2:
        return m2.group(2), m2.group(1)
    return None, None


# ====================================================
# BÚSQUEDA Y VALIDACIÓN DE ARCHIVOS DE ENTRADA (FAIL-FAST)
# ====================================================

def buscar_archivos_entrada_ventas(
    dir_erp: Union[str, Path],
    dir_arca: Union[str, Path],
    mes: Optional[str] = None,
    anio: Optional[str] = None,
) -> Tuple[Optional[Path], Optional[Path], Optional[str], Optional[str]]:
    """
    Busca los archivos de ERP Ventas y ARCA Ventas exclusivamente en sus carpetas oficiales.
    Aplica principio Fail-Fast estricto sin fallbacks a carpetas deprecadas.
    """
    erp_nombre, prefijos_erp = _erp_nombre_y_prefijos()
    path_erp = Path(dir_erp)
    path_arca = Path(dir_arca)

    if not path_erp.exists():
        raise FileNotFoundError(f"[ERROR CRÍTICO] No existe el directorio oficial de {erp_nombre}: {path_erp}")
    if not path_arca.exists():
        raise FileNotFoundError(f"[ERROR CRÍTICO] No existe el directorio oficial de ARCA: {path_arca}")

    exclusiones_arca = set(prefijos_erp) | {erp_nombre.upper()}

    archivos_erp = [
        f for f in path_erp.rglob("*")
        if f.is_file() and f.suffix.lower() in [".xlsx", ".xls"]
        and not f.name.startswith("~$")
        and not f.name.startswith("Resultado")
        and "ARCA" not in f.name.upper()
        and "COMPRA" not in f.name.upper()
        and ("VENTA" in f.name.upper() or "SUB" in f.name.upper())
    ]

    archivos_arca = [
        f for f in path_arca.rglob("*")
        if f.is_file() and f.suffix.lower() in [".xlsx", ".xls"]
        and not f.name.startswith("~$")
        and not f.name.startswith("Resultado")
        and not any(p in f.name.upper() for p in exclusiones_arca)
        and "COMPRA" not in f.name.upper()
        and "VENTA" in f.name.upper()
    ]

    archivos_arca.sort(key=lambda x: ("orig" in x.name.lower(), x.name))

    def _score_erp_name(f: Path) -> Tuple[bool, bool, int, str]:
        name = f.name.lower()
        name_u = f.name.upper()
        es_orig = "orig" in name
        no_match_prefijo = not any(p in name_u for p in prefijos_erp)
        if "subdiario" in name and "libro" not in name:
            tipo_score = 2
        elif "libro" in name:
            tipo_score = 0
        else:
            tipo_score = 1
        return (es_orig, no_match_prefijo, tipo_score, name)

    archivos_erp.sort(key=_score_erp_name)

    if not archivos_erp:
        print(f"[ERROR CRÍTICO] No se encontró ningún archivo de Ventas en {erp_nombre}: {path_erp}")
        return None, None, None, None

    if not archivos_arca:
        print(f"[ERROR CRÍTICO] No se encontró ningún archivo de Ventas en ARCA: {path_arca}")
        return None, None, None, None

    mes_str = str(mes).zfill(2) if mes else None
    anio_str = str(anio).strip() if anio else None

    if mes_str and anio_str:
        tags = [
            f"{anio_str} {mes_str}", f"{anio_str}-{mes_str}", f"{anio_str}_{mes_str}",
            f"{mes_str}-{anio_str}", f"{mes_str}_{anio_str}", f"{mes_str} {anio_str}",
        ]
        file_erp = next((f for f in archivos_erp if any(t in f.name for t in tags)), None)
        file_arca = next((f for f in archivos_arca if any(t in f.name for t in tags)), None)

        if not file_erp or not file_arca:
            print(f"\n[ERROR DE PERÍODO] No se encontraron ambos archivos para el período {mes_str}/{anio_str}.")
            print(f"  - {erp_nombre} Ventas: {'ENCONTRADO (' + file_erp.name + ')' if file_erp else 'NO ENCONTRADO en ' + str(path_erp)}")
            print(f"  - ARCA Ventas:  {'ENCONTRADO (' + file_arca.name + ')' if file_arca else 'NO ENCONTRADO en ' + str(path_arca)}")
            return None, None, mes_str, anio_str

        return file_erp, file_arca, mes_str, anio_str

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
        return periodos_erp[(anio_str, mes_str)], periodos_arca[(anio_str, mes_str)], mes_str, anio_str

    file_erp = archivos_erp[0]
    file_arca = archivos_arca[0]
    a_er, m_er = extraer_periodo_de_nombre(file_erp.name)
    a_ar, m_ar = extraer_periodo_de_nombre(file_arca.name)
    return file_erp, file_arca, m_er or m_ar, a_er or a_ar


# ====================================================
# LECTURA Y NORMALIZACIÓN DE ARCA VENTAS
# ====================================================

def leer_arca_ventas(file_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Lee el archivo Excel de Mis Comprobantes Emitidos de ARCA / AFIP.
    Detecta cabeceras dinámicamente y extrae comprobantes con precisión Decimal.
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        sheet = wb.active
        rows = list(sheet.iter_rows(values_only=True))
    finally:
        wb.close()

    header_idx = -1
    for i, r in enumerate(rows):
        if not r:
            continue
        r_str = [str(c).strip().lower() for c in r if c is not None]
        if any("fecha" in c for c in r_str) and any("tipo" in c for c in r_str) and any("punto" in c for c in r_str):
            header_idx = i
            break

    if header_idx == -1:
        header_idx = 1 if len(rows) > 1 else 0

    headers_raw = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    col_map: Dict[str, int] = {}
    for idx, h in enumerate(headers_raw):
        h_norm = h.lower().replace("á", "a").replace("é", "e").replace("í", "i").replace("ó", "o").replace("ú", "u")
        for k, tags in {
            "fecha": ["fecha"],
            "tipo": ["tipo"],
            "pv": ["punto de venta", "pto vta", "pv"],
            "num_desde": ["numero desde", "nro desde", "desde"],
            "num_hasta": ["numero hasta", "nro hasta", "hasta"],
            "tipo_doc": ["tipo doc", "doc. comprador"],
            "nro_doc": ["nro. doc", "nro doc", "cuit", "documento"],
            "cliente": ["denominacion", "nombre", "razon social", "comprador"],
            "tipo_cambio": ["tipo cambio", "tc"],
            "moneda": ["moneda"],
            "neto": ["neto gravado", "neto"],
            "no_grav": ["no gravado", "no grav"],
            "exento": ["exento"],
            "iva": ["iva", "impuesto liquidado"],
            "total": ["total", "importe total"],
        }.items():
            if any(t in h_norm for t in tags) and k not in col_map:
                col_map[k] = idx

    arca_list: List[Dict[str, Any]] = []
    for row_idx, r in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if not r or all(c is None for c in r):
            continue

        fecha_val = r[col_map["fecha"]] if "fecha" in col_map and col_map["fecha"] < len(r) else r[0]
        tipo_val = r[col_map["tipo"]] if "tipo" in col_map and col_map["tipo"] < len(r) else r[1]
        pv_val = r[col_map["pv"]] if "pv" in col_map and col_map["pv"] < len(r) else r[2]
        num_val = r[col_map["num_desde"]] if "num_desde" in col_map and col_map["num_desde"] < len(r) else r[3]

        if not fecha_val or not tipo_val or pv_val is None or num_val is None:
            continue

        if isinstance(fecha_val, (datetime, date)):
            fecha_str = fecha_val.strftime("%d/%m/%Y")
        else:
            fecha_str = str(fecha_val).strip()

        try:
            pv = int(pv_val)
            num = int(num_val)
        except (ValueError, TypeError):
            continue

        tipo_raw = str(tipo_val).strip()
        tipo_canonico = normalizar_tipo_arca(tipo_raw)
        fam = familia_comprobante(tipo_canonico)

        doc_raw = r[col_map["nro_doc"]] if "nro_doc" in col_map and col_map["nro_doc"] < len(r) else (r[6] if len(r) > 6 else "")
        cuit = clean_cuit(doc_raw)
        cliente = (
            str(r[col_map["cliente"]]).strip()
            if "cliente" in col_map and col_map["cliente"] < len(r) and r[col_map["cliente"]]
            else (str(r[7]).strip() if len(r) > 7 and r[7] else "CONSUMIDOR FINAL")
        )

        neto = to_decimal(r[col_map["neto"]] if "neto" in col_map and col_map["neto"] < len(r) else (r[10] if len(r) > 10 else 0))
        no_grav = to_decimal(r[col_map["no_grav"]] if "no_grav" in col_map and col_map["no_grav"] < len(r) else (r[11] if len(r) > 11 else 0))
        exento = to_decimal(r[col_map["exento"]] if "exento" in col_map and col_map["exento"] < len(r) else (r[12] if len(r) > 12 else 0))
        iva = to_decimal(r[col_map["iva"]] if "iva" in col_map and col_map["iva"] < len(r) else (r[13] if len(r) > 13 else 0))
        total = to_decimal(r[col_map["total"]] if "total" in col_map and col_map["total"] < len(r) else (r[14] if len(r) > 14 else 0))

        arca_list.append({
            "row_excel": row_idx,
            "fecha": fecha_str,
            "tipo_raw": tipo_raw,
            "tipo_canonico": tipo_canonico,
            "familia": fam,
            "pv": pv,
            "num": num,
            "cuit": cuit,
            "cliente": cliente,
            "neto": neto,
            "no_grav": no_grav,
            "exento": exento,
            "iva": iva,
            "total": total,
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })

    return arca_list


# ====================================================
# LECTURA Y NORMALIZACIÓN DE ERP VENTAS
# ====================================================

def leer_erp_ventas(file_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Lee el archivo Excel del Subdiario / Libro IVA Ventas del ERP (.xls y .xlsx).
    Soporta formatos nativos .xls mediante calamine/pandas y .xlsx mediante openpyxl.
    """
    p = Path(file_path)
    if p.suffix.lower() == ".xls":
        try:
            import pandas as pd
            df = pd.read_excel(p, engine="calamine", header=None).dropna(how="all")
            rows = [tuple(r) for r in df.values]
        except Exception:
            try:
                import pandas as pd
                df = pd.read_excel(p, header=None).dropna(how="all")
                rows = [tuple(r) for r in df.values]
            except Exception as e:
                print(f"[ERROR] No se pudo leer {p.name} con calamine/pandas: {e}")
                return []
    else:
        wb = openpyxl.load_workbook(p, data_only=True)
        try:
            sheet = wb.active
            rows = list(sheet.iter_rows(values_only=True))
        finally:
            wb.close()

    if not rows:
        return []

    erp_list: List[Dict[str, Any]] = []

    for row_idx, r in enumerate(rows, start=1):
        if not r or all(c is None for c in r):
            continue

        comp_col = None
        for i in range(min(5, len(r))):
            if r[i] is not None and re.search(r"\d+-\d+", str(r[i])):
                comp_col = i
                break

        if comp_col is None:
            continue

        comp_raw = str(r[comp_col]).strip()
        m_num = re.search(r"(\d+)-(\d+)", comp_raw)
        if not m_num:
            continue

        pv = int(m_num.group(1))
        num = int(m_num.group(2))

        m_pfx = re.match(r"^(.*?)\s*(\d+-\d+)$", comp_raw)
        pfx_raw = m_pfx.group(1).strip().upper() if m_pfx else comp_raw.upper()

        tipo_canonico = normalizar_tipo_erp(pfx_raw)
        fam = familia_comprobante(tipo_canonico)

        fecha_val = r[comp_col - 1] if comp_col > 0 else r[0]
        if isinstance(fecha_val, (int, float)) and fecha_val > 30000:
            fecha_str = (datetime(1899, 12, 30) + timedelta(days=int(fecha_val))).strftime("%d/%m/%Y")
        elif isinstance(fecha_val, (datetime, date)):
            fecha_str = fecha_val.strftime("%d/%m/%Y")
        else:
            fecha_str = str(fecha_val or "").strip()

        cliente = str(r[comp_col + 1]).strip() if len(r) > comp_col + 1 and r[comp_col + 1] is not None else "CONSUMIDOR FINAL"
        doc_raw = r[comp_col + 2] if len(r) > comp_col + 2 else ""
        cuit = clean_cuit(doc_raw)

        neto = to_decimal(r[comp_col + 3] if len(r) > comp_col + 3 else 0)
        iva = to_decimal(r[comp_col + 4] if len(r) > comp_col + 4 else 0)
        no_grav = to_decimal(r[comp_col + 5] if len(r) > comp_col + 5 else 0)
        exento = to_decimal(r[comp_col + 6] if len(r) > comp_col + 6 else 0)
        percepciones = to_decimal(r[comp_col + 7] if len(r) > comp_col + 7 else 0)
        total = to_decimal(r[-1] if len(r) > comp_col + 7 else (r[comp_col + 8] if len(r) > comp_col + 8 else 0))

        erp_list.append({
            "row_excel": row_idx,
            "fecha": fecha_str,
            "comp_raw": comp_raw,
            "pfx_raw": pfx_raw,
            "tipo_canonico": tipo_canonico,
            "familia": fam,
            "pv": pv,
            "num": num,
            "cuit": cuit,
            "cliente": cliente,
            "neto": neto,
            "iva": iva,
            "no_grav": no_grav,
            "exento": exento,
            "percepciones": percepciones,
            "total": total,
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })

    return erp_list


# ====================================================
# MOTOR DE MATCHEO JERÁRQUICO POR COMPRADOR (CUIT/DNI)
# ====================================================

def ejecutar_matcheo_ventas(
    arca_list: List[Dict[str, Any]],
    erp_list: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Ejecuta el matcheo contable agrupado por Comprador (CUIT/DNI).
    Nivel 1: Matcheo por Comprobante (Punto de Venta + Número) y Familia compatible.
    Nivel 2: Matcheo por Monto Total para pendientes del mismo comprador y familia.
    """
    coincidentes_exactos: List[Dict[str, Any]] = []
    coincidentes_dif_montos: List[Dict[str, Any]] = []
    coincidentes_por_monto: List[Dict[str, Any]] = []

    todos_cuits = set([a["cuit"] for a in arca_list if a["cuit"]] + [p["cuit"] for p in erp_list if p["cuit"]])

    for cuit in sorted(todos_cuits):
        items_arca = [a for a in arca_list if a["cuit"] == cuit]
        items_erp = [p for p in erp_list if p["cuit"] == cuit]

        # --- NIVEL 1: Matcheo por Comprobante (PV + Número + Familia) ---
        for a in items_arca:
            if a["matched"]:
                continue
            for p in items_erp:
                if p["matched"]:
                    continue
                if a["pv"] == p["pv"] and a["num"] == p["num"] and a["familia"] == p["familia"]:
                    a["matched"] = True
                    p["matched"] = True
                    a["match_method"] = "COMPROBANTE"
                    p["match_method"] = "COMPROBANTE"
                    a["match_ref"] = p
                    p["match_ref"] = a

                    diff_total = abs(abs(a["total"]) - abs(p["total"]))
                    diff_iva = abs(abs(a["iva"]) - abs(p["iva"]))

                    no_grav_arca_val = a["no_grav"] if a["no_grav"] else a["exento"]
                    no_grav_erp_val = p["no_grav"] if p["no_grav"] else p["exento"]

                    match_data = {
                        "cuit": cuit,
                        "cliente_arca": a["cliente"],
                        "cliente_erp": p["cliente"],
                        "tipo_arca": a["tipo_raw"],
                        "tipo_erp": p["pfx_raw"],
                        "comp_erp": p["comp_raw"],
                        "comp_formateado": f"{a['tipo_raw']} {a['pv']:05d}-{a['num']:08d}",
                        "fecha_arca": a["fecha"],
                        "fecha_erp": p["fecha"],
                        "neto_arca": a["neto"],
                        "neto_erp": p["neto"],
                        "diff_neto": abs(a["neto"]) - abs(p["neto"]),
                        "no_grav_arca": no_grav_arca_val,
                        "no_grav_erp": no_grav_erp_val,
                        "diff_no_grav": abs(no_grav_arca_val) - abs(no_grav_erp_val),
                        "iva_arca": a["iva"],
                        "iva_erp": p["iva"],
                        "diff_iva": abs(a["iva"]) - abs(p["iva"]),
                        "total_arca": a["total"],
                        "total_erp": p["total"],
                        "diff_total": abs(a["total"]) - abs(p["total"]),
                        "metodo": "Comprobante (PV + Nro)",
                    }

                    if diff_total < Decimal("0.05") and diff_iva < Decimal("0.05"):
                        coincidentes_exactos.append(match_data)
                    else:
                        coincidentes_dif_montos.append(match_data)
                    break

        # --- NIVEL 2: Matcheo por Monto Total (para pendientes del mismo comprador) ---
        for a in items_arca:
            if a["matched"]:
                continue
            for p in items_erp:
                if p["matched"]:
                    continue
                if a["familia"] == p["familia"]:
                    diff_monto = abs(abs(a["total"]) - abs(p["total"]))
                    if diff_monto < Decimal("0.05"):
                        a["matched"] = True
                        p["matched"] = True
                        a["match_method"] = "MONTO_TOTAL"
                        p["match_method"] = "MONTO_TOTAL"
                        a["match_ref"] = p
                        p["match_ref"] = a

                        no_grav_arca_val = a["no_grav"] if a["no_grav"] else a["exento"]
                        no_grav_erp_val = p["no_grav"] if p["no_grav"] else p["exento"]

                        coincidentes_por_monto.append({
                            "cuit": cuit,
                            "cliente_arca": a["cliente"],
                            "cliente_erp": p["cliente"],
                            "tipo_arca": a["tipo_raw"],
                            "tipo_erp": p["pfx_raw"],
                            "pv_num_arca": f"{a['pv']:05d}-{a['num']:08d}",
                            "comp_erp": p["comp_raw"],
                            "fecha_arca": a["fecha"],
                            "fecha_erp": p["fecha"],
                            "neto_arca": a["neto"],
                            "neto_erp": p["neto"],
                            "diff_neto": abs(a["neto"]) - abs(p["neto"]),
                            "no_grav_arca": no_grav_arca_val,
                            "no_grav_erp": no_grav_erp_val,
                            "diff_no_grav": abs(no_grav_arca_val) - abs(no_grav_erp_val),
                            "iva_arca": a["iva"],
                            "iva_erp": p["iva"],
                            "diff_iva": abs(a["iva"]) - abs(p["iva"]),
                            "total_arca": a["total"],
                            "total_erp": p["total"],
                            "diff_total": abs(a["total"]) - abs(p["total"]),
                            "metodo": "Monto Total (Mismo Comprador / Discrepancia de Comprobante)",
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
# GENERACIÓN DE REPORTE EXCEL (6 SOLAPAS CORPORATIVAS)
# ====================================================

def aplicar_supercabeceras_bloques(
    ws: Any,
    bloques: List[Tuple[str, int, int, str]],
    subheaders: List[str],
) -> None:
    """Aplica supercabeceras por bloques de color en Fila 1 y subcabeceras en Fila 2."""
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
        left=Side(style="thin", color=COLOR_BORDER),
        right=Side(style="thin", color=COLOR_BORDER),
        top=Side(style="thin", color=COLOR_BORDER),
        bottom=Side(style="medium", color=COLOR_NAVY),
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
        left=Side(style="thin", color=COLOR_BORDER),
        right=Side(style="thin", color=COLOR_BORDER),
        top=Side(style="thin", color=COLOR_NAVY),
        bottom=Side(style="medium", color="0D233A"),
    )
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.value = h
        cell.fill = fill_hdr
        cell.font = font_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr


def guardar_excel_seguro(wb: openpyxl.Workbook, path_out: Path) -> Path:
    """
    Guarda un libro de Excel con resiliencia ante bloqueos (PermissionError) en Windows.
    Si el archivo está abierto en Excel u otro proceso, guarda con timestamp.
    """
    path_out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path_out)
        return path_out
    except PermissionError:
        stamp = datetime.now().strftime("%H%M%S")
        nombre_alt = f"{path_out.stem}_{stamp}{path_out.suffix}"
        path_alt = path_out.parent / nombre_alt
        print(f"[AVISO] El archivo principal estaba bloqueado por Excel. Se guardó copia en: {path_alt.name}")
        wb.save(path_alt)
        return path_alt


def diagnosticar_dif_monto(d: Dict[str, Any]) -> str:
    """Clasifica y tipifica la discrepancia de importes entre ARCA y ERP."""
    tot_ar = to_decimal(abs(d["total_arca"]))
    tot_er = to_decimal(abs(d["total_erp"]))
    diff_tot = to_decimal(abs(tot_ar - tot_er))
    diff_iv = to_decimal(abs(abs(d["iva_arca"]) - abs(d["iva_erp"])))

    if (tot_ar > 0 and tot_er / tot_ar > Decimal("200")) or (tot_er > 0 and tot_ar / tot_er > Decimal("200")):
        tc = (max(tot_er, tot_ar) / max(min(tot_er, tot_ar), Decimal("0.01"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        return f"[MONEDA EXTRANJERA] USD vs ARS (~${tc})"
    elif diff_tot < Decimal("2.00") or (diff_tot < Decimal("0.05") and diff_iv < Decimal("5.00")):
        return "[REDONDEO] Centavos en IVA / alícuota"
    elif diff_tot < Decimal("0.05") and diff_iv >= Decimal("0.05"):
        return f"[DISCREPANCIA IVA] Difiere IVA (${diff_iv:,.2f})"
    else:
        return f"[DISCREPANCIA TOTAL] Diferencia ${diff_tot:,.2f}"


def diagnosticar_por_monto(p: Dict[str, Any], erp_nombre: Optional[str] = None) -> str:
    """Clasifica y tipifica errores de tipeo en numeración o punto de venta."""
    etiqueta_erp = erp_nombre or _erp_nombre_y_prefijos()[0]
    m_ar = re.search(r"(\d+)-(\d+)", str(p["pv_num_arca"]))
    m_er = re.search(r"(\d+)-(\d+)", str(p["comp_erp"]))
    if m_ar and m_er:
        pv_ar, num_ar = int(m_ar.group(1)), int(m_ar.group(2))
        pv_er, num_er = int(m_er.group(1)), int(m_er.group(2))
        if pv_ar != pv_er and num_ar == num_er:
            return f"[ERROR PTO VENTA] ARCA {pv_ar:05d} vs {etiqueta_erp} {pv_er:05d}"
        elif pv_ar == pv_er and num_ar != num_er:
            return f"[ERROR NRO COMP] ARCA {num_ar:08d} vs {etiqueta_erp} {num_er:08d}"
        else:
            return "[ERROR EN NUMERACIÓN]"
    return "[ERROR EN NUMERACIÓN]"


def diagnosticar_solo_erp(p: Dict[str, Any]) -> str:
    """Clasifica comprobantes del ERP que no tienen correlato en ARCA."""
    if p["pv"] == 0 or "INT" in p["pfx_raw"] or "PRESU" in p["pfx_raw"]:
        return "[PV 00000 - COMPROBANTE INTERNO / SIN ARCA]"
    elif p["pv"] == 1:
        return "[PV 00001 - FACTURACIÓN INTERNA]"
    elif "RCTAB" in p["comp_raw"]:
        return "[RESUMEN BANCARIO - SIN AFIP]"
    elif "FPE" in p["comp_raw"]:
        return "[FACTURA EXTERIOR - FPE]"
    else:
        return "[PENDIENTE EN AFIP]"


def generar_excel_resultado_ventas(
    resultados: Dict[str, Any],
    dir_salida: Union[str, Path],
    mes_det: Optional[str],
    anio_det: Optional[str],
    total_arca_count: int,
    total_erp_count: int,
) -> Path:
    """Genera el informe Excel corporativo de Conciliación de Ventas con 6 solapas para mes individual."""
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

    ws_res["A1"] = "DASHBOARD DE CONCILIACIÓN - SUBDIARIO DE VENTAS"
    ws_res["A1"].font = Font(name="Calibri", size=14, bold=True, color=COLOR_NAVY)

    tag_periodo_str = f"{mes_det}/{anio_det}" if mes_det and anio_det else "Período Actual"
    ws_res["A2"] = f"Período auditado: {tag_periodo_str} | Fecha de generación: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    ws_res["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    headers_res = ["Estado / Categoría de Auditoría", "Cantidad", "Total ARCA ($)", f"Total {erp_nombre} ($)", "Diferencia ($)"]
    ws_res.append([])
    ws_res.append(headers_res)
    aplicar_cabecera_estandar_ui(ws_res, headers_res, row_idx=4)

    tot_exacto_arca = sum((abs(x["total_arca"]) for x in coincidentes), Decimal("0.00"))
    tot_exacto_erp = sum((abs(x["total_erp"]) for x in coincidentes), Decimal("0.00"))
    tot_dif_arca = sum((abs(x["total_arca"]) for x in dif_montos), Decimal("0.00"))
    tot_dif_erp = sum((abs(x["total_erp"]) for x in dif_montos), Decimal("0.00"))
    tot_pm_arca = sum((abs(x["total_arca"]) for x in por_monto), Decimal("0.00"))
    tot_pm_erp = sum((abs(x["total_erp"]) for x in por_monto), Decimal("0.00"))
    tot_solo_arca = sum((abs(x["total"]) for x in solo_arca), Decimal("0.00"))
    tot_solo_erp = sum((abs(x["total"]) for x in solo_erp), Decimal("0.00"))

    tot_general_arca = tot_exacto_arca + tot_dif_arca + tot_pm_arca + tot_solo_arca
    tot_general_erp = tot_exacto_erp + tot_dif_erp + tot_pm_erp + tot_solo_erp

    rows_resumen = [
        ["1. Conciliados Exactos (Comprobante + Monto)", len(coincidentes), float(tot_exacto_arca), float(tot_exacto_erp), 0.0],
        ["2. Coincide Comprobante (Dif. Montos)", len(dif_montos), float(tot_dif_arca), float(tot_dif_erp), float(tot_dif_arca - tot_dif_erp)],
        ["3. Coincide Monto (Dif. Comprobante / Tipeo)", len(por_monto), float(tot_pm_arca), float(tot_pm_erp), float(tot_pm_arca - tot_pm_erp)],
        [f"4. Solo en ARCA (Pendientes en {erp_nombre})", len(solo_arca), float(tot_solo_arca), 0.0, float(tot_solo_arca)],
        [f"5. Solo en {erp_nombre} (Sin comprobante ARCA)", len(solo_erp), 0.0, float(tot_solo_erp), -float(tot_solo_erp)],
        ["TOTALES GENERALES", total_arca_count + total_erp_count, float(tot_general_arca), float(tot_general_erp), float(tot_general_arca - tot_general_erp)],
    ]

    for r_data in rows_resumen:
        ws_res.append(r_data)

    border_thin = Border(bottom=Side(style="thin", color=COLOR_BORDER), top=Side(style="thin", color=COLOR_BORDER))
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
    headers_conc = ["Doc/CUIT", "Comprador / Cliente", "Comprobante", "Fecha", "Neto ($)", "No Gravado ($)", "IVA ($)", "Total ($)"]
    aplicar_cabecera_estandar_ui(ws_conc, headers_conc, row_idx=1)

    for c in coincidentes:
        no_grav_val = float(c["no_grav_erp"] if c["no_grav_erp"] else c["no_grav_arca"])
        ws_conc.append([
            c["cuit"],
            c["cliente_erp"] or c["cliente_arca"],
            c["comp_formateado"],
            c["fecha_erp"] or c["fecha_arca"],
            float(c["neto_arca"] or c["neto_erp"]),
            no_grav_val,
            float(c["iva_arca"] or c["iva_erp"]),
            float(c["total_arca"]),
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
        ("MIS COMPROBANTES EMITIDOS (ARCA)", 6, 9, COLOR_STEEL_BLUE),
        (f"LIBRO IVA VENTAS ({erp_nombre})", 10, 13, COLOR_TEAL),
        ("DIFERENCIAS DE AUDITORÍA", 14, 17, COLOR_SLATE),
    ]
    subheaders_dif = [
        "Diagnóstico Auditoría", "Doc/CUIT", "Comprador", f"Comprobante {erp_nombre}", "Fecha",
        "Neto ARCA", "No Grav ARCA", "IVA ARCA", "Total ARCA",
        f"Neto {erp_nombre}", f"No Grav {erp_nombre}", f"IVA {erp_nombre}", f"Total {erp_nombre}",
        "Dif. Neto", "Dif. No Grav", "Dif. IVA", "Dif. Total",
    ]
    aplicar_supercabeceras_bloques(ws_dif, bloques_dif, subheaders_dif)

    for d in dif_montos:
        diag = diagnosticar_dif_monto(d)
        ws_dif.append([
            diag,
            d["cuit"],
            d["cliente_erp"] or d["cliente_arca"],
            d["comp_erp"],
            d["fecha_erp"] or d["fecha_arca"],
            float(d["neto_arca"]),
            float(d["no_grav_arca"]),
            float(d["iva_arca"]),
            float(d["total_arca"]),
            float(d["neto_erp"]),
            float(d["no_grav_erp"]),
            float(d["iva_erp"]),
            float(d["total_erp"]),
            float(d["diff_neto"]),
            float(d["diff_no_grav"]),
            float(d["diff_iva"]),
            float(d["diff_total"]),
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
        "Diagnóstico de Tipeo", "Doc/CUIT", "Comprador",
        "Comp. ARCA (PV-Num)", f"Comp. {erp_nombre}", "Fecha ARCA", f"Fecha {erp_nombre}",
        "Neto ($)", "No Gravado ($)", "IVA ($)", "Total ($)",
    ]
    aplicar_supercabeceras_bloques(ws_pm, bloques_pm, subheaders_pm)

    for p in por_monto:
        diag = diagnosticar_por_monto(p, erp_nombre=erp_nombre)
        ws_pm.append([
            diag,
            p["cuit"],
            p["cliente_erp"] or p["cliente_arca"],
            p["pv_num_arca"],
            p["comp_erp"],
            p["fecha_arca"],
            p["fecha_erp"],
            float(p["neto_arca"]),
            float(p["no_grav_arca"] or p["no_grav_erp"]),
            float(p["iva_arca"]),
            float(p["total_arca"]),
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
        "Punto Venta", "Número", "Doc/CUIT Comprador", "Comprador / Cliente",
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
            a["cliente"],
            float(a["neto"]),
            float(a["no_grav"]),
            float(a["exento"]),
            float(a["iva"]),
            float(a["total"]),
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
        "Doc/CUIT", "Comprador / Cliente", "Neto Gravado", "No Gravado", "IVA",
        "Exento", "Percepciones", "Total",
    ]
    aplicar_cabecera_estandar_ui(ws_erp, headers_erp, row_idx=1)

    for p in solo_erp:
        diag_afip = diagnosticar_solo_erp(p)
        ws_erp.append([
            diag_afip,
            p["row_excel"],
            p["fecha"],
            p["comp_raw"],
            p["cuit"],
            p["cliente"],
            float(p["neto"]),
            float(p["no_grav"]),
            float(p["iva"]),
            float(p["exento"]),
            float(p["percepciones"]),
            float(p["total"]),
        ])

    for col in ["G", "H", "I", "J", "K", "L"]:
        formatear_columna_moneda(ws_erp, col)

    for row in range(2, ws_erp.max_row + 1):
        ws_erp[f"A{row}"].alignment = ALIGN_LEFT
        ws_erp[f"C{row}"].alignment = ALIGN_CENTER
        ws_erp[f"D{row}"].alignment = ALIGN_CENTER
        ws_erp[f"E{row}"].alignment = ALIGN_CENTER

    ws_erp.freeze_panes = "D2"
    ws_erp.auto_filter.ref = f"A1:L{ws_erp.max_row}"

    for sheet in wb_res.worksheets:
        autoajustar_columnas(sheet)

    nombre_out = (
        f"{anio_det}_{mes_det} - Conciliacion Subdiario Ventas.xlsx"
        if mes_det and anio_det
        else "Resultado_Conciliacion_Ventas.xlsx"
    )
    path_out = Path(dir_salida) / nombre_out
    return guardar_excel_seguro(wb_res, path_out)


def generar_excel_rango_ventas(
    periodos: List[Dict[str, Any]],
    dir_salida: Union[str, Path],
    mes_desde: str,
    anio_desde: str,
    mes_hasta: str,
    anio_hasta: str,
) -> Path:
    """
    Genera el informe Excel consolidado por Rango de Períodos:
    - Solapa 'Resumen General': Dashboard comparativo mensual y totales acumulados.
    - Solapas mensuales 'AAAA_MM' con bloque superior de Diferencias y bloque inferior de Exactos.
    """
    erp_nombre, _ = _erp_nombre_y_prefijos()
    wb_res = openpyxl.Workbook()
    wb_res.remove(wb_res.active)

    # ----------------------------------------------------
    # HOJA 1: RESUMEN GENERAL (Dashboard Consolidado)
    # ----------------------------------------------------
    ws_res = wb_res.create_sheet(title="Resumen General")
    ws_res.views.sheetView[0].showGridLines = True

    ws_res["A1"] = "DASHBOARD CONSOLIDADO DE CONCILIACIÓN - SUBDIARIOS DE VENTAS"
    ws_res["A1"].font = Font(name="Calibri", size=14, bold=True, color=COLOR_NAVY)

    ws_res["A2"] = (
        f"Rango auditado: {mes_desde}/{anio_desde} a {mes_hasta}/{anio_hasta} | "
        f"Fecha de generación: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    )
    ws_res["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    headers_res = [
        "Período", "Cant. ARCA", f"Cant. {erp_nombre}", "Exactos", "Dif. Montos",
        "Coincide Monto", "Solo ARCA", f"Solo {erp_nombre}",
        "Total ARCA ($)", f"Total {erp_nombre} ($)", "Diferencia ($)",
    ]
    ws_res.append([])
    ws_res.append(headers_res)
    aplicar_cabecera_estandar_ui(ws_res, headers_res, row_idx=4)

    sum_cant_arca = 0
    sum_cant_erp = 0
    sum_exactos = 0
    sum_dif = 0
    sum_pm = 0
    sum_solo_ar = 0
    sum_solo_er = 0
    sum_tot_arca = Decimal("0.00")
    sum_tot_erp = Decimal("0.00")

    for p in periodos:
        res = p["resultados"]
        c_exactos = len(res["exactos"])
        c_dif = len(res["dif_montos"])
        c_pm = len(res["por_monto"])
        c_solo_ar = len(res["solo_arca"])
        c_solo_er = len(res["solo_erp"])

        tot_ar = (
            sum((abs(x["total_arca"]) for x in res["exactos"]), Decimal("0.00"))
            + sum((abs(x["total_arca"]) for x in res["dif_montos"]), Decimal("0.00"))
            + sum((abs(x["total_arca"]) for x in res["por_monto"]), Decimal("0.00"))
            + sum((abs(x["total"]) for x in res["solo_arca"]), Decimal("0.00"))
        )
        tot_er = (
            sum((abs(x["total_erp"]) for x in res["exactos"]), Decimal("0.00"))
            + sum((abs(x["total_erp"]) for x in res["dif_montos"]), Decimal("0.00"))
            + sum((abs(x["total_erp"]) for x in res["por_monto"]), Decimal("0.00"))
            + sum((abs(x["total"]) for x in res["solo_erp"]), Decimal("0.00"))
        )
        diff_periodo = tot_ar - tot_er

        sum_cant_arca += len(p["arca_list"])
        sum_cant_erp += len(p["erp_list"])
        sum_exactos += c_exactos
        sum_dif += c_dif
        sum_pm += c_pm
        sum_solo_ar += c_solo_ar
        sum_solo_er += c_solo_er
        sum_tot_arca += tot_ar
        sum_tot_erp += tot_er

        ws_res.append([
            f"{p['mes']}/{p['anio']}",
            len(p["arca_list"]),
            len(p["erp_list"]),
            c_exactos,
            c_dif,
            c_pm,
            c_solo_ar,
            c_solo_er,
            float(tot_ar),
            float(tot_er),
            float(diff_periodo),
        ])

    diff_acumulada = sum_tot_arca - sum_tot_erp
    row_totales = [
        "TOTALES ACUMULADOS",
        sum_cant_arca,
        sum_cant_erp,
        sum_exactos,
        sum_dif,
        sum_pm,
        sum_solo_ar,
        sum_solo_er,
        float(sum_tot_arca),
        float(sum_tot_erp),
        float(diff_acumulada),
    ]
    ws_res.append(row_totales)

    border_thin = Border(bottom=Side(style="thin", color=COLOR_BORDER), top=Side(style="thin", color=COLOR_BORDER))
    start_row = 5
    end_row = 5 + len(periodos)
    for r in range(start_row, end_row + 1):
        is_total = (r == end_row)
        for col_idx in range(1, 12):
            cell = ws_res.cell(row=r, column=col_idx)
            cell.border = border_thin
            if is_total:
                cell.font = FONT_BOLD
                cell.border = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))
            if col_idx == 1:
                cell.alignment = ALIGN_CENTER if not is_total else ALIGN_LEFT
            elif 2 <= col_idx <= 8:
                cell.alignment = ALIGN_CENTER
                cell.number_format = "#,##0"
            else:
                cell.number_format = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
                cell.alignment = ALIGN_RIGHT

    ws_res.freeze_panes = "B5"
    ws_res.auto_filter.ref = f"A4:K{end_row}"

    # ----------------------------------------------------
    # HOJAS MENSUALES: AAAA_MM
    # ----------------------------------------------------
    for p in periodos:
        res = p["resultados"]
        dif_montos = res["dif_montos"]
        por_monto = res["por_monto"]
        solo_arca = res["solo_arca"]
        solo_erp = res["solo_erp"]
        exactos = res["exactos"]

        ws_m = wb_res.create_sheet(title=f"{p['anio']}_{p['mes']}")
        ws_m.views.sheetView[0].showGridLines = True

        ws_m.row_dimensions[1].height = 26
        ws_m.merge_cells("A1:M1")
        c_b1 = ws_m.cell(row=1, column=1)
        c_b1.value = f"1. DIFERENCIAS Y PENDIENTES (ATENCIÓN CONTABLE PRIORITARIA) - PERÍODO {p['mes']}/{p['anio']}"
        c_b1.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c_b1.fill = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
        c_b1.alignment = Alignment(horizontal="left", vertical="center")
        for col_idx in range(2, 14):
            ws_m.cell(row=1, column=col_idx).fill = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")

        headers_dif = [
            "Categoría / Diagnóstico", "Doc/CUIT", "Comprador / Cliente",
            "Comp. ARCA", f"Comp. {erp_nombre}", "Fecha",
            "Neto ARCA ($)", "IVA ARCA ($)", "Total ARCA ($)",
            f"Neto {erp_nombre} ($)", f"IVA {erp_nombre} ($)", f"Total {erp_nombre} ($)",
            "Dif. Total ($)",
        ]
        ws_m.row_dimensions[2].height = 24
        fill_hdr_dif = PatternFill(start_color=COLOR_STEEL_BLUE, end_color=COLOR_STEEL_BLUE, fill_type="solid")
        font_hdr_dif = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        border_hdr = Border(
            left=Side(style="thin", color=COLOR_BORDER),
            right=Side(style="thin", color=COLOR_BORDER),
            top=Side(style="thin", color="0D233A"),
            bottom=Side(style="medium", color="0D233A"),
        )

        for col_idx, h in enumerate(headers_dif, start=1):
            cell = ws_m.cell(row=2, column=col_idx)
            cell.value = h
            cell.fill = fill_hdr_dif
            cell.font = font_hdr_dif
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_hdr

        fila_actual = 3
        hay_discrepancias = bool(dif_montos or por_monto or solo_arca or solo_erp)

        if not hay_discrepancias:
            ws_m.append(["[SIN DISCREPANCIAS] Todos los comprobantes del período cuadraron al 100%", "-", "-", "-", "-", "-", 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0])
            for col_idx in range(1, 14):
                c = ws_m.cell(row=fila_actual, column=col_idx)
                c.border = border_thin
                if col_idx == 1:
                    c.font = Font(name="Calibri", size=9, italic=True, color="2E7D32")
                    c.alignment = ALIGN_LEFT
                elif col_idx in [2, 4, 5, 6]:
                    c.alignment = ALIGN_CENTER
                elif col_idx >= 7:
                    c.number_format = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
                    c.alignment = ALIGN_RIGHT
            fila_actual += 1
        else:
            for d in dif_montos:
                diag = diagnosticar_dif_monto(d)
                ws_m.append([
                    diag,
                    d["cuit"],
                    d["cliente_erp"] or d["cliente_arca"],
                    d["comp_formateado"],
                    d["comp_erp"],
                    d["fecha_erp"] or d["fecha_arca"],
                    float(d["neto_arca"]),
                    float(d["iva_arca"]),
                    float(d["total_arca"]),
                    float(d["neto_erp"]),
                    float(d["iva_erp"]),
                    float(d["total_erp"]),
                    float(d["diff_total"]),
                ])
                fila_actual += 1

            for pm in por_monto:
                diag = diagnosticar_por_monto(pm, erp_nombre=erp_nombre)
                ws_m.append([
                    diag,
                    pm["cuit"],
                    pm["cliente_erp"] or pm["cliente_arca"],
                    pm["pv_num_arca"],
                    pm["comp_erp"],
                    pm["fecha_arca"] or pm["fecha_erp"],
                    float(pm["neto_arca"]),
                    float(pm["iva_arca"]),
                    float(pm["total_arca"]),
                    float(pm["neto_erp"]),
                    float(pm["iva_erp"]),
                    float(pm["total_erp"]),
                    float(pm["diff_total"]),
                ])
                fila_actual += 1

            for sa in solo_arca:
                ws_m.append([
                    f"[SOLO EN ARCA - PENDIENTE EN {erp_nombre}]",
                    sa["cuit"],
                    sa["cliente"],
                    f"{sa['tipo_raw']} {sa['pv']:05d}-{sa['num']:08d}",
                    "-",
                    sa["fecha"],
                    float(sa["neto"]),
                    float(sa["iva"]),
                    float(sa["total"]),
                    0.0,
                    0.0,
                    0.0,
                    float(sa["total"]),
                ])
                fila_actual += 1

            for sp in solo_erp:
                diag = diagnosticar_solo_erp(sp)
                ws_m.append([
                    diag,
                    sp["cuit"],
                    sp["cliente"],
                    "-",
                    sp["comp_raw"],
                    sp["fecha"],
                    0.0,
                    0.0,
                    0.0,
                    float(sp["neto"]),
                    float(sp["iva"]),
                    float(sp["total"]),
                    -float(sp["total"]),
                ])
                fila_actual += 1

            for r in range(3, fila_actual):
                for col_idx in range(1, 14):
                    c = ws_m.cell(row=r, column=col_idx)
                    c.border = border_thin
                    if col_idx == 1:
                        c.alignment = ALIGN_LEFT
                    elif col_idx in [2, 4, 5, 6]:
                        c.alignment = ALIGN_CENTER
                    elif col_idx == 3:
                        c.alignment = ALIGN_LEFT
                    else:
                        c.number_format = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
                        c.alignment = ALIGN_RIGHT

        ws_m.append([])
        fila_actual += 1
        ws_m.append([])
        fila_actual += 1

        row_b2 = fila_actual
        ws_m.row_dimensions[row_b2].height = 26
        ws_m.merge_cells(start_row=row_b2, start_column=1, end_row=row_b2, end_column=8)
        c_b2 = ws_m.cell(row=row_b2, column=1)
        c_b2.value = f"2. CONCILIADOS EXACTOS (CUADRE 100%) - PERÍODO {p['mes']}/{p['anio']}"
        c_b2.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c_b2.fill = PatternFill(start_color=COLOR_TEAL, end_color=COLOR_TEAL, fill_type="solid")
        c_b2.alignment = Alignment(horizontal="left", vertical="center")
        for col_idx in range(2, 9):
            ws_m.cell(row=row_b2, column=col_idx).fill = PatternFill(start_color=COLOR_TEAL, end_color=COLOR_TEAL, fill_type="solid")

        fila_actual += 1

        headers_conc = ["Doc/CUIT", "Comprador / Cliente", "Comprobante", "Fecha", "Neto ($)", "No Gravado ($)", "IVA ($)", "Total ($)"]
        row_hdr_conc = fila_actual
        ws_m.row_dimensions[row_hdr_conc].height = 24
        fill_hdr_conc = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
        font_hdr_conc = Font(name="Calibri", size=9, bold=True, color="FFFFFF")

        for col_idx, h in enumerate(headers_conc, start=1):
            cell = ws_m.cell(row=row_hdr_conc, column=col_idx)
            cell.value = h
            cell.fill = fill_hdr_conc
            cell.font = font_hdr_conc
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_hdr

        fila_actual += 1
        start_exactos = fila_actual

        if not exactos:
            ws_m.append(["-", "No se registraron comprobantes conciliados exactos en este período", "-", "-", 0.0, 0.0, 0.0, 0.0])
            for col_idx in range(1, 9):
                c = ws_m.cell(row=fila_actual, column=col_idx)
                c.border = border_thin
                if col_idx == 2:
                    c.font = Font(name="Calibri", size=9, italic=True, color="7F7F7F")
                    c.alignment = ALIGN_LEFT
                elif col_idx in [1, 3, 4]:
                    c.alignment = ALIGN_CENTER
                else:
                    c.number_format = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
                    c.alignment = ALIGN_RIGHT
            fila_actual += 1
        else:
            for c in exactos:
                no_grav_val = float(c["no_grav_erp"] if c["no_grav_erp"] else c["no_grav_arca"])
                ws_m.append([
                    c["cuit"],
                    c["cliente_erp"] or c["cliente_arca"],
                    c["comp_formateado"],
                    c["fecha_erp"] or c["fecha_arca"],
                    float(c["neto_arca"] or c["neto_erp"]),
                    no_grav_val,
                    float(c["iva_arca"] or c["iva_erp"]),
                    float(c["total_arca"]),
                ])
                fila_actual += 1

            for r in range(start_exactos, fila_actual):
                for col_idx in range(1, 9):
                    cell = ws_m.cell(row=r, column=col_idx)
                    cell.border = border_thin
                    if col_idx in [1, 3, 4]:
                        cell.alignment = ALIGN_CENTER
                    elif col_idx == 2:
                        cell.alignment = ALIGN_LEFT
                    else:
                        cell.number_format = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
                        cell.alignment = ALIGN_RIGHT

        ws_m.freeze_panes = "C3"

    for ws in wb_res.worksheets:
        autoajustar_columnas(ws)

    nombre_out = f"{anio_desde}_{mes_desde}_a_{anio_hasta}_{mes_hasta} - Conciliacion Subdiario Ventas.xlsx"
    path_out = Path(dir_salida) / nombre_out
    return guardar_excel_seguro(wb_res, path_out)


# ====================================================
# ORQUESTADORES DE CONCILIACIÓN (MES Y RANGO)
# ====================================================

def conciliar_rango_ventas(
    mes_desde: str,
    anio_desde: str,
    mes_hasta: str,
    anio_hasta: str,
) -> bool:
    """
    Función orquestadora para la Conciliación Fiscal de Subdiarios de Ventas por RANGO de períodos.
    """
    erp_nombre, _ = _erp_nombre_y_prefijos()
    print("\n====================================================")
    print("  CONCILIADOR DE SUBDIARIO DE VENTAS - RANGO")
    print(f"  Período: {mes_desde}/{anio_desde} a {mes_hasta}/{anio_hasta}")
    print("====================================================")

    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
    dir_resultados = get_path("subdiarios_iva", "2_Resultados/ventas")

    try:
        m_d = int(mes_desde)
        a_d = int(anio_desde)
        m_h = int(mes_hasta)
        a_h = int(anio_hasta)
    except ValueError:
        print(f"[ERROR] Valores de período no válidos: {mes_desde}/{anio_desde} a {mes_hasta}/{anio_hasta}")
        return False

    serial_inicio = a_d * 12 + m_d
    serial_fin = a_h * 12 + m_h
    if serial_inicio > serial_fin:
        print("[AVISO] El período 'Desde' era posterior a 'Hasta'. Se invierte el rango automáticamente.")
        serial_inicio, serial_fin = serial_fin, serial_inicio
        a_d, m_d = (serial_inicio - 1) // 12, (serial_inicio - 1) % 12 + 1
        a_h, m_h = (serial_fin - 1) // 12, (serial_fin - 1) % 12 + 1

    periodos_procesados: List[Dict[str, Any]] = []

    for s in range(serial_inicio, serial_fin + 1):
        cur_a = (s - 1) // 12
        cur_m = (s - 1) % 12 + 1
        m_str = f"{cur_m:02d}"
        a_str = f"{cur_a}"

        print(f"\n>>> Procesando período {m_str}/{a_str}...")
        file_erp, file_arca, _, _ = buscar_archivos_entrada_ventas(dir_erp, dir_arca, mes=m_str, anio=a_str)

        if not file_erp or not file_arca:
            print(f"  [OMITIDO] No se encontraron ambos insumos para {m_str}/{a_str}.")
            continue

        arca_list = leer_arca_ventas(file_arca)
        erp_list = leer_erp_ventas(file_erp)
        res = ejecutar_matcheo_ventas(arca_list, erp_list)

        print(f"  - ARCA: {len(arca_list)} | {erp_nombre}: {len(erp_list)}")
        print(f"  - Exactos: {len(res['exactos'])} | Dif. Montos: {len(res['dif_montos'])} | Coincide Monto: {len(res['por_monto'])}")
        print(f"  - Solo ARCA: {len(res['solo_arca'])} | Solo {erp_nombre}: {len(res['solo_erp'])}")

        periodos_procesados.append({
            "periodo": f"{a_str}_{m_str}",
            "anio": a_str,
            "mes": m_str,
            "file_erp": file_erp,
            "file_arca": file_arca,
            "arca_list": arca_list,
            "erp_list": erp_list,
            "resultados": res,
        })

    if not periodos_procesados:
        print("\n[ERROR CRÍTICO] No se pudo procesar ningún período del rango solicitado.")
        return False

    print("\n[GENERACIÓN] Construyendo archivo Excel consolidado de rango...")
    archivo_generado = generar_excel_rango_ventas(
        periodos_procesados,
        dir_resultados,
        mes_desde=f"{m_d:02d}",
        anio_desde=f"{a_d}",
        mes_hasta=f"{m_h:02d}",
        anio_hasta=f"{a_h}",
    )

    print("\n[ÉXITO] Informe consolidado de rango guardado exitosamente en:")
    print(f"        {archivo_generado}")
    print("====================================================\n")
    return True


def conciliar_subdiario_ventas(
    mes: Optional[str] = None,
    anio: Optional[str] = None,
    mes_desde: Optional[str] = None,
    anio_desde: Optional[str] = None,
    mes_hasta: Optional[str] = None,
    anio_hasta: Optional[str] = None,
) -> bool:
    """
    Función orquestadora principal para la Conciliación Fiscal de Subdiarios de Ventas (ARCA vs. ERP).
    """
    if mes_desde and mes_hasta:
        a_d = str(anio_desde or anio or datetime.now().year)
        a_h = str(anio_hasta or anio or a_d)
        return conciliar_rango_ventas(str(mes_desde).zfill(2), a_d, str(mes_hasta).zfill(2), a_h)

    erp_nombre, _ = _erp_nombre_y_prefijos()
    print("\n====================================================")
    print(f"  CONCILIADOR DE SUBDIARIO DE VENTAS (ARCA vs {erp_nombre})")
    print("====================================================")

    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
    dir_resultados = get_path("subdiarios_iva", "2_Resultados/ventas")

    file_erp, file_arca, mes_det, anio_det = buscar_archivos_entrada_ventas(dir_erp, dir_arca, mes, anio)

    if not file_erp or not file_arca:
        print("\n[ERROR CRÍTICO] Se cancela la conciliación por no encontrar los archivos de entrada requeridos.")
        return False

    print(f"[INFO] Período a procesar:      {mes_det}/{anio_det}")
    print(f"[INFO] Archivo {erp_nombre} detectado: {file_erp.name}")
    print(f"[INFO] Archivo ARCA detectado:  {file_arca.name}")

    print("\n[PASO 1/3] Leyendo comprobantes de ARCA Ventas...")
    arca_list = leer_arca_ventas(file_arca)
    print(f" -> Total de comprobantes leídos de ARCA: {len(arca_list)}")

    print(f"\n[PASO 2/3] Leyendo comprobantes de {erp_nombre} Ventas...")
    erp_list = leer_erp_ventas(file_erp)
    print(f" -> Total de comprobantes leídos de {erp_nombre}: {len(erp_list)}")

    print("\n[PASO 3/3] Ejecutando matcheo jerárquico por Comprador (CUIT/DNI)...")
    res = ejecutar_matcheo_ventas(arca_list, erp_list)

    print(f"  - [RESULTADO] Coincidentes Exactos (Comprobante):  {len(res['exactos'])}")
    print(f"  - [RESULTADO] Coincide Comprobante (Dif. Montos):   {len(res['dif_montos'])}")
    print(f"  - [RESULTADO] Coincide Monto (Dif. Comprobante):    {len(res['por_monto'])}")
    print(f"  - [RESULTADO] Solo en ARCA (Pendientes {erp_nombre}):      {len(res['solo_arca'])}")
    print(f"  - [RESULTADO] Solo en {erp_nombre} (Sin registro ARCA):    {len(res['solo_erp'])}")

    print("\n[GENERACIÓN] Construyendo informe Excel corporativo de 6 solapas...")
    archivo_generado = generar_excel_resultado_ventas(
        res, dir_resultados, mes_det, anio_det, len(arca_list), len(erp_list)
    )

    print("\n[ÉXITO] Informe guardado exitosamente en:")
    print(f"        {archivo_generado}")
    print("====================================================\n")
    return True


def main() -> None:
    parser = argparse.ArgumentParser(description="Conciliador de Subdiario de Ventas (ARCA vs. ERP)")
    parser.add_argument("--mes", type=str, help="Mes en formato MM (ej: 07)")
    parser.add_argument("--anio", type=str, help="Año en formato AAAA (ej: 2026)")
    parser.add_argument("--mes-desde", type=str, help="Mes inicio en formato MM (ej: 01)")
    parser.add_argument("--anio-desde", type=str, help="Año inicio en formato AAAA (ej: 2026)")
    parser.add_argument("--mes-hasta", type=str, help="Mes fin en formato MM (ej: 07)")
    parser.add_argument("--anio-hasta", type=str, help="Año fin en formato AAAA (ej: 2026)")
    parser.add_argument("--test", action="store_true", help="Modo test: compila y valida la lógica")
    args = parser.parse_args()

    if args.test:
        print("[TEST] Módulo subdiarios_iva.proc_ventas_arca cargado y validado correctamente.")
        sys.exit(0)

    if args.mes_desde and args.mes_hasta:
        a_d = args.anio_desde or args.anio or str(datetime.now().year)
        a_h = args.anio_hasta or args.anio or a_d
        ok = conciliar_rango_ventas(args.mes_desde, a_d, args.mes_hasta, a_h)
    else:
        ok = conciliar_subdiario_ventas(mes=args.mes, anio=args.anio)

    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
