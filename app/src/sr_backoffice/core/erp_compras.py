"""
core/erp_compras.py
Parser transversal compartido para Subdiarios de Compras del ERP (.xls / .xlsx).
Reutilizado por `facturas_proveedores` (cruce de pendientes) y `subdiarios_iva`
(conciliación fiscal vs ERP) sin acoplamiento entre módulos.
"""

from __future__ import annotations

import re
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Tuple, Union

import openpyxl
import pandas as pd

from sr_backoffice.core.comprobantes import MAPEO_TIPO_ERP_A_FISCAL


def clean_cuit(val: Any) -> str:
    """Limpia el CUIT eliminando guiones, espacios y caracteres no numéricos."""
    if val is None:
        return ""
    return re.sub(r"\D", "", str(val)).strip()


def parse_erp_comp(comp_str: Any) -> Tuple[str, str, str, int, int]:
    """
    Parsea el string de comprobante del ERP (ej: 'FACPA 00001-00000141', 'N/C P 00008-00000420').
    Retorna: (comp_str, prefix_raw, tipo_canonico, pv, num)
    """
    if not comp_str:
        return ("", "", "DESCONOCIDO", 0, 0)
    comp_s = str(comp_str).strip()

    # Extraer PV y Número
    m_num = re.search(r"(\d+)-(\d+)", comp_s)
    pv = int(m_num.group(1)) if m_num else 0
    num = int(m_num.group(2)) if m_num else 0

    # Extraer Prefijo
    m_pfx = re.match(r"^(.*?)\s*(\d+-\d+)$", comp_s)
    pfx_raw = m_pfx.group(1).strip().upper() if m_pfx else comp_s.upper()

    tipo_canonico = MAPEO_TIPO_ERP_A_FISCAL.get(pfx_raw, pfx_raw)
    return (comp_s, pfx_raw, tipo_canonico, pv, num)


def leer_erp(file_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Lee el archivo de Subdiario / Libro IVA Compras exportado por el ERP.
    Soporta .xls y .xlsx, filas vacías intercaladas, y mapeo de 12 columnas:
    [Fecha, Comprobante, Proveedor, CUIT, Neto, IVA, PercIVA, PercIIBB, RetGcias, NoGrav, Total, CtaCte]
    """
    p = Path(file_path)
    if p.suffix.lower() == ".xls":
        try:
            df = pd.read_excel(p, engine="calamine", header=None).dropna(how="all")
        except Exception:
            df = pd.read_excel(p, header=None).dropna(how="all")
        rows = [tuple(r) for r in df.values]
    else:
        wb = openpyxl.load_workbook(p, data_only=True)
        try:
            sheet = wb.active
            rows = list(sheet.iter_rows(values_only=True))
        finally:
            wb.close()

    erp_list: List[Dict[str, Any]] = []
    for row_idx, r in enumerate(rows, start=1):
        if not r or len(r) < 11 or all(c is None for c in r):
            continue

        # Omitir fila si es encabezado literal
        if str(r[0]).strip().lower() == "fecha" or str(r[1]).strip().lower() == "comprobante":
            continue

        fecha_raw = r[0]
        comp_raw = r[1]
        prov_raw = r[2]
        cuit_raw = r[3]

        if fecha_raw is None or comp_raw is None or cuit_raw is None:
            continue

        # Formatear Fecha a DD/MM/YYYY para consistencia visual
        if isinstance(fecha_raw, (int, float)) and fecha_raw > 30000:
            fecha_str = (datetime(1899, 12, 30) + timedelta(days=int(fecha_raw))).strftime("%d/%m/%Y")
        elif isinstance(fecha_raw, datetime):
            fecha_str = fecha_raw.strftime("%d/%m/%Y")
        else:
            s_f = str(fecha_raw)[:10].strip()
            if re.match(r"^\d{4}-\d{2}-\d{2}$", s_f):
                p_f = s_f.split("-")
                fecha_str = f"{p_f[2]}/{p_f[1]}/{p_f[0]}"
            else:
                fecha_str = s_f

        comp_str, pfx_raw, tipo_canonico, pv, num = parse_erp_comp(comp_raw)
        cuit_clean = clean_cuit(cuit_raw)

        # Mapeo canónico del subdiario de compras del ERP:
        # Col 4: Neto, Col 5: IVA, Col 6: Perc IVA, Col 7: Perc IIBB, Col 8: Ret Gcias, Col 9: No Grav, Col 10: Total, Col 11: Cta Cte
        # Soporte de seguridad ante plantillas con columna nula en posición 4:
        offset = 1 if (r[4] is None and len(r) > 11 and r[5] is not None and isinstance(r[5], (int, float))) else 0

        neto = float(r[4 + offset] or 0) if len(r) > (4 + offset) and r[4 + offset] is not None else 0.0
        iva = float(r[5 + offset] or 0) if len(r) > (5 + offset) and r[5 + offset] is not None else 0.0
        perc_iva = float(r[6 + offset] or 0) if len(r) > (6 + offset) and r[6 + offset] is not None else 0.0
        perc_iibb = float(r[7 + offset] or 0) if len(r) > (7 + offset) and r[7 + offset] is not None else 0.0
        ret_gcias = float(r[8 + offset] or 0) if len(r) > (8 + offset) and r[8 + offset] is not None else 0.0
        no_grav = float(r[9 + offset] or 0) if len(r) > (9 + offset) and r[9 + offset] is not None else 0.0
        total = float(r[10 + offset] or 0) if len(r) > (10 + offset) and r[10 + offset] is not None else 0.0
        cta_cte = str(r[11 + offset] or "").strip() if len(r) > (11 + offset) and r[11 + offset] is not None else ""

        erp_list.append({
            "row_excel": row_idx,
            "fecha": fecha_str,
            "comp_raw": comp_str,
            "pfx_raw": pfx_raw,
            "tipo_canonico": tipo_canonico,
            "pv": pv,
            "num": num,
            "cuit": cuit_clean,
            "prov": str(prov_raw or "").strip(),
            "neto": neto,
            "iva": iva,
            "perc_iva": perc_iva,
            "perc_iibb": perc_iibb,
            "ret_gcias": ret_gcias,
            "no_grav": no_grav,
            "total": total,
            "cta_cte": cta_cte,
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })

    return erp_list
