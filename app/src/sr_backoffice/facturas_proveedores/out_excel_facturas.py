"""
facturas_proveedores/out_excel_facturas.py
Módulo generador de libros Excel corporativos para facturas de proveedores e índice acumulativo.

Responsabilidades:
1. Exportar lote contable actual a Facturas_Proveedores_Lote_Actual.xlsx con respaldo
   rotativo de Facturas_Proveedores_Lote_Anterior.xlsx.
2. Actualizar y mantener el índice histórico acumulativo Indice_Facturas_Proveedores.xlsx
   con deduplicación fiscal estricta (Capa 1).
3. Generar Facturas_Proveedores_Pendientes_ERP.xlsx con el mismo layout canónico.
4. Aplicar sistema de diseño corporativo (core.excel_writer) y resiliencia Windows (PermissionError).
"""

from __future__ import annotations

import logging
import re
import shutil
import sys
import time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, Union

import openpyxl
from openpyxl.styles import Border, Font, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.excel_writer import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    COLOR_LIGHT_BLUE,
    COLOR_NAVY,
    FILL_HEADER,
    FONT_HEADER,
    FONT_NORMAL,
    aplicar_estilo_cabecera,
    autoajustar_columnas,
    formatear_columna_moneda,
)

logger = logging.getLogger("sr_backoffice.facturas_proveedores.out_excel_facturas")

def _nombre_erp() -> str:
    try:
        nombre = str(get_erp_config().get("nombre", "ERP") or "").strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def obtener_columnas_carga_erp(erp_nombre: Optional[str] = None) -> List[str]:
    """Devuelve las 27 columnas canónicas con la etiqueta del ERP configurado."""
    etiqueta = (erp_nombre or _nombre_erp()).strip() or "ERP"
    return [
        f"Comprobante {etiqueta}" if col == "Comprobante ERP"
        else (f"Tipo {etiqueta}" if col == "Tipo ERP" else col)
        for col in COLUMNAS_CARGA_ERP
    ]


def _extraer_campo_erp(reg: Dict[str, Any], prefijo: str, fallbacks: Tuple[str, ...]) -> str:
    """Lee un campo con etiqueta dinámica de ERP (ej. 'Comprobante ERP', 'Tipo ERP')."""
    erp_nombre = _nombre_erp()
    for clave in (f"{prefijo} {erp_nombre}", f"{prefijo} ERP", *fallbacks):
        val = reg.get(clave)
        if val:
            return str(val).strip()
    pref_low = f"{prefijo.lower()} "
    for k, v in reg.items():
        if v and str(k).strip().lower().startswith(pref_low):
            return str(v).strip()
    return ""


# -------------------------------------------------------------------------
# CONSTANTES DE COLUMNAS Y FORMATO
# -------------------------------------------------------------------------
COLUMNAS_CARGA_ERP: List[str] = [
    "Período",
    "Archivo Renombrado",
    "CUIT Proveedor",
    "Proveedor",
    "Comprobante ERP",
    "Tipo ERP",
    "Pto Venta",
    "Nro Comprobante",
    "Fecha Emisión",
    "Neto Gravado",
    "IVA",
    "IVA %",
    "IIBB CABA",
    "IIBB BsAs",
    "IIBB Interior",
    "Percep. IVA",
    "No Gravado",
    "Total Factura",
    "Trazabilidad / Nro Ref",
    "Concepto Servicio",
    "C.A.E.",
    "Vto. CAE",
    "Fecha Vto",
    "Neto Normal",
    "Neto ADS",
    "Percep IVA Detalle",
    "IIBB Interior Detalle",
]

COLUMNAS_MONEDA: Set[str] = {
    "Neto Gravado",
    "IVA",
    "IIBB CABA",
    "IIBB BsAs",
    "IIBB Interior",
    "Percep. IVA",
    "No Gravado",
    "Total Factura",
    "Neto Normal",
    "Neto ADS",
}

COLUMNAS_PORCENTAJE: Set[str] = {
    "IVA %",
}

COLUMNAS_CENTRADAS: Set[str] = {
    "Período",
    "CUIT Proveedor",
    "Tipo ERP",
    "Pto Venta",
    "Nro Comprobante",
    "Fecha Emisión",
    "IVA %",
    "C.A.E.",
    "Vto. CAE",
    "Fecha Vto",
}


# -------------------------------------------------------------------------
# RESILIENCIA WINDOWS ANTE BLOQUEOS
# -------------------------------------------------------------------------
def asegurar_archivo_cerrado(ruta_archivo: Union[str, Path]) -> None:
    """
    Verifica si el archivo está libre para lectura/escritura exclusiva.
    Si está bloqueado por Excel o cualquier otro proceso en Windows, atrapa
    PermissionError/IOError e informa al usuario con instrucciones para reintentar.
    """
    path = Path(ruta_archivo)
    while True:
        try:
            if path.exists():
                with open(path, "r+b"):
                    pass
            break
        except (PermissionError, IOError) as exc:
            print("\n" + "!" * 70)
            print(" [ALERTA DE ARCHIVO EN USO] El archivo está abierto en otra aplicación:")
            print(f"   -> {path.name}")
            print(f"   Ruta: {path}")
            print(" Por favor, CIÉRRELO en Excel o en el visor correspondiente para continuar.")
            print("!" * 70)
            try:
                if sys.stdin and hasattr(sys.stdin, "isatty") and sys.stdin.isatty():
                    input(" >> Presione ENTER una vez cerrado para continuar... ")
                else:
                    time.sleep(1)
            except (EOFError, KeyboardInterrupt):
                raise exc


# -------------------------------------------------------------------------
# CONVERSIÓN Y FORMATEO DE CELDAS
# -------------------------------------------------------------------------
def _to_float(val: Any) -> float:
    """Convierte importes monetarios (Decimal, int, float, str) a float para celdas Excel."""
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, Decimal):
        return float(val)
    try:
        s = str(val).replace("$", "").replace(" ", "").strip()
        if "." in s and "," in s:
            s = s.replace(".", "").replace(",", ".")
        elif "," in s:
            s = s.replace(",", ".")
        return float(s)
    except (ValueError, TypeError):
        return 0.0


def mapear_registro_a_fila(reg: Dict[str, Any]) -> List[Any]:
    """Mapea un diccionario de factura canónico al orden exacto de COLUMNAS_CARGA_ERP."""
    neto_tot = _to_float(
        reg.get("Neto Gravado")
        if "Neto Gravado" in reg
        else (reg.get("Neto Gravado (21%)") if "Neto Gravado (21%)" in reg else reg.get("NetoGravado"))
    )
    iva_tot = _to_float(
        reg.get("IVA")
        if "IVA" in reg
        else (reg.get("IVA (21%)") if "IVA (21%)" in reg else reg.get("IVA21"))
    )

    if neto_tot > 0:
        iva_pct = round(iva_tot / neto_tot, 4)
    elif neto_tot < 0:
        iva_pct = round(abs(iva_tot) / abs(neto_tot), 4)
    else:
        iva_pct = 0.0

    if "Neto Normal" in reg and reg.get("Neto Normal") is not None:
        neto_norm = _to_float(reg.get("Neto Normal"))
    elif "Neto_Normal" in reg and reg.get("Neto_Normal") is not None:
        neto_norm = _to_float(reg.get("Neto_Normal"))
    else:
        neto_norm = neto_tot

    neto_ads = _to_float(reg.get("Neto ADS") if "Neto ADS" in reg else reg.get("Neto_ADS"))

    p_iva = _to_float(reg.get("Percep. IVA") if "Percep. IVA" in reg else reg.get("PercepIVA"))

    if "Percep IVA Detalle" in reg and reg.get("Percep IVA Detalle") and str(reg.get("Percep IVA Detalle")).strip() != "-":
        piva_det = str(reg.get("Percep IVA Detalle")).strip()
    else:
        p_5319 = _to_float(reg.get("Percep. IVA RG 5319") if "Percep. IVA RG 5319" in reg else reg.get("PercepIVA_5319"))
        p_2408 = _to_float(reg.get("Percep. IVA RG 2408") if "Percep. IVA RG 2408" in reg else reg.get("PercepIVA_2408"))
        piva_det_parts = []
        if p_5319 > 0:
            s_5319 = f"${p_5319:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            piva_det_parts.append(f"RG 5319: {s_5319}")
        if p_2408 > 0:
            s_2408 = f"${p_2408:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            piva_det_parts.append(f"RG 2408: {s_2408}")
        piva_det = " | ".join(piva_det_parts) if piva_det_parts else "-"

    if "IIBB_CABA" in reg and reg.get("IIBB_CABA") is not None:
        iibb_caba = _to_float(reg.get("IIBB_CABA"))
        iibb_bsas = _to_float(reg.get("IIBB_BsAs"))
        iibb_interior = _to_float(reg.get("IIBB_Interior"))
        iibb_interior_det = str(reg.get("IIBB_Interior_Detalle") or "-").strip()
    elif "IIBB CABA" in reg and reg.get("IIBB CABA") is not None:
        iibb_caba = _to_float(reg.get("IIBB CABA"))
        iibb_bsas = _to_float(reg.get("IIBB BsAs"))
        iibb_interior = _to_float(reg.get("IIBB Interior"))
        iibb_interior_det = str(reg.get("IIBB Interior Detalle") or "-").strip()
    elif isinstance(reg.get("DesgloseIIBB"), dict) and reg.get("DesgloseIIBB"):
        desglose = reg.get("DesgloseIIBB")
        caba_dec = Decimal("0.00")
        bsas_dec = Decimal("0.00")
        int_dec = Decimal("0.00")
        det_list = []
        for jur, amt in desglose.items():
            jur_u = str(jur).upper()
            amt_dec = Decimal(str(_to_float(amt)))
            if "CABA" in jur_u:
                caba_dec += amt_dec
            elif "BS" in jur_u or "ARBA" in jur_u:
                bsas_dec += amt_dec
            else:
                int_dec += amt_dec
                s_m = f"${float(amt_dec):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                det_list.append(f"{jur}: {s_m}")
        iibb_caba = float(caba_dec)
        iibb_bsas = float(bsas_dec)
        iibb_interior = float(int_dec)
        iibb_interior_det = " | ".join(det_list) if det_list else "-"
    else:
        prov_u = str(reg.get("Proveedor") or "").upper()
        tot_iibb = _to_float(reg.get("Percep. IIBB") if "Percep. IIBB" in reg else reg.get("PercepIIBB"))
        jur_raw = str(reg.get("JurisdiccionIIBB") or reg.get("Desglose Jurisdicciones IIBB") or reg.get("DetalleIIBB") or "").upper()

        if "LINKED" in prov_u or "CABA" in jur_raw or "AGIP" in jur_raw:
            iibb_caba = tot_iibb
            iibb_bsas = 0.0
            iibb_interior = 0.0
            iibb_interior_det = "-"
        elif "ARBA" in jur_raw or "BS" in jur_raw or "BUENOS AIRES" in jur_raw:
            iibb_caba = 0.0
            iibb_bsas = tot_iibb
            iibb_interior = 0.0
            iibb_interior_det = "-"
        elif tot_iibb > 0.0:
            iibb_caba = 0.0
            iibb_bsas = 0.0
            iibb_interior = tot_iibb
            iibb_interior_det = str(reg.get("JurisdiccionIIBB") or reg.get("Desglose Jurisdicciones IIBB") or "-")
        else:
            iibb_caba = 0.0
            iibb_bsas = 0.0
            iibb_interior = 0.0
            iibb_interior_det = "-"

    return [
        str(reg.get("Período") or reg.get("Periodo") or "").strip(),
        str(reg.get("Archivo Renombrado") or reg.get("ArchivoCanonico") or reg.get("RutaRelativa") or "").strip(),
        str(reg.get("CUIT Proveedor") or reg.get("CUIT") or "").strip(),
        str(reg.get("Proveedor") or "").strip(),
        _extraer_campo_erp(reg, "Comprobante", ("Comprobante",)),
        _extraer_campo_erp(reg, "Tipo", ("Tipo", "Tipo Comprobante")).upper(),
        str(reg.get("Pto Venta") or reg.get("PtoVenta") or "").strip(),
        str(reg.get("Nro Comprobante") or reg.get("NroComp") or "").strip(),
        str(reg.get("Fecha Emisión") or reg.get("Fecha") or "").strip(),
        neto_tot,
        iva_tot,
        iva_pct,
        iibb_caba,
        iibb_bsas,
        iibb_interior,
        p_iva,
        _to_float(reg.get("No Gravado") if "No Gravado" in reg else reg.get("NoGravado")),
        _to_float(reg.get("Total Factura") if "Total Factura" in reg else reg.get("Total")),
        str(reg.get("Trazabilidad / Nro Ref") or reg.get("TrazabilidadRef") or reg.get("NroMP") or reg.get("NroInterno") or "").strip(),
        str(reg.get("Concepto Servicio") or reg.get("ConceptoServicio") or reg.get("DetalleServicio") or "").strip(),
        str(reg.get("C.A.E.") or reg.get("CAE") or "").strip(),
        str(reg.get("Vto. CAE") or reg.get("VencCAE") or "").strip(),
        str(reg.get("Fecha Vto") or reg.get("Vencimiento") or "").strip(),
        neto_norm,
        neto_ads,
        piva_det,
        iibb_interior_det,
    ]


def aplicar_estilos_libro(ws, cols_moneda: Optional[Set[str]] = None, cols_centradas: Optional[Set[str]] = None) -> None:
    """
    Aplica el sistema visual corporativo al libro de trabajo.
    """
    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 26

    thin_side = Side(style="thin", color="D9D9D9")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    font_body = Font(name="Calibri", size=10)

    header_indices: Dict[int, str] = {}
    for col_idx, cell in enumerate(ws[1], 1):
        if cell.value:
            header_indices[col_idx] = str(cell.value).strip()

    max_row = ws.max_row
    max_col = ws.max_column

    for row_idx in range(2, max_row + 1):
        ws.row_dimensions[row_idx].height = 20
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = font_body
            cell.border = border_cell

            col_name = header_indices.get(col_idx, "")
            centradas_efectivas = (
                cols_centradas
                if cols_centradas is not None
                else (COLUMNAS_CENTRADAS | {f"Tipo {_nombre_erp()}"})
            )
            if col_name in centradas_efectivas:
                cell.alignment = ALIGN_CENTER
            elif col_name in (cols_moneda if cols_moneda is not None else COLUMNAS_MONEDA):
                cell.alignment = ALIGN_RIGHT
            else:
                cell.alignment = ALIGN_LEFT

    for col_idx, col_name in header_indices.items():
        if col_name in (cols_moneda if cols_moneda is not None else COLUMNAS_MONEDA):
            col_letter = get_column_letter(col_idx)
            formatear_columna_moneda(ws, col_letter)
        elif col_name in COLUMNAS_PORCENTAJE:
            for r_idx in range(2, max_row + 1):
                cell_p = ws.cell(row=r_idx, column=col_idx)
                cell_p.number_format = "0.0%"

    if max_row >= 1 and max_col >= 1:
        col_max_letter = get_column_letter(max_col)
        ws.auto_filter.ref = f"A1:{col_max_letter}{max_row}"

    autoajustar_columnas(ws, min_width=12, max_width=45)


# -------------------------------------------------------------------------
# GENERACIÓN DE LOTE ACTUAL (RESULTADOS)
# -------------------------------------------------------------------------
def generar_excel_lote_actual(
    registros: List[Dict[str, Any]],
    ruta_lote_actual: Union[str, Path],
    ruta_lote_anterior: Union[str, Path],
) -> Path:
    """
    Genera el libro Excel de lote actual (Facturas_Proveedores_Lote_Actual.xlsx).
    Si el archivo actual ya existe, lo respalda rotativamente hacia ruta_lote_anterior.
    """
    p_actual = Path(ruta_lote_actual)
    p_anterior = Path(ruta_lote_anterior)

    p_actual.parent.mkdir(parents=True, exist_ok=True)
    p_anterior.parent.mkdir(parents=True, exist_ok=True)

    if p_actual.exists():
        asegurar_archivo_cerrado(p_actual)
        asegurar_archivo_cerrado(p_anterior)
        shutil.copy2(p_actual, p_anterior)
        logger.info("Respaldo rotativo creado: %s", p_anterior)

    erp_nombre = _nombre_erp()
    columnas_carga = obtener_columnas_carga_erp(erp_nombre)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Carga {erp_nombre}"

    ws.append(columnas_carga)

    for reg in registros:
        row = mapear_registro_a_fila(reg)
        ws.append(row)

    aplicar_estilos_libro(ws)

    while True:
        try:
            asegurar_archivo_cerrado(p_actual)
            wb.save(p_actual)
            break
        except PermissionError:
            asegurar_archivo_cerrado(p_actual)

    logger.info("Lote actual exportado exitosamente: %s (%d registros)", p_actual, len(registros))
    return p_actual


# -------------------------------------------------------------------------
# DEDUPLICACIÓN Y ACTUALIZACIÓN DE ÍNDICE HISTÓRICO ACUMULATIVO
# -------------------------------------------------------------------------
def _extraer_clave_dict(reg: Dict[str, Any]) -> Tuple[Tuple[str, ...], Optional[Tuple[str, ...]]]:
    """
    Genera tupla primaria (PtoVenta, Tipo, NroComp, CAE) y tupla fallback (CUIT, PtoVenta, Tipo, NroComp).
    """
    pv = str(reg.get("Pto Venta") or reg.get("PtoVenta") or "").strip()
    tipo = _extraer_campo_erp(reg, "Tipo", ("Tipo", "Tipo Comprobante")).upper()
    nro = str(reg.get("Nro Comprobante") or reg.get("NroComp") or "").strip()
    cae = str(reg.get("C.A.E.") or reg.get("CAE") or "").strip()
    cuit = str(reg.get("CUIT Proveedor") or reg.get("CUIT") or "").strip()

    pv_digits = re.sub(r"\D", "", pv)
    pv_norm = pv_digits.lstrip("0") if pv_digits else pv
    nro_digits = re.sub(r"\D", "", nro)
    nro_norm = nro_digits.lstrip("0") if nro_digits else nro
    cae_digits = re.sub(r"\D", "", cae)
    cuit_digits = re.sub(r"\D", "", cuit)

    clave_fallback = ("FALLBACK", cuit_digits, pv_norm, tipo, nro_norm) if (cuit_digits or pv_norm or nro_norm) else None

    if cae_digits:
        clave_primaria = ("PRIMARY", pv_norm, tipo, nro_norm, cae_digits)
    else:
        clave_primaria = ("FALLBACK", cuit_digits, pv_norm, tipo, nro_norm)

    return clave_primaria, clave_fallback


def _extraer_clave_row(
    row_cells: Tuple[Any, ...], col_map: Dict[str, int]
) -> Tuple[Optional[Tuple[str, ...]], Optional[Tuple[str, ...]]]:
    """Extrae tuplas de deduplicación de una fila leída de openpyxl."""
    def _val(col_names: List[str]) -> str:
        for name in col_names:
            for k, idx in col_map.items():
                if name.lower() == k.lower():
                    if idx < len(row_cells):
                        v = row_cells[idx].value
                        return str(v or "").strip()
        return ""

    pv = _val(["Pto Venta", "PtoVenta", "Punto Venta"])
    tipo = _val([f"Tipo {_nombre_erp()}", "Tipo ERP", "Tipo", "Tipo Comprobante"]).upper()
    if not tipo:
        for k, idx in col_map.items():
            if k.lower().startswith("tipo ") and idx < len(row_cells):
                tipo = str(row_cells[idx].value or "").strip().upper()
                if tipo:
                    break
    nro = _val(["Nro Comprobante", "NroComp", "Numero Comprobante", "Número Comprobante"])
    cae = _val(["C.A.E.", "CAE", "C.A.E"])
    cuit = _val(["CUIT Proveedor", "CUIT", "CUIT Emisor"])

    if not pv and not nro and not cae and not cuit:
        return None, None

    pv_digits = re.sub(r"\D", "", pv)
    pv_norm = pv_digits.lstrip("0") if pv_digits else pv
    nro_digits = re.sub(r"\D", "", nro)
    nro_norm = nro_digits.lstrip("0") if nro_digits else nro
    cae_digits = re.sub(r"\D", "", cae)
    cuit_digits = re.sub(r"\D", "", cuit)

    clave_fallback = ("FALLBACK", cuit_digits, pv_norm, tipo, nro_norm) if (cuit_digits or pv_norm or nro_norm) else None

    if cae_digits:
        clave_primaria = ("PRIMARY", pv_norm, tipo, nro_norm, cae_digits)
    else:
        clave_primaria = ("FALLBACK", cuit_digits, pv_norm, tipo, nro_norm)

    return clave_primaria, clave_fallback


def actualizar_indice_maestro(
    nuevos_registros: List[Dict[str, Any]],
    ruta_indice: Union[str, Path],
) -> Tuple[int, int]:
    """
    Actualiza el índice histórico acumulativo (Indice_Facturas_Proveedores.xlsx).
    Retorna tupla: (total_acumulado, total_agregados)
    """
    p_indice = Path(ruta_indice)
    p_indice.parent.mkdir(parents=True, exist_ok=True)

    conjunto_claves: Set[Tuple[str, ...]] = set()
    total_existentes = 0
    total_agregados = 0

    erp_nombre = _nombre_erp()
    columnas_carga = obtener_columnas_carga_erp(erp_nombre)

    if not p_indice.exists():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"Carga {erp_nombre}"
        ws.append(columnas_carga)

        for reg in nuevos_registros:
            c_prim, c_fall = _extraer_clave_dict(reg)
            if c_prim in conjunto_claves or (c_fall and c_fall in conjunto_claves):
                continue

            conjunto_claves.add(c_prim)
            if c_fall:
                conjunto_claves.add(c_fall)

            row = mapear_registro_a_fila(reg)
            ws.append(row)
            total_agregados += 1

        aplicar_estilos_libro(ws)

        while True:
            try:
                asegurar_archivo_cerrado(p_indice)
                wb.save(p_indice)
                break
            except PermissionError:
                asegurar_archivo_cerrado(p_indice)

        total_acumulado = total_agregados
        logger.info("Índice maestro creado nuevo: %s (%d registros)", p_indice, total_acumulado)
        return total_acumulado, total_agregados

    asegurar_archivo_cerrado(p_indice)
    wb = openpyxl.load_workbook(p_indice)
    ws = wb.active

    col_map: Dict[str, int] = {}
    if ws.max_row >= 1:
        for idx, col_name in enumerate(columnas_carga, 1):
            curr_val = str(ws.cell(row=1, column=idx).value or "").strip()
            if curr_val != col_name:
                ws.cell(row=1, column=idx, value=col_name)
        for idx, cell in enumerate(ws[1]):
            if cell.value:
                col_name_str = str(cell.value).strip()
                if col_name_str not in col_map:
                    col_map[col_name_str] = idx
    else:
        ws.append(columnas_carga)
        for idx, col_name in enumerate(columnas_carga):
            if col_name not in col_map:
                col_map[col_name] = idx

    for r in range(2, ws.max_row + 1):
        row_cells = ws[r]
        if all(cell.value is None or str(cell.value).strip() == "" for cell in row_cells):
            continue
        total_existentes += 1
        c_prim, c_fall = _extraer_clave_row(row_cells, col_map)
        if c_prim:
            conjunto_claves.add(c_prim)
        if c_fall:
            conjunto_claves.add(c_fall)

    for reg in nuevos_registros:
        c_prim, c_fall = _extraer_clave_dict(reg)
        if c_prim in conjunto_claves or (c_fall and c_fall in conjunto_claves):
            logger.debug("Comprobante duplicado omitido en índice: %s", c_prim)
            continue

        conjunto_claves.add(c_prim)
        if c_fall:
            conjunto_claves.add(c_fall)

        row = mapear_registro_a_fila(reg)
        ws.append(row)
        total_agregados += 1

    if total_agregados > 0:
        aplicar_estilos_libro(ws)
        while True:
            try:
                asegurar_archivo_cerrado(p_indice)
                wb.save(p_indice)
                break
            except PermissionError:
                asegurar_archivo_cerrado(p_indice)

    total_acumulado = total_existentes + total_agregados
    logger.info(
        "Índice maestro actualizado: %s (Existentes: %d, Agregados: %d, Total: %d)",
        p_indice,
        total_existentes,
        total_agregados,
        total_acumulado,
    )
    return total_acumulado, total_agregados


# -------------------------------------------------------------------------
# PENDIENTES DE CARGA EN ERP
# -------------------------------------------------------------------------
COLUMNAS_PENDIENTES_ERP: List[str] = [
    "Fecha",
    "Proveedor",
    "CUIT",
    "Tipo",
    "Numero",
    "Neto",
    "IVA",
    "Percep. IIBB",
    "Jurisdicción IIBB",
    "Percep. IVA",
    "Total",
    "Estado",
    "Archivo PDF",
]
_MONEDA_PEND: Set[str] = {"Neto", "IVA", "Percep. IIBB", "Percep. IVA", "Total"}
_CENTRADAS_PEND: Set[str] = {"Fecha", "CUIT", "Tipo", "Numero", "Jurisdicción IIBB", "Estado"}


def _determinar_jurisdiccion_iibb(r: Dict[str, Any], percep_iibb: float) -> str:
    """Identifica la jurisdicción provincial de la percepción de IIBB."""
    if percep_iibb <= 0.001:
        return "-"
    prov = str(r.get("Proveedor") or "").upper()
    if "LINKED" in prov:
        return "CABA (AGIP)"
    jurisdicciones = []
    if _to_float(r.get("IIBB CABA")) > 0:
        jurisdicciones.append("CABA")
    if _to_float(r.get("IIBB BsAs")) > 0:
        jurisdicciones.append("BsAs (ARBA)")
    if _to_float(r.get("IIBB Interior")) > 0:
        det = str(r.get("IIBB Interior Detalle") or "").strip()
        if det and det != "-":
            jurisdicciones.append(f"Interior ({det})")
        else:
            jurisdicciones.append("Interior")
    if jurisdicciones:
        return ", ".join(jurisdicciones)
    return str(r.get("JurisdiccionIIBB") or r.get("DetalleIIBB") or "-")


def _nombre_hoja_amigable(prov_str: str) -> str:
    """Genera un nombre amigable y válido para la pestaña de Excel (máx 31 caracteres)."""
    p_up = str(prov_str or "").upper()
    if "ANDREANI" in p_up:
        return "Andreani"
    elif "LINKED" in p_up:
        return "LinkedStore"
    elif "DLOCAL" in p_up:
        return "DLocal"
    elif "MERCADO" in p_up or "MELI" in p_up:
        return "Mercado Libre"
    limpio = re.sub(r"[\\/*?:\[\]]", " ", str(prov_str or "Proveedor")).strip()
    return limpio[:30] if limpio else "Proveedor"


def generar_excel_pendientes_erp(
    pendientes: List[Dict[str, Any]],
    ruta_salida: Union[str, Path],
) -> Optional[Path]:
    """
    Genera Facturas_Proveedores_Pendientes_ERP.xlsx con la misma estructura exacta
    del índice maestro ('Carga <ERP>', 27 columnas y estilos corporativos),
    conteniendo exclusivamente las facturas pendientes de carga en el ERP.
    """
    p = Path(ruta_salida)
    p.parent.mkdir(parents=True, exist_ok=True)

    erp_nombre = _nombre_erp()
    columnas_carga = obtener_columnas_carga_erp(erp_nombre)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Carga {erp_nombre}"

    idx_fecha = columnas_carga.index("Fecha Emisión")
    idx_traza = columnas_carga.index("Trazabilidad / Nro Ref")

    def _reordenar_fila(seq: List[Any]) -> List[Any]:
        out = list(seq)
        val = out.pop(idx_traza)
        out.insert(idx_fecha, val)
        return out

    ws.append(_reordenar_fila(columnas_carga))

    for r in pendientes:
        row = mapear_registro_a_fila(r)
        ws.append(_reordenar_fila(row))

    aplicar_estilos_libro(ws)

    try:
        for _ in range(60):
            try:
                asegurar_archivo_cerrado(p)
                wb.save(p)
                logger.info("Pendientes %s exportado exitosamente: %s (%d registros)", erp_nombre, p, len(pendientes))
                return p
            except PermissionError:
                asegurar_archivo_cerrado(p)
        return None
    except Exception as exc:
        logger.warning("No se pudo guardar %s: %s", p.name, exc)
        return None
