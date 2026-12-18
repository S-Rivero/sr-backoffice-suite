"""
subdiarios_iva/out_reporte_iva.py
Generador corporativo de reportes Excel (Opción A: Excepciones Primero) para
Conciliación de Subdiarios IVA (Compras y Ventas).

Estructuras:
- Mes Individual (3 solapas):
  1. `1_Resumen` — KPIs ejecutivos por categoría + totales Neto, IVA, Otros Tributos y Total.
  2. `2_Revisar` — Todas las alertas, diferencias de montos y pendientes juntos con autofiltro
     (o 1 fila verde "Sin discrepancias" si el mes cuadró 100%).
  3. `3_Exactos` — Comprobantes conciliados 100% sin alertas.
- Modo Rango Multi-Período:
  1. `Resumen_Consolidado` — 1 fila por mes + fila total del rango.
  2. `Alertas_Interperiodo` — Comprobantes vinculados entre meses distintos (`[ALERTA MES]`) + pendientes globales.
  3. 1 solapa `AAAA_MM` por cada mes del rango (mini-resumen + detalle `Revisar`).

Reutiliza estilos corporativos de `core.excel_writer` y guardado resiliente
ante `PermissionError` de `core.decimal_utils`.
"""

from __future__ import annotations

from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Sequence, Union

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from sr_backoffice.core.decimal_utils import guardar_workbook_resiliente, parse_decimal, redondear_moneda
from sr_backoffice.core.excel_writer import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    BORDER_THIN_BOTTOM,
    BORDER_TOTAL,
    COLOR_NAVY,
    FILL_ALERT,
    FILL_MATCH,
    FILL_PENDING,
    FILL_SUBHEADER,
    FONT_BOLD,
    FONT_NORMAL,
    aplicar_estilo_cabecera,
    autoajustar_columnas,
    formatear_columna_moneda,
)

TipoLibro = Literal["compras", "ventas"]

FMT_MONEDA = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
FONT_TITULO = Font(name="Calibri", size=14, bold=True, color=COLOR_NAVY)
FONT_SUBTITULO = Font(name="Calibri", size=10, italic=True, color="595959")
FONT_SECCION = Font(name="Calibri", size=11, bold=True, color=COLOR_NAVY)


def _num_excel(val: Any) -> float:
    """Serializa un `Decimal` ya calculado a valor numérico de celda openpyxl."""
    return float(redondear_moneda(parse_decimal(val, default=Decimal("0.00"))))


def _etiqueta_contraparte(tipo_libro: TipoLibro) -> str:
    return "Proveedor" if tipo_libro == "compras" else "Cliente"


def _etiqueta_libro(tipo_libro: TipoLibro) -> str:
    return "Compras" if tipo_libro == "compras" else "Ventas"


def _headers_revisar(tipo_libro: TipoLibro, erp_nombre: str) -> List[str]:
    return [
        "Diagnóstico / Alerta",
        "CUIT/DNI",
        _etiqueta_contraparte(tipo_libro),
        "Comp. ARCA",
        f"Comp. {erp_nombre}",
        "Fecha ARCA",
        f"Fecha {erp_nombre}",
        "Neto ARCA",
        f"Neto {erp_nombre}",
        "IVA ARCA",
        f"IVA {erp_nombre}",
        "Otros Trib. ARCA",
        f"Percep. {erp_nombre}",
        "Total ARCA",
        f"Total {erp_nombre}",
        "Dif. Total",
        f"Fila {erp_nombre}",
    ]


def _escribir_tabla_revisar(
    ws: Any,
    items_revisar: Sequence[Dict[str, Any]],
    tipo_libro: TipoLibro,
    erp_nombre: str,
    start_row: int = 1,
    activar_filtro: bool = True,
) -> int:
    """Escribe la tabla unificada `Revisar` comenzando en `start_row`. Retorna la última fila escrita."""
    headers = _headers_revisar(tipo_libro, erp_nombre)
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=start_row, column=col_idx, value=h)
    aplicar_estilo_cabecera(ws, row_idx=start_row)
    ws.row_dimensions[start_row].height = 24

    if not items_revisar:
        row_ok = start_row + 1
        ws.cell(row=row_ok, column=1, value="Sin discrepancias")
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=row_ok, column=col_idx)
            c.fill = FILL_MATCH
            c.font = FONT_BOLD if col_idx == 1 else FONT_NORMAL
            c.alignment = ALIGN_LEFT if col_idx == 1 else ALIGN_CENTER
            c.border = BORDER_THIN_BOTTOM
        if activar_filtro:
            ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(headers))}{row_ok}"
        return row_ok

    curr_row = start_row
    for item in items_revisar:
        curr_row += 1
        cat = str(item.get("categoria") or "")
        fila_vals = [
            str(item.get("diagnostico") or ""),
            str(item.get("cuit") or ""),
            str(item.get("contraparte") or ""),
            str(item.get("comp_arca") or ""),
            str(item.get("comp_erp") or ""),
            str(item.get("fecha_arca") or ""),
            str(item.get("fecha_erp") or ""),
            _num_excel(item.get("neto_arca")),
            _num_excel(item.get("neto_erp")),
            _num_excel(item.get("iva_arca")),
            _num_excel(item.get("iva_erp")),
            _num_excel(item.get("otros_tributos_arca")),
            _num_excel(item.get("percepciones_erp")),
            _num_excel(item.get("total_arca")),
            _num_excel(item.get("total_erp")),
            _num_excel(item.get("diff_total")),
            item.get("fila_erp", ""),
        ]
        fill_row = FILL_PENDING if cat == "ALERTA" else FILL_ALERT
        for col_idx, val in enumerate(fila_vals, start=1):
            cell = ws.cell(row=curr_row, column=col_idx, value=val)
            cell.font = FONT_NORMAL
            cell.border = BORDER_THIN_BOTTOM
            if col_idx == 1:
                cell.fill = fill_row
                cell.alignment = ALIGN_LEFT
            elif col_idx in (2, 6, 7, 17):
                cell.alignment = ALIGN_CENTER
            elif col_idx in (3, 4, 5):
                cell.alignment = ALIGN_LEFT
            else:
                cell.number_format = FMT_MONEDA
                cell.alignment = ALIGN_RIGHT

    if activar_filtro:
        ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(headers))}{curr_row}"
    return curr_row


def _poblar_hoja_resumen(
    ws: Any,
    resultado: Dict[str, Any],
    tipo_libro: TipoLibro,
    periodo_label: str,
    erp_nombre: str,
) -> None:
    """Construye la hoja `1_Resumen` con KPIs ejecutivos y totales por categoría."""
    ws.views.sheetView[0].showGridLines = True
    libro_txt = _etiqueta_libro(tipo_libro).upper()

    ws["A1"] = f"CONCILIACIÓN SUBDIARIO IVA {libro_txt} — ARCA vs {erp_nombre}"
    ws["A1"].font = FONT_TITULO
    ws["A2"] = (
        f"Período auditado: {periodo_label} | "
        f"Tolerancia: ${resultado.get('tolerancia', Decimal('0.10'))} | "
        f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    )
    ws["A2"].font = FONT_SUBTITULO

    headers = [
        "Categoría",
        "Cantidad",
        "Neto ARCA",
        f"Neto {erp_nombre}",
        "IVA ARCA",
        f"IVA {erp_nombre}",
        "Otros Trib. ARCA",
        f"Percep. {erp_nombre}",
        "Total ARCA",
        f"Total {erp_nombre}",
        "Dif. Total",
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=4, column=col_idx, value=h)
    aplicar_estilo_cabecera(ws, row_idx=4)
    ws.row_dimensions[4].height = 24

    resumen = resultado["resumen"]
    cats = resumen["categorias"]

    filas_kpi = [
        ("1. EXACTO (Conciliado sin alertas)", cats["EXACTO"], FILL_MATCH),
        ("2. ALERTA (Mes / USD / Tipo / Nro distinto)", cats["ALERTA"], FILL_PENDING),
        ("3. DIF. MONTOS (Neto / IVA / Percepciones / Total)", cats["DIF_MONTOS"], FILL_ALERT),
        (f"4. SOLO ARCA (Pendiente en {erp_nombre})", cats["SOLO_ARCA"], FILL_ALERT),
        (f"5. SOLO {erp_nombre} (Sin comprobante ARCA)", cats["SOLO_ERP"], FILL_ALERT),
    ]

    row_idx = 4
    for label, cdata, fill_cat in filas_kpi:
        row_idx += 1
        vals = [
            label,
            int(cdata["cantidad"]),
            _num_excel(cdata["neto_arca"]),
            _num_excel(cdata["neto_erp"]),
            _num_excel(cdata["iva_arca"]),
            _num_excel(cdata["iva_erp"]),
            _num_excel(cdata["otros_arca"]),
            _num_excel(cdata["percep_erp"]),
            _num_excel(cdata["total_arca"]),
            _num_excel(cdata["total_erp"]),
            _num_excel(cdata["diferencia"]),
        ]
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = FONT_NORMAL
            cell.border = BORDER_THIN_BOTTOM
            if col_idx == 1:
                cell.alignment = ALIGN_LEFT
                if cdata["cantidad"] > 0:
                    cell.fill = fill_cat
            elif col_idx == 2:
                cell.alignment = ALIGN_CENTER
                cell.number_format = "#,##0"
            else:
                cell.alignment = ALIGN_RIGHT
                cell.number_format = FMT_MONEDA

    # Fila TOTAL GENERAL
    row_tot = row_idx + 1
    tot_vals = [
        "TOTALES GENERALES",
        int(resumen["cant_arca"]),
        _num_excel(resumen["neto_arca"]),
        _num_excel(resumen["neto_erp"]),
        _num_excel(resumen["iva_arca"]),
        _num_excel(resumen["iva_erp"]),
        _num_excel(resumen["otros_arca"]),
        _num_excel(resumen["percep_erp"]),
        _num_excel(resumen["total_arca"]),
        _num_excel(resumen["total_erp"]),
        _num_excel(resumen["diferencia_total"]),
    ]
    for col_idx, val in enumerate(tot_vals, start=1):
        cell = ws.cell(row=row_tot, column=col_idx, value=val)
        cell.font = FONT_BOLD
        cell.fill = FILL_SUBHEADER
        cell.border = BORDER_TOTAL
        if col_idx == 1:
            cell.alignment = ALIGN_LEFT
        elif col_idx == 2:
            cell.alignment = ALIGN_CENTER
            cell.number_format = "#,##0"
        else:
            cell.alignment = ALIGN_RIGHT
            cell.number_format = FMT_MONEDA

    # Bloque de control sintético de diferencias por concepto
    row_ctrl = row_tot + 2
    ws.cell(row=row_ctrl, column=1, value="CONTROL DE TOTALES POR CONCEPTO").font = FONT_SECCION
    hdr_ctrl = ["Concepto", "ARCA", erp_nombre, "Diferencia"]
    for col_idx, h in enumerate(hdr_ctrl, start=1):
        ws.cell(row=row_ctrl + 1, column=col_idx, value=h)
    aplicar_estilo_cabecera(ws, row_idx=row_ctrl + 1)

    conceptos = [
        ("Neto Gravado", resumen["neto_arca"], resumen["neto_erp"], resumen["dif_neto"]),
        ("IVA", resumen["iva_arca"], resumen["iva_erp"], resumen["dif_iva"]),
        ("Otros Tributos / Percepciones", resumen["otros_arca"], resumen["percep_erp"], resumen["dif_otros"]),
        ("Total Comprobantes", resumen["total_arca"], resumen["total_erp"], resumen["diferencia_total"]),
    ]
    for offset, (nombre_c, v_a, v_e, v_d) in enumerate(conceptos, start=2):
        r_c = row_ctrl + offset
        es_tot = nombre_c == "Total Comprobantes"
        for col_idx, val in enumerate([nombre_c, _num_excel(v_a), _num_excel(v_e), _num_excel(v_d)], start=1):
            c = ws.cell(row=r_c, column=col_idx, value=val)
            c.font = FONT_BOLD if es_tot else FONT_NORMAL
            c.border = BORDER_TOTAL if es_tot else BORDER_THIN_BOTTOM
            if col_idx == 1:
                c.alignment = ALIGN_LEFT
            else:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_MONEDA

    ws.freeze_panes = "B5"
    autoajustar_columnas(ws, min_width=13, max_width=46)


def _poblar_hoja_exactos(
    ws: Any,
    exactos: Sequence[Dict[str, Any]],
    tipo_libro: TipoLibro,
    erp_nombre: str,
) -> None:
    """Construye la hoja `3_Exactos` con los comprobantes 100% cuadrados sin alertas."""
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "CUIT/DNI",
        _etiqueta_contraparte(tipo_libro),
        "Comp. ARCA",
        f"Comp. {erp_nombre}",
        "Fecha ARCA",
        f"Fecha {erp_nombre}",
        "Neto",
        "IVA",
        "Otros Trib. / Percep.",
        "Total",
        f"Fila {erp_nombre}",
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=h)
    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 24

    for idx, item in enumerate(exactos, start=2):
        vals = [
            str(item.get("cuit") or ""),
            str(item.get("contraparte") or ""),
            str(item.get("comp_arca") or ""),
            str(item.get("comp_erp") or ""),
            str(item.get("fecha_arca") or ""),
            str(item.get("fecha_erp") or ""),
            _num_excel(item.get("neto_arca")),
            _num_excel(item.get("iva_arca")),
            _num_excel(item.get("otros_tributos_arca")),
            _num_excel(item.get("total_arca")),
            item.get("fila_erp", ""),
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = FONT_NORMAL
            c.border = BORDER_THIN_BOTTOM
            if col_idx in (1, 5, 6, 11):
                c.alignment = ALIGN_CENTER
            elif col_idx in (2, 3, 4):
                c.alignment = ALIGN_LEFT
            else:
                c.alignment = ALIGN_RIGHT

    for col_letter in ("G", "H", "I", "J"):
        formatear_columna_moneda(ws, col_letter, num_format=FMT_MONEDA)

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(ws.max_row, 1)}"
    autoajustar_columnas(ws, min_width=12, max_width=44)


def generar_excel_mensual(
    resultado: Dict[str, Any],
    dir_salida: Union[str, Path],
    tipo_libro: TipoLibro,
    mes: Optional[str],
    anio: Optional[str],
    erp_nombre: str = "ERP",
) -> Path:
    """
    Genera el reporte Excel mensual de 3 solapas (Opción A: Excepciones Primero):
      `1_Resumen`, `2_Revisar`, `3_Exactos`.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    periodo_label = f"{mes}/{anio}" if mes and anio else "Período Actual"

    # 1. 1_Resumen
    ws_res = wb.create_sheet(title="1_Resumen")
    _poblar_hoja_resumen(ws_res, resultado, tipo_libro, periodo_label, erp_nombre)

    # 2. 2_Revisar
    ws_rev = wb.create_sheet(title="2_Revisar")
    ws_rev.views.sheetView[0].showGridLines = True
    _escribir_tabla_revisar(ws_rev, resultado.get("revisar", []), tipo_libro, erp_nombre, start_row=1)
    ws_rev.freeze_panes = "D2"
    autoajustar_columnas(ws_rev, min_width=12, max_width=48)

    # 3. 3_Exactos
    ws_ok = wb.create_sheet(title="3_Exactos")
    _poblar_hoja_exactos(ws_ok, resultado.get("exactos", []), tipo_libro, erp_nombre)

    libro_txt = _etiqueta_libro(tipo_libro)
    prefijo = f"{anio}_{str(mes).zfill(2)} - " if mes and anio else ""
    ruta_objetivo = Path(dir_salida) / f"{prefijo}Conciliacion Subdiario {libro_txt}.xlsx"
    ruta_final, _ = guardar_workbook_resiliente(wb, ruta_objetivo)
    return ruta_final


def generar_excel_rango(
    resultado_rango: Dict[str, Any],
    dir_salida: Union[str, Path],
    tipo_libro: TipoLibro,
    periodo_desde: str,
    periodo_hasta: str,
    erp_nombre: str = "ERP",
) -> Path:
    """
    Genera el reporte Excel consolidado Multi-Período:
      - `Resumen_Consolidado`
      - `Alertas_Interperiodo`
      - 1 solapa `AAAA_MM` por cada mes del rango.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    libro_txt = _etiqueta_libro(tipo_libro)

    # ------------------------------------------------------------------
    # 1. Resumen_Consolidado
    # ------------------------------------------------------------------
    ws_cons = wb.create_sheet(title="Resumen_Consolidado")
    ws_cons.views.sheetView[0].showGridLines = True
    ws_cons["A1"] = f"CONCILIACIÓN CONSOLIDADA {libro_txt.upper()} — ARCA vs {erp_nombre}"
    ws_cons["A1"].font = FONT_TITULO
    ws_cons["A2"] = (
        f"Rango: {periodo_desde} a {periodo_hasta} | "
        f"Meses procesados: {len(resultado_rango.get('periodos', []))} | "
        f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    )
    ws_cons["A2"].font = FONT_SUBTITULO

    hdr_cons = [
        "Período",
        "Cant. ARCA",
        f"Cant. {erp_nombre}",
        "Exactos",
        "Alertas",
        "Inter-Período",
        "Dif. Montos",
        "Solo ARCA",
        f"Solo {erp_nombre}",
        "Neto ARCA",
        f"Neto {erp_nombre}",
        "IVA ARCA",
        f"IVA {erp_nombre}",
        "Otros Trib. ARCA",
        f"Percep. {erp_nombre}",
        "Total ARCA",
        f"Total {erp_nombre}",
        "Dif. Total",
    ]
    for col_idx, h in enumerate(hdr_cons, start=1):
        ws_cons.cell(row=4, column=col_idx, value=h)
    aplicar_estilo_cabecera(ws_cons, row_idx=4)
    ws_cons.row_dimensions[4].height = 24

    row_i = 4
    for m in resultado_rango.get("resumen_meses", []):
        row_i += 1
        vals = [
            m["periodo"],
            int(m["cant_arca"]),
            int(m["cant_erp"]),
            int(m["exactos"]),
            int(m["alertas"]),
            int(m["interperiodo"]),
            int(m["dif_montos"]),
            int(m["solo_arca"]),
            int(m["solo_erp"]),
            _num_excel(m["neto_arca"]),
            _num_excel(m["neto_erp"]),
            _num_excel(m["iva_arca"]),
            _num_excel(m["iva_erp"]),
            _num_excel(m["otros_arca"]),
            _num_excel(m["percep_erp"]),
            _num_excel(m["total_arca"]),
            _num_excel(m["total_erp"]),
            _num_excel(m["diferencia"]),
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws_cons.cell(row=row_i, column=col_idx, value=val)
            c.font = FONT_NORMAL
            c.border = BORDER_THIN_BOTTOM
            if col_idx <= 9:
                c.alignment = ALIGN_CENTER
                if col_idx > 1:
                    c.number_format = "#,##0"
            else:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_MONEDA

    rc = resultado_rango["resumen_consolidado"]
    row_tot = row_i + 1
    tot_arca_cnt = sum(int(m["cant_arca"]) for m in resultado_rango.get("resumen_meses", []))
    tot_erp_cnt = sum(int(m["cant_erp"]) for m in resultado_rango.get("resumen_meses", []))
    tot_vals = [
        "TOTAL RANGO",
        tot_arca_cnt,
        tot_erp_cnt,
        int(rc["cant_exactos"]),
        int(rc["cant_alertas"]),
        int(rc["cant_interperiodo"]),
        int(rc["cant_dif_montos"]),
        int(rc["cant_solo_arca"]),
        int(rc["cant_solo_erp"]),
        _num_excel(rc["neto_arca"]),
        _num_excel(rc["neto_erp"]),
        _num_excel(rc["iva_arca"]),
        _num_excel(rc["iva_erp"]),
        _num_excel(rc["otros_arca"]),
        _num_excel(rc["percep_erp"]),
        _num_excel(rc["total_arca"]),
        _num_excel(rc["total_erp"]),
        _num_excel(rc["diferencia"]),
    ]
    for col_idx, val in enumerate(tot_vals, start=1):
        c = ws_cons.cell(row=row_tot, column=col_idx, value=val)
        c.font = FONT_BOLD
        c.fill = FILL_SUBHEADER
        c.border = BORDER_TOTAL
        if col_idx <= 9:
            c.alignment = ALIGN_CENTER if col_idx > 1 else ALIGN_LEFT
            if col_idx > 1:
                c.number_format = "#,##0"
        else:
            c.alignment = ALIGN_RIGHT
            c.number_format = FMT_MONEDA

    ws_cons.freeze_panes = "B5"
    ws_cons.auto_filter.ref = f"A4:{get_column_letter(len(hdr_cons))}{row_tot}"
    autoajustar_columnas(ws_cons, min_width=12, max_width=40)

    # ------------------------------------------------------------------
    # 2. Alertas_Interperiodo
    # ------------------------------------------------------------------
    ws_ip = wb.create_sheet(title="Alertas_Interperiodo")
    ws_ip.views.sheetView[0].showGridLines = True
    ws_ip["A1"] = f"ALERTAS INTER-PERÍODO ({periodo_desde} a {periodo_hasta})"
    ws_ip["A1"].font = FONT_TITULO
    ws_ip["A2"] = (
        f"Comprobantes conciliados entre meses distintos del rango ([ALERTA MES]) | "
        f"Pendientes globales sin match: {len(resultado_rango.get('solo_arca_global', []))} ARCA / "
        f"{len(resultado_rango.get('solo_erp_global', []))} {erp_nombre}"
    )
    ws_ip["A2"].font = FONT_SUBTITULO

    hdr_ip = [
        "Período ARCA",
        f"Período {erp_nombre}",
        "Diagnóstico / Alerta",
        "CUIT/DNI",
        _etiqueta_contraparte(tipo_libro),
        "Comp. ARCA",
        f"Comp. {erp_nombre}",
        "Fecha ARCA",
        f"Fecha {erp_nombre}",
        "Neto ARCA",
        f"Neto {erp_nombre}",
        "IVA ARCA",
        f"IVA {erp_nombre}",
        "Total ARCA",
        f"Total {erp_nombre}",
        "Dif. Total",
        f"Fila {erp_nombre}",
    ]
    for col_idx, h in enumerate(hdr_ip, start=1):
        ws_ip.cell(row=4, column=col_idx, value=h)
    aplicar_estilo_cabecera(ws_ip, row_idx=4)
    ws_ip.row_dimensions[4].height = 24

    alertas_ip = resultado_rango.get("alertas_interperiodo", [])
    if not alertas_ip:
        ws_ip.cell(row=5, column=1, value="Sin alertas inter-período")
        for col_idx in range(1, len(hdr_ip) + 1):
            c = ws_ip.cell(row=5, column=col_idx)
            c.fill = FILL_MATCH
            c.font = FONT_BOLD if col_idx == 1 else FONT_NORMAL
            c.border = BORDER_THIN_BOTTOM
        last_ip_row = 5
    else:
        last_ip_row = 4
        for item in alertas_ip:
            last_ip_row += 1
            vals = [
                str(item.get("periodo_arca") or ""),
                str(item.get("periodo_erp") or ""),
                str(item.get("diagnostico") or ""),
                str(item.get("cuit") or ""),
                str(item.get("contraparte") or ""),
                str(item.get("comp_arca") or ""),
                str(item.get("comp_erp") or ""),
                str(item.get("fecha_arca") or ""),
                str(item.get("fecha_erp") or ""),
                _num_excel(item.get("neto_arca")),
                _num_excel(item.get("neto_erp")),
                _num_excel(item.get("iva_arca")),
                _num_excel(item.get("iva_erp")),
                _num_excel(item.get("total_arca")),
                _num_excel(item.get("total_erp")),
                _num_excel(item.get("diff_total")),
                item.get("fila_erp", ""),
            ]
            for col_idx, val in enumerate(vals, start=1):
                c = ws_ip.cell(row=last_ip_row, column=col_idx, value=val)
                c.font = FONT_NORMAL
                c.border = BORDER_THIN_BOTTOM
                if col_idx == 3:
                    c.fill = FILL_PENDING
                    c.alignment = ALIGN_LEFT
                elif col_idx in (1, 2, 4, 8, 9, 17):
                    c.alignment = ALIGN_CENTER
                elif col_idx in (5, 6, 7):
                    c.alignment = ALIGN_LEFT
                else:
                    c.alignment = ALIGN_RIGHT
                    c.number_format = FMT_MONEDA

    ws_ip.freeze_panes = "D5"
    ws_ip.auto_filter.ref = f"A4:{get_column_letter(len(hdr_ip))}{last_ip_row}"
    autoajustar_columnas(ws_ip, min_width=12, max_width=48)

    # ------------------------------------------------------------------
    # 3. 1 solapa AAAA_MM por cada mes del rango
    # ------------------------------------------------------------------
    for pk in resultado_rango.get("periodos", []):
        res_m = resultado_rango["resultados_por_mes"][pk]
        r_m = res_m["resumen"]
        ws_m = wb.create_sheet(title=str(pk)[:31])
        ws_m.views.sheetView[0].showGridLines = True

        ws_m["A1"] = f"DETALLE MENSUAL {pk} — {libro_txt.upper()} (ARCA vs {erp_nombre})"
        ws_m["A1"].font = FONT_TITULO
        ws_m["A2"] = (
            f"Exactos: {r_m['cant_exactos']} | Alertas: {r_m['cant_alertas']} | "
            f"Dif. Montos: {r_m['cant_dif_montos']} | Solo ARCA: {r_m['cant_solo_arca']} | "
            f"Solo {erp_nombre}: {r_m['cant_solo_erp']} | "
            f"Total ARCA: ${_num_excel(r_m['total_arca']):,.2f} | "
            f"Total {erp_nombre}: ${_num_excel(r_m['total_erp']):,.2f} | "
            f"Dif.: ${_num_excel(r_m['diferencia_total']):,.2f}"
        )
        ws_m["A2"].font = FONT_SUBTITULO

        _escribir_tabla_revisar(
            ws_m,
            res_m.get("revisar", []),
            tipo_libro=tipo_libro,
            erp_nombre=erp_nombre,
            start_row=4,
            activar_filtro=True,
        )
        ws_m.freeze_panes = "D5"
        autoajustar_columnas(ws_m, min_width=12, max_width=48)

    ruta_objetivo = Path(dir_salida) / f"{periodo_desde}_a_{periodo_hasta} - Conciliacion Subdiario {libro_txt}.xlsx"
    ruta_final, _ = guardar_workbook_resiliente(wb, ruta_objetivo)
    return ruta_final
