"""
Generador del Reporte Comparativo Gerencial (Comparativa_Spread_Web_<LOTE>.xlsx)
con 6 solapas operativas, KPIs de spread, gráfico embebido y diseño corporativo
reutilizando core.excel_writer y core.estilos_excel.

Protección contra PermissionError en entorno Windows (Capa 1).
"""

from __future__ import annotations

import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, List, Optional

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from sr_backoffice.core.excel_writer import (  # noqa: E402
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    COLOR_ALERT_RED,
    COLOR_LIGHT_BLUE,
    COLOR_LIGHT_GRAY,
    COLOR_MATCH_GREEN,
    COLOR_NAVY,
    COLOR_PENDING_YELLOW,
    FILL_ALERT,
    FILL_HEADER,
    FILL_MATCH,
    FILL_PENDING,
    FILL_SUBHEADER,
    FONT_BOLD,
    FONT_HEADER,
    FONT_NORMAL,
    aplicar_estilo_cabecera,
    autoajustar_columnas,
)
from sr_backoffice.nivelacion_precios.cfg_maestro import (  # noqa: E402
    MaestroConfig,
    decimal_a_celda_excel,
    guardar_workbook_resiliente,
)
from sr_backoffice.nivelacion_precios.proc_nivelacion import ResultadoNivelacion  # noqa: E402

# Formatos numéricos corporativos
FMT_MONEDA = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
FMT_MONEDA_ENT = '"$"#,##0;[Red]("$"#,##0);"-"'
FMT_PCT = "0.00%"
FMT_PCT_SIGNED = "+0.00%;-0.00%;0.00%"
FMT_ENTERO = "#,##0"

THIN_SIDE = Side(style="thin", color="D9D9D9")
MED_NAVY = Side(style="medium", color=COLOR_NAVY)
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_CARD = Border(left=MED_NAVY, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FILL_ZEBRA = PatternFill(
    start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid"
)
FILL_CARD_BG = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
FILL_BANNER = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")

FONT_TITLE = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="D9E1F2")
FONT_SECTION = Font(name="Calibri", size=12, bold=True, color=COLOR_NAVY)
FONT_KPI_LABEL = Font(name="Calibri", size=9, bold=True, color="595959")
FONT_KPI_VALUE = Font(name="Calibri", size=15, bold=True, color=COLOR_NAVY)
FONT_KPI_SUB = Font(name="Calibri", size=9, color="595959")
FONT_STATUS_OK = Font(name="Calibri", size=10, bold=True, color="274E13")
FONT_STATUS_WARN = Font(name="Calibri", size=10, bold=True, color="7F6000")
FONT_STATUS_ERR = Font(name="Calibri", size=10, bold=True, color="9C0006")


def _val(d: Optional[Decimal]) -> Optional[float | int]:
    return decimal_a_celda_excel(d)


def _estilizar_tabla_detalle(
    ws,
    num_cols: int,
    num_filas: int,
    freeze_cell: str = "A2",
    cols_moneda: Optional[set[int]] = None,
    cols_pct: Optional[set[int]] = None,
    cols_entero: Optional[set[int]] = None,
    cols_centro: Optional[set[int]] = None,
) -> None:
    cols_moneda = cols_moneda or set()
    cols_pct = cols_pct or set()
    cols_entero = cols_entero or set()
    cols_centro = cols_centro or set()

    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 26
    for c in range(1, num_cols + 1):
        ws.cell(1, c).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    ws.freeze_panes = freeze_cell
    ws.views.sheetView[0].showGridLines = True

    for r in range(2, num_filas + 2):
        ws.row_dimensions[r].height = 19
        for c in range(1, num_cols + 1):
            cell = ws.cell(r, c)
            if not cell.font or cell.font.name != "Calibri":
                cell.font = FONT_NORMAL
            cell.border = BORDER_CELL
            if r % 2 == 1 and cell.fill.fill_type is None:
                cell.fill = FILL_ZEBRA

            if c in cols_moneda:
                cell.number_format = FMT_MONEDA
                cell.alignment = ALIGN_RIGHT
            elif c in cols_pct:
                cell.number_format = FMT_PCT_SIGNED
                cell.alignment = ALIGN_RIGHT
            elif c in cols_entero:
                cell.number_format = FMT_ENTERO
                cell.alignment = ALIGN_RIGHT
            elif c in cols_centro:
                cell.alignment = ALIGN_CENTER
            else:
                cell.alignment = ALIGN_LEFT

    last_col = get_column_letter(num_cols)
    ws.auto_filter.ref = f"A1:{last_col}{max(num_filas + 1, 2)}"
    autoajustar_columnas(ws, min_width=11, max_width=46)


# -------------------------------------------------------------------------
# SOLAPA 1: 📊 Resumen y Métricas
# -------------------------------------------------------------------------


def _construir_hoja_resumen(
    wb: openpyxl.Workbook, res: ResultadoNivelacion, maestro: MaestroConfig
) -> None:
    ws = wb.active
    ws.title = "📊 Resumen y Métricas"
    ws.views.sheetView[0].showGridLines = False

    m = res.metricas
    params = maestro.parametros
    cfg_ml = maestro.obtener_tienda_por_plataforma("mercadolibre")
    cfg_tn = maestro.obtener_tienda_por_plataforma("tiendanube")
    cod_ml = res.cod_ml or cfg_ml.tienda
    cod_tn = res.cod_tn or cfg_tn.tienda
    cod_wc = res.cod_wc or maestro.codigo_plataforma("woocommerce")

    # Banner superior (A1:J2)
    ws.merge_cells("A1:J1")
    ws["A1"] = f"ACTUALIZACIÓN DE LISTAS DE PRECIOS WEB — LOTE {res.lote}"
    ws["A1"].font = FONT_TITLE
    ws["A1"].fill = FILL_BANNER
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:J2")
    ts_txt = datetime.now().strftime("%Y-%m-%d %H:%M")
    ws["A2"] = (
        f"Generado: {ts_txt}  |  IVA Default: {params.iva_default * Decimal('100'):.0f}%  |  "
        f"Redondeo: {params.redondeo_default}  |  Recargo {cod_ml}: +{cfg_ml.recargo_pct * Decimal('100'):.0f}%  |  "
        f"Bulto {cod_tn}: {'SI' if cfg_tn.aplica_bulto else 'NO'} (-{maestro.resolver_descuento_bulto_plataforma('tiendanube') * Decimal('100'):.0f}%)  |  "
        f"Umbral Spread: {params.umbral_alerta_spread_pct * Decimal('100'):.0f}%"
    )
    ws["A2"].font = FONT_SUBTITLE
    ws["A2"].fill = FILL_BANNER
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # KPI Cards (Filas 4..6, 5 tarjetas de 2 columnas cada una: A-B, C-D, E-F, G-H, I-J)
    kpis = [
        (
            "TOTAL SKUs WEB EVALUADOS",
            m.total_skus,
            FMT_ENTERO,
            f"Excluidos de Lista (no web): {m.skus_lista_excluidos_no_web}",
            None,
        ),
        (
            "ACTUALIZADOS POR LISTA NUEVA",
            m.skus_gana_lista,
            FMT_ENTERO,
            f"{(m.pct_gana_lista * Decimal('100')):.1f}% del catálogo (Spread 0%)",
            FILL_MATCH,
        ),
        (
            f"SOSTENIDOS POR PISO {cod_tn}/{cod_wc}",
            m.skus_piso_web,
            FMT_ENTERO,
            f"{(m.pct_piso_web * Decimal('100')):.1f}% ({cod_tn}:{m.skus_piso_tn} {cod_wc}:{m.skus_piso_ds}) | Alertas Baja {cod_ml}: {m.skus_piso_ml}",
            FILL_PENDING if m.skus_piso_web > 0 else FILL_CARD_BG,
        ),
        (
            "SPREAD PROMEDIO / MEDIANO",
            _val(m.spread_pct_promedio),
            FMT_PCT,
            f"Mediano: {(m.spread_pct_mediano * Decimal('100')):.2f}% | Prom $: ${m.spread_pesos_promedio:,.0f}",
            FILL_CARD_BG,
        ),
        (
            f"SPREAD MÁXIMO / ALERTAS (>= {params.umbral_alerta_spread_pct * Decimal('100'):.0f}%)",
            _val(m.spread_pct_maximo),
            FMT_PCT,
            f"SKU: {m.sku_spread_maximo or '-'} | Sobre umbral: {m.skus_sobre_umbral}",
            FILL_ALERT if m.skus_sobre_umbral > 0 else FILL_CARD_BG,
        ),
    ]

    ws.row_dimensions[3].height = 10
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 28
    ws.row_dimensions[6].height = 18

    for idx, (titulo, valor, fmt, sub, fill_kpi) in enumerate(kpis):
        c1 = idx * 2 + 1
        c2 = c1 + 1
        col1_l = get_column_letter(c1)
        col2_l = get_column_letter(c2)
        ws.merge_cells(f"{col1_l}4:{col2_l}4")
        ws.merge_cells(f"{col1_l}5:{col2_l}5")
        ws.merge_cells(f"{col1_l}6:{col2_l}6")

        c_lbl = ws.cell(4, c1, titulo)
        c_lbl.font = FONT_KPI_LABEL
        c_lbl.alignment = ALIGN_CENTER

        c_val = ws.cell(5, c1, valor)
        c_val.font = FONT_KPI_VALUE
        c_val.alignment = ALIGN_CENTER
        c_val.number_format = fmt

        c_sub = ws.cell(6, c1, sub)
        c_sub.font = FONT_KPI_SUB
        c_sub.alignment = ALIGN_CENTER

        bg = fill_kpi or FILL_CARD_BG
        for r in (4, 5, 6):
            for c in (c1, c2):
                cell = ws.cell(r, c)
                cell.fill = bg
                cell.border = BORDER_CARD if c == c1 else BORDER_CELL

    # Sección 2: Resumen por Tienda (Fila 8..12)
    ws.row_dimensions[7].height = 12
    ws.merge_cells("A8:J8")
    ws["A8"] = "RESUMEN DE ACTUALIZACIÓN POR TIENDA"
    ws["A8"].font = FONT_SECTION
    ws.row_dimensions[8].height = 22

    headers_t = [
        "Tienda",
        "Estado",
        "Filas Totales",
        "Actualizadas",
        "Sin Cambio",
        "Combos Sin SKU",
        "Promos Intactas",
        "Sin Cruce Lista",
        "Variación Prom. vs Ant.",
        "Spread Prom. vs Lista c/IVA",
    ]
    for c, h in enumerate(headers_t, start=1):
        cell = ws.cell(9, c, h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[9].height = 26

    row_t = 10
    for rt in m.resumen_tiendas:
        estado_txt = (
            "ACTIVA"
            if (rt.cargada and rt.activa)
            else ("INACTIVA" if rt.cargada else "NO CARGADA")
        )
        vals = [
            f"{rt.tienda} — {rt.nombre_tienda}",
            estado_txt,
            rt.total_filas,
            rt.actualizadas,
            rt.sin_cambio,
            rt.intactas_combo,
            rt.intactas_promo,
            rt.sin_cruce,
            _val(rt.variacion_pct_promedio),
            _val(rt.spread_pct_promedio_vs_lista),
        ]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row_t, c, v)
            cell.font = FONT_BOLD if c == 1 else FONT_NORMAL
            cell.border = BORDER_CELL
            if row_t % 2 == 1:
                cell.fill = FILL_ZEBRA
            if c == 1:
                cell.alignment = ALIGN_LEFT
            elif c == 2:
                cell.alignment = ALIGN_CENTER
                if estado_txt == "ACTIVA":
                    cell.fill = FILL_MATCH
                    cell.font = FONT_STATUS_OK
                else:
                    cell.fill = FILL_PENDING
                    cell.font = FONT_STATUS_WARN
            elif c in (3, 4, 5, 6, 7, 8):
                cell.number_format = FMT_ENTERO
                cell.alignment = ALIGN_RIGHT
            elif c == 9:
                cell.number_format = FMT_PCT_SIGNED
                cell.alignment = ALIGN_RIGHT
            elif c == 10:
                cell.number_format = FMT_PCT
                cell.alignment = ALIGN_RIGHT
        ws.row_dimensions[row_t].height = 20
        row_t += 1

    # Sección 3: Distribución por Rangos de Spread (Cols A..C, filas 15..21) + Gráfico (Cols E..J)
    row_dist_title = row_t + 1
    ws.merge_cells(f"A{row_dist_title}:C{row_dist_title}")
    ws.cell(row_dist_title, 1, "DISTRIBUCIÓN POR RANGOS DE SPREAD").font = FONT_SECTION
    ws.row_dimensions[row_dist_title].height = 22

    hdr_dist_row = row_dist_title + 1
    for c, h in enumerate(["Rango de Spread", "Cant. SKUs", "% Catálogo"], start=1):
        cell = ws.cell(hdr_dist_row, c, h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
    ws.row_dimensions[hdr_dist_row].height = 22

    r_d = hdr_dist_row + 1
    for tramo in m.distribucion_spread:
        ws.cell(r_d, 1, tramo.etiqueta).alignment = ALIGN_LEFT
        ws.cell(r_d, 1).font = FONT_NORMAL
        ws.cell(r_d, 1).border = BORDER_CELL

        c_q = ws.cell(r_d, 2, tramo.cantidad)
        c_q.number_format = FMT_ENTERO
        c_q.alignment = ALIGN_RIGHT
        c_q.font = FONT_BOLD
        c_q.border = BORDER_CELL

        c_p = ws.cell(r_d, 3, _val(tramo.porcentaje))
        c_p.number_format = FMT_PCT
        c_p.alignment = ALIGN_RIGHT
        c_p.font = FONT_NORMAL
        c_p.border = BORDER_CELL

        ws.row_dimensions[r_d].height = 20
        r_d += 1

    # Gráfico de columnas embebido para distribución de spread
    if m.distribucion_spread:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Distribución de SKUs por Rango de Spread"
        chart.y_axis.title = "Cantidad de SKUs"
        chart.x_axis.title = "Rango de Spread"
        chart.legend = None
        data_ref = Reference(
            ws, min_col=2, min_row=hdr_dist_row, max_row=r_d - 1
        )
        cats_ref = Reference(
            ws, min_col=1, min_row=hdr_dist_row + 1, max_row=r_d - 1
        )
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 16
        chart.height = 7.5
        if chart.series:
            chart.series[0].graphicalProperties.solidFill = COLOR_NAVY
        ws.add_chart(chart, f"E{row_dist_title}")

    # Sección 4: Top 15 SKUs con Mayor Spread (debajo de tabla + gráfico)
    row_top_title = max(r_d + 3, row_dist_title + 15)
    ws.merge_cells(f"A{row_top_title}:J{row_top_title}")
    ws.cell(
        row_top_title, 1, "TOP 15 SKUs CON MAYOR SPREAD (PRECIO WEB VS. LISTA NUEVA c/IVA)"
    ).font = FONT_SECTION
    ws.row_dimensions[row_top_title].height = 22

    hdr_top_row = row_top_title + 1
    headers_top = [
        "#",
        "SKU",
        "Marca",
        "Producto",
        "Lista Nueva c/IVA",
        "Precio Web Base",
        "Origen Ganador",
        "Spread $",
        "Spread %",
        "Final ML",
    ]
    for c, h in enumerate(headers_top, start=1):
        cell = ws.cell(hdr_top_row, c, h)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hdr_top_row].height = 24

    r_top = hdr_top_row + 1
    for rank, item in enumerate(m.top_spreads, start=1):
        fila = [
            rank,
            item.sku,
            item.marca,
            item.producto,
            _val(item.precio_lista_civa),
            _val(item.precio_web_base_final),
            item.origen_ganador,
            _val(item.spread_pesos),
            _val(item.spread_pct),
            _val(item.final_ml),
        ]
        for c, v in enumerate(fila, start=1):
            cell = ws.cell(r_top, c, v)
            cell.font = FONT_BOLD if c in (2, 9) else FONT_NORMAL
            cell.border = BORDER_CELL
            if r_top % 2 == 1:
                cell.fill = FILL_ZEBRA
            if c in (1, 7):
                cell.alignment = ALIGN_CENTER
            elif c in (2, 3, 4):
                cell.alignment = ALIGN_LEFT
            elif c in (5, 6, 8, 10):
                cell.number_format = FMT_MONEDA
                cell.alignment = ALIGN_RIGHT
            elif c == 9:
                cell.number_format = FMT_PCT
                cell.alignment = ALIGN_RIGHT
                if item.supera_umbral_spread:
                    cell.fill = FILL_ALERT
                    cell.font = FONT_STATUS_ERR
                elif item.spread_pct > Decimal("0"):
                    cell.fill = FILL_PENDING
                    cell.font = FONT_STATUS_WARN
                else:
                    cell.fill = FILL_MATCH
                    cell.font = FONT_STATUS_OK
        ws.row_dimensions[r_top].height = 19
        r_top += 1

    # Anchos fijos limpios para portada ejecutiva
    anchos = {
        "A": 26,
        "B": 15,
        "C": 16,
        "D": 34,
        "E": 16,
        "F": 16,
        "G": 16,
        "H": 15,
        "I": 17,
        "J": 18,
    }
    for col_l, w in anchos.items():
        ws.column_dimensions[col_l].width = w


# -------------------------------------------------------------------------
# SOLAPA 2: Comparativa Unificada
# -------------------------------------------------------------------------


def _construir_hoja_comparativa(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    ws = wb.create_sheet("Comparativa Unificada")
    cod_ml = res.cod_ml
    cod_tn = res.cod_tn
    cod_wc = res.cod_wc
    headers = [
        "SKU",
        "Marca",
        "Producto",
        "Lista Nueva Neto",
        "Lista Nueva c/IVA",
        f"Vigente {cod_tn}",
        f"Vigente {cod_wc}",
        f"Base Unificada ({cod_tn}/{cod_wc})",
        f"Origen {cod_tn}/{cod_wc}",
        f"Spread $ ({cod_tn}/{cod_wc} vs Lista)",
        f"Spread % ({cod_tn}/{cod_wc})",
        f"Final {cod_tn}",
        "Cant Bulto",
        f"Final Bulto {cod_tn}",
        f"Final {cod_wc}",
        f"Objetivo {cod_ml} ({cod_tn}/{cod_wc}+Rec)",
        f"Vigente {cod_ml}",
        f"Estado {cod_ml}",
        f"Var. {cod_ml} vs Vigente %",
        f"Final {cod_ml}",
        "Observaciones",
    ]
    ws.append(headers)

    for r_idx, item in enumerate(res.comparativa, start=2):
        ws.append(
            [
                item.sku,
                item.marca,
                item.producto,
                _val(item.precio_lista_neto),
                _val(item.precio_lista_civa),
                _val(item.vigente_tn_base),
                _val(item.vigente_ds_base),
                _val(item.precio_web_base_final),
                item.origen_ganador,
                _val(item.spread_pesos),
                _val(item.spread_pct),
                _val(item.final_tn),
                item.cant_bulto,
                _val(item.final_bulto_tn),
                _val(item.final_ds),
                _val(item.objetivo_ml),
                _val(item.vigente_ml_bruto),
                item.origen_ml,
                _val(item.spread_ml_pct),
                _val(item.final_ml),
                item.observaciones,
            ]
        )
        # Semáforo Grupo 1: Origen TN/DS (col 9) y Spread % TN/DS (col 11)
        c_orig = ws.cell(r_idx, 9)
        c_sp = ws.cell(r_idx, 11)
        if item.origen_ganador == "LISTA_NUEVA":
            c_orig.fill = FILL_MATCH
            c_orig.font = FONT_STATUS_OK
            c_sp.fill = FILL_MATCH
            c_sp.font = FONT_STATUS_OK
        elif item.supera_umbral_spread:
            c_orig.fill = FILL_ALERT
            c_orig.font = FONT_STATUS_ERR
            c_sp.fill = FILL_ALERT
            c_sp.font = FONT_STATUS_ERR
        else:
            c_orig.fill = FILL_PENDING
            c_orig.font = FONT_STATUS_WARN
            c_sp.fill = FILL_PENDING
            c_sp.font = FONT_STATUS_WARN

        # Semáforo Grupo 2: Estado ML (col 18) y Var. ML vs Vigente % (col 19)
        c_ml_orig = ws.cell(r_idx, 18)
        c_ml_sp = ws.cell(r_idx, 19)
        if item.origen_ml == "BAJA_ML_VS_VIGENTE":
            c_ml_orig.fill = FILL_ALERT
            c_ml_orig.font = FONT_STATUS_ERR
            c_ml_sp.fill = FILL_ALERT
            c_ml_sp.font = FONT_STATUS_ERR
        else:
            c_ml_orig.fill = FILL_MATCH
            c_ml_orig.font = FONT_STATUS_OK
            c_ml_sp.fill = FILL_MATCH
            c_ml_sp.font = FONT_STATUS_OK

        ws.cell(r_idx, 1).font = FONT_BOLD
        ws.cell(r_idx, 8).font = FONT_BOLD
        ws.cell(r_idx, 20).font = FONT_BOLD

    _estilizar_tabla_detalle(
        ws,
        num_cols=len(headers),
        num_filas=len(res.comparativa),
        freeze_cell="D2",
        cols_moneda={4, 5, 6, 7, 8, 10, 12, 14, 15, 16, 17, 20},
        cols_pct={11, 19},
        cols_entero={13},
        cols_centro={9, 18},
    )
    for r in range(2, len(res.comparativa) + 2):
        ws.cell(r, 11).number_format = FMT_PCT
        ws.cell(r, 19).number_format = FMT_PCT_SIGNED


# -------------------------------------------------------------------------
# SOLAPAS 3, 4 y 5: Detalle ML, Detalle TN, Detalle DS
# -------------------------------------------------------------------------


def _aplicar_semaforo_estado(cell, estado: str) -> None:
    if estado == "ACTUALIZADO":
        cell.fill = FILL_MATCH
        cell.font = FONT_STATUS_OK
    elif estado == "COMBO_CALCULADO":
        cell.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
        cell.font = Font(name="Calibri", size=10, bold=True, color="065F46")
    elif estado == "AJUSTE_MANUAL":
        cell.fill = PatternFill(start_color="E8DEF8", end_color="E8DEF8", fill_type="solid")
        cell.font = Font(name="Calibri", size=10, bold=True, color="4A148C")
    elif estado == "IGNORADO_MANUAL":
        cell.fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
        cell.font = Font(name="Calibri", size=10, bold=True, color="4B5563")
    elif estado in {"INTACTO_COMBO_SIN_SKU", "INTACTO_PROMO_MANUAL", "INTACTO_MULTIPACK_ML"}:
        cell.fill = FILL_PENDING
        cell.font = FONT_STATUS_WARN
    elif estado in {"SIN_CRUCE_LISTA_NUEVA", "BULTO_DESACTIVADO", "TIENDA_INACTIVA"}:
        cell.fill = FILL_SUBHEADER
        cell.font = FONT_BOLD


def _construir_hoja_detalle_ml(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    ws = wb.create_sheet(f"Detalle {res.cod_ml}")
    headers = [
        "Fila Excel",
        "ITEM_ID",
        "SKU",
        "Título",
        "Precio Anterior",
        "Precio Nuevo",
        "Delta %",
        "Mayorista 1 Ant",
        "Mayorista 1 Nvo",
        "Estado",
    ]
    ws.append(headers)

    for r_idx, d in enumerate(res.detalle_ml, start=2):
        ws.append(
            [
                d.row_idx,
                d.item_id,
                d.sku,
                d.titulo,
                _val(d.precio_anterior),
                _val(d.precio_nuevo),
                _val(d.delta_pct),
                _val(d.mayorista1_anterior),
                _val(d.mayorista1_nuevo),
                d.estado,
            ]
        )
        _aplicar_semaforo_estado(ws.cell(r_idx, 10), d.estado)

    _estilizar_tabla_detalle(
        ws,
        num_cols=len(headers),
        num_filas=len(res.detalle_ml),
        freeze_cell="D2",
        cols_moneda={5, 6, 8, 9},
        cols_pct={7},
        cols_entero={1},
        cols_centro={2, 10},
    )


def _construir_hoja_detalle_tn(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    ws = wb.create_sheet(f"Detalle {res.cod_tn}")
    headers = [
        "Fila CSV",
        "Identificador de URL",
        "Nombre",
        "Propiedad 1",
        "Tipo Fila",
        "SKU",
        "Cant Bulto",
        "Precio Anterior",
        "Precio Nuevo",
        "Delta %",
        "Promo Vigente",
        "Estado",
    ]
    ws.append(headers)

    for r_idx, d in enumerate(res.detalle_tn, start=2):
        ws.append(
            [
                d.row_idx + 2,
                d.url_id,
                d.nombre,
                d.prop1,
                d.tipo_fila,
                d.sku,
                d.cant_bulto_usada,
                _val(d.precio_anterior),
                _val(d.precio_nuevo),
                _val(d.delta_pct),
                _val(d.promo_vigente),
                d.estado,
            ]
        )
        _aplicar_semaforo_estado(ws.cell(r_idx, 12), d.estado)

    _estilizar_tabla_detalle(
        ws,
        num_cols=len(headers),
        num_filas=len(res.detalle_tn),
        freeze_cell="D2",
        cols_moneda={8, 9, 11},
        cols_pct={10},
        cols_entero={1, 7},
        cols_centro={5, 12},
    )


def _construir_hoja_detalle_ds(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    ws = wb.create_sheet(f"Detalle {res.cod_wc}")
    headers = [
        "Fila CSV",
        "ID",
        "SKU",
        "Nombre",
        "Precio Anterior",
        "Precio Nuevo",
        "Delta %",
        "Estado",
    ]
    ws.append(headers)

    for r_idx, d in enumerate(res.detalle_ds, start=2):
        ws.append(
            [
                d.row_idx + 2,
                d.id_ds,
                d.sku,
                d.nombre,
                _val(d.precio_anterior),
                _val(d.precio_nuevo),
                _val(d.delta_pct),
                d.estado,
            ]
        )
        _aplicar_semaforo_estado(ws.cell(r_idx, 8), d.estado)

    _estilizar_tabla_detalle(
        ws,
        num_cols=len(headers),
        num_filas=len(res.detalle_ds),
        freeze_cell="D2",
        cols_moneda={5, 6},
        cols_pct={7},
        cols_entero={1},
        cols_centro={2, 8},
    )


# -------------------------------------------------------------------------
# SOLAPA 6: 🎁 Combos Calculados (auditoría de Recetas_Combos)
# -------------------------------------------------------------------------


def _construir_hoja_combos_calculados(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    ws = wb.create_sheet("🎁 Combos Calculados")
    headers = [
        "Combo ID",
        "Tienda",
        "Fila",
        "Identificador",
        "Nombre Promo",
        "Base Precio",
        "Desglose Receta (Componentes y Descuento)",
        "Precio Anterior",
        "Bruto Calculado",
        "Promo Anterior",
        "Promo Calculada",
        "Delta %",
        "Estado",
    ]
    ws.append(headers)

    combos_ord = sorted(
        res.combos_calculados,
        key=lambda c: (c.tienda, int(c.combo_id) if c.combo_id.isdigit() else 9999, c.combo_id),
    )
    for r_idx, c in enumerate(combos_ord, start=2):
        ws.append(
            [
                c.combo_id,
                c.tienda,
                c.fila,
                c.identificador,
                c.nombre_promo,
                c.base_precio,
                c.desglose,
                _val(c.precio_anterior),
                _val(c.bruto_calculado),
                _val(c.promo_anterior),
                _val(c.promo_calculada),
                _val(c.delta_pct),
                c.estado,
            ]
        )
        _aplicar_semaforo_estado(ws.cell(r_idx, 13), c.estado)
        ws.cell(r_idx, 1).font = FONT_BOLD
        ws.cell(r_idx, 9).font = FONT_BOLD
        ws.cell(r_idx, 11).font = FONT_BOLD

    _estilizar_tabla_detalle(
        ws,
        num_cols=len(headers),
        num_filas=len(combos_ord),
        freeze_cell="F2",
        cols_moneda={8, 9, 10, 11},
        cols_pct={12},
        cols_entero={3},
        cols_centro={1, 2, 6, 13},
    )
    ws.column_dimensions["G"].width = 58


# -------------------------------------------------------------------------
# SOLAPA 7: ⚠️ Alertas y Sin Cruce
# -------------------------------------------------------------------------


def _construir_hoja_alertas(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    ws = wb.create_sheet("⚠️ Alertas y Sin Cruce")
    headers = [
        "Severidad",
        "Tipo Alerta",
        "Tienda",
        "SKU",
        "Identificador",
        "Producto",
        "Detalle",
    ]
    ws.append(headers)

    orden_sev = {"ALTA": 0, "MEDIA": 1, "INFO": 2}
    alertas_ord = sorted(
        res.alertas, key=lambda a: (orden_sev.get(a.severidad, 9), a.tipo, a.tienda, a.sku)
    )

    for r_idx, al in enumerate(alertas_ord, start=2):
        ws.append(
            [
                al.severidad,
                al.tipo,
                al.tienda,
                al.sku,
                al.identificador,
                al.producto,
                al.detalle,
            ]
        )
        c_sev = ws.cell(r_idx, 1)
        if al.severidad == "ALTA":
            c_sev.fill = FILL_ALERT
            c_sev.font = FONT_STATUS_ERR
        elif al.severidad == "MEDIA":
            c_sev.fill = FILL_PENDING
            c_sev.font = FONT_STATUS_WARN
        else:
            c_sev.fill = FILL_SUBHEADER
            c_sev.font = FONT_BOLD

    _estilizar_tabla_detalle(
        ws,
        num_cols=len(headers),
        num_filas=len(alertas_ord),
        freeze_cell="A2",
        cols_centro={1, 3},
    )


# -------------------------------------------------------------------------
# FUNCIÓN PÚBLICA PRINCIPAL
# -------------------------------------------------------------------------


def generar_excel_comparativa(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    ruta_destino: Path,
) -> Path:
    """
    Construye y guarda Comparativa_Spread_Web_<LOTE>.xlsx con 6 solapas
    y protección resiliente contra PermissionError.
    """
    wb = openpyxl.Workbook()
    _construir_hoja_resumen(wb, res, maestro)
    _construir_hoja_comparativa(wb, res)
    _construir_hoja_detalle_ml(wb, res)
    _construir_hoja_detalle_tn(wb, res)
    _construir_hoja_detalle_ds(wb, res)
    _construir_hoja_combos_calculados(wb, res)
    _construir_hoja_alertas(wb, res)
    return guardar_workbook_resiliente(wb, ruta_destino)
