"""
Generador de Reportes Excel para Conciliaciones Bancarias (v2 - Pipeline 4 Etapas).
Módulo: conciliacion_bancaria/out_reporte.py
Responsabilidad: Presentar la conciliación contable en un libro Excel corporativo de hasta 6 solapas
(Resumen, Cruce Cara a Cara, Movimientos Completos, Lotes Descuento, Pendientes ERP, Pendientes Banco),
aplicando estilos homogéneos del repositorio y resiliencia ante PermissionError.
"""

import sys
import time
from pathlib import Path
from decimal import Decimal
from typing import Dict, Any, Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.core.excel_writer import (
    COLOR_NAVY, COLOR_LIGHT_BLUE, COLOR_MATCH_GREEN, COLOR_PENDING_YELLOW, COLOR_ALERT_RED,
    FONT_HEADER, FONT_BOLD, FONT_NORMAL,
    FILL_HEADER, FILL_SUBHEADER, FILL_MATCH, FILL_PENDING, FILL_ALERT,
    ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT,
    BORDER_THIN_BOTTOM, BORDER_TOTAL,
    autoajustar_columnas, aplicar_estilo_cabecera
)

FORMATO_MONEDA = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'


def _nombre_erp(resumen: Optional[Dict[str, Any]] = None) -> str:
    """Resuelve el nombre configurable del ERP contable (default: 'ERP')."""
    if resumen and resumen.get("erp_nombre"):
        nom = str(resumen["erp_nombre"]).strip()
        if nom:
            return nom
    try:
        nom = str(get_erp_config().get("nombre", "ERP")).strip()
        return nom or "ERP"
    except Exception:
        return "ERP"


def _formatear_celda_moneda(cell, valor: Any):
    """Asigna valor numérico float/Decimal y aplica formato monetario estándar."""
    if valor is None:
        cell.value = 0.0
    elif isinstance(valor, Decimal):
        cell.value = float(valor)
    else:
        cell.value = float(valor)
    cell.number_format = FORMATO_MONEDA
    cell.alignment = ALIGN_RIGHT


def guardar_libro_resiliente(wb: openpyxl.Workbook, ruta_destino: Path) -> Path:
    """Guarda el archivo manejando posibles bloqueos de PermissionError por tenerlo abierto en Excel."""
    ruta_final = ruta_destino
    max_intentos = 3
    for intento in range(max_intentos):
        try:
            wb.save(ruta_final)
            return ruta_final
        except PermissionError:
            if intento < max_intentos - 1:
                time.sleep(0.5)
            else:
                timestamp = time.strftime("%H%M%S")
                ruta_final = ruta_destino.parent / f"{ruta_destino.stem}_{timestamp}{ruta_destino.suffix}"
                print(f"[AVISO] Archivo bloqueado por Excel. Guardando alternativa en: {ruta_final.name}")
                wb.save(ruta_final)
                return ruta_final


def _generar_hoja_resumen(ws, resultado_conciliacion: Dict[str, Any]):
    """
    Construye la carátula Resumen intuitiva, legible y directa,
    hablando el mismo idioma visual que el 'Cruce Cara a Cara'.
    """
    ws.views.sheetView[0].showGridLines = True
    resumen = resultado_conciliacion["resumen"]
    erp_nom = _nombre_erp(resumen)
    erp_upper = erp_nom.upper()
    df_op = resultado_conciliacion.get("conciliados_operativos")
    df_fisc = resultado_conciliacion.get("conciliados_fiscales")
    df_pen_erp = resultado_conciliacion.get("pendientes_erp")
    df_pen_ban = resultado_conciliacion.get("pendientes_banco")

    banco = resumen.get("banco", "Banco")
    periodo = resumen.get("periodo", "")

    # 1. Métricas de Movimientos Conciliados
    cant_conc_erp = len(df_op) if df_op is not None and not df_op.empty else 0
    cant_conc_ban = len(df_op) if df_op is not None and not df_op.empty else 0
    monto_conc_erp = Decimal(str(df_op["importe_erp"].sum())) if df_op is not None and not df_op.empty and "importe_erp" in df_op.columns else Decimal("0.00")
    monto_conc_ban = Decimal(str(df_op["importe_banco"].sum())) if df_op is not None and not df_op.empty and "importe_banco" in df_op.columns else Decimal("0.00")

    if df_fisc is not None and not df_fisc.empty:
        col_erp = "importe_erp_total" if "importe_erp_total" in df_fisc.columns else ("importe_erp" if "importe_erp" in df_fisc.columns else "importe_banco_total")
        col_ban = "importe_banco_total" if "importe_banco_total" in df_fisc.columns else "importe_banco"
        monto_conc_erp += Decimal(str(df_fisc[col_erp].sum()))
        monto_conc_ban += Decimal(str(df_fisc[col_ban].sum()))
        if "movimientos_erp_cant" in df_fisc.columns:
            cant_conc_erp += int(df_fisc["movimientos_erp_cant"].sum())
        else:
            cant_conc_erp += len(df_fisc)
        if "movimientos_banco_cant" in df_fisc.columns:
            cant_conc_ban += int(df_fisc["movimientos_banco_cant"].sum())
        else:
            cant_conc_ban += len(df_fisc)

    # Pendientes ERP
    cant_pen_erp = len(df_pen_erp) if df_pen_erp is not None else 0
    monto_pen_erp = Decimal(str(df_pen_erp["importe"].sum())) if cant_pen_erp > 0 else Decimal("0.00")

    # Pendientes Banco
    cant_pen_ban = len(df_pen_ban) if df_pen_ban is not None else 0
    monto_pen_ban = Decimal(str(df_pen_ban["importe"].sum())) if cant_pen_ban > 0 else Decimal("0.00")

    # Totales leídos
    total_mov_erp = cant_conc_erp + cant_pen_erp
    total_monto_erp = monto_conc_erp + monto_pen_erp

    total_mov_ban = cant_conc_ban + cant_pen_ban
    total_monto_ban = monto_conc_ban + monto_pen_ban

    # Tipografías limpias y legibles
    font_titulo = Font(name="Calibri", size=15, bold=True, color="1F4E79")
    font_subtitulo = Font(name="Calibri", size=11, italic=True, color="595959")
    font_seccion = Font(name="Calibri", size=12, bold=True, color="1F4E79")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_normal = Font(name="Calibri", size=11)
    
    fill_navy = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    fill_sub_blue = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_verde_claro = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_amarillo_claro = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_morado_claro = PatternFill(start_color="EDEDF7", end_color="EDEDF7", fill_type="solid")
    fill_gris_fila = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

    thin_border = Side(border_style="thin", color="D9D9D9")
    border_box = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    # -------------------------------------------------------------
    # 1. ENCABEZADO PRINCIPAL
    # -------------------------------------------------------------
    ws["B2"] = f"CONCILIACIÓN BANCARIA — {banco.upper()}"
    ws["B2"].font = font_titulo
    ws["B3"] = f"Período: {periodo}  |  Resumen de Movimientos Cruzados y Partidas Pendientes"
    ws["B3"].font = font_subtitulo

    # Badge de estado general en F2:G3
    ws.merge_cells("F2:G3")
    badge_cell = ws["F2"]
    if cant_pen_erp == 0 and cant_pen_ban == 0:
        badge_cell.value = "✔ 100% CONCILIADO\n(0 Pendientes)"
        badge_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        badge_font = Font(name="Calibri", size=11, bold=True, color="006100")
    else:
        badge_cell.value = f"⏳ EN PROCESO\n({cant_pen_ban} pend. Banco | {cant_pen_erp} pend. {erp_nom})"
        badge_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        badge_font = Font(name="Calibri", size=11, bold=True, color="9C6500")
    
    badge_cell.fill = badge_fill
    badge_cell.font = badge_font
    badge_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in range(2, 4):
        for col in ["F", "G"]:
            ws[f"{col}{r}"].border = border_box
            ws[f"{col}{r}"].fill = badge_fill

    # -------------------------------------------------------------
    # 2. TABLA 1: BALANCE DE MOVIMIENTOS (CARA A CARA AGREGADO)
    # -------------------------------------------------------------
    ws["B5"] = "1. BALANCE DE MOVIMIENTOS DEL MES (CARA A CARA)"
    ws["B5"].font = font_seccion

    headers_t1 = [
        ("B6", "Estado del Movimiento", ALIGN_LEFT),
        ("C6", f"Movs. {erp_nom}", ALIGN_CENTER),
        ("D6", f"Monto Neto {erp_nom}", ALIGN_RIGHT),
        ("E6", "Movs. Banco", ALIGN_CENTER),
        ("F6", "Monto Neto Banco", ALIGN_RIGHT),
        ("G6", "Ubicación en este Excel", ALIGN_LEFT)
    ]
    for cell_ref, label, align in headers_t1:
        c = ws[cell_ref]
        c.value = label
        c.font = font_hdr
        c.fill = fill_navy
        c.alignment = align
        c.border = border_box

    # Fila 7: Conciliados
    ws["B7"] = "✔ CONCILIADOS (Cruzados con éxito)"
    ws["B7"].font = font_bold
    ws["B7"].fill = fill_verde_claro
    ws["B7"].border = border_box

    ws["C7"] = f"{cant_conc_erp} movs"
    ws["C7"].font = font_bold
    ws["C7"].alignment = ALIGN_CENTER
    ws["C7"].fill = fill_verde_claro
    ws["C7"].border = border_box

    _formatear_celda_moneda(ws["D7"], monto_conc_erp)
    ws["D7"].font = font_bold
    ws["D7"].fill = fill_verde_claro
    ws["D7"].border = border_box

    ws["E7"] = f"{cant_conc_ban} movs"
    ws["E7"].font = font_bold
    ws["E7"].alignment = ALIGN_CENTER
    ws["E7"].fill = fill_verde_claro
    ws["E7"].border = border_box

    _formatear_celda_moneda(ws["F7"], monto_conc_ban)
    ws["F7"].font = font_bold
    ws["F7"].fill = fill_verde_claro
    ws["F7"].border = border_box

    ws["G7"] = "Solapa 'Cruce Cara a Cara'"
    ws["G7"].font = font_normal
    ws["G7"].fill = fill_verde_claro
    ws["G7"].border = border_box

    # Fila 8: Pendientes en ERP
    fill_r8 = fill_morado_claro if cant_pen_erp > 0 else fill_gris_fila
    ws["B8"] = f"⏳ PENDIENTES EN {erp_upper} (Aún no debitados/acreditados)"
    ws["B8"].font = font_bold
    ws["B8"].fill = fill_r8
    ws["B8"].border = border_box

    ws["C8"] = f"{cant_pen_erp} movs"
    ws["C8"].font = font_bold
    ws["C8"].alignment = ALIGN_CENTER
    ws["C8"].fill = fill_r8
    ws["C8"].border = border_box

    _formatear_celda_moneda(ws["D8"], monto_pen_erp)
    ws["D8"].font = font_bold
    ws["D8"].fill = fill_r8
    ws["D8"].border = border_box

    ws["E8"] = "-"
    ws["E8"].font = font_normal
    ws["E8"].alignment = ALIGN_CENTER
    ws["E8"].fill = fill_r8
    ws["E8"].border = border_box

    ws["F8"] = "-"
    ws["F8"].font = font_normal
    ws["F8"].alignment = ALIGN_CENTER
    ws["F8"].fill = fill_r8
    ws["F8"].border = border_box

    ws["G8"] = f"Solapa 'Pendientes {erp_nom}' (filas moradas en Cruce)" if cant_pen_erp > 0 else "Al día (0 pendientes)"
    ws["G8"].font = font_normal
    ws["G8"].fill = fill_r8
    ws["G8"].border = border_box

    # Fila 9: Pendientes en Banco
    fill_r9 = fill_amarillo_claro if cant_pen_ban > 0 else fill_gris_fila
    ws["B9"] = f"⏳ PENDIENTES EN BANCO (No registrados en libros {erp_nom})"
    ws["B9"].font = font_bold
    ws["B9"].fill = fill_r9
    ws["B9"].border = border_box

    ws["C9"] = "-"
    ws["C9"].font = font_normal
    ws["C9"].alignment = ALIGN_CENTER
    ws["C9"].fill = fill_r9
    ws["C9"].border = border_box

    ws["D9"] = "-"
    ws["D9"].font = font_normal
    ws["D9"].alignment = ALIGN_CENTER
    ws["D9"].fill = fill_r9
    ws["D9"].border = border_box

    ws["E9"] = f"{cant_pen_ban} movs"
    ws["E9"].font = font_bold
    ws["E9"].alignment = ALIGN_CENTER
    ws["E9"].fill = fill_r9
    ws["E9"].border = border_box

    _formatear_celda_moneda(ws["F9"], monto_pen_ban)
    ws["F9"].font = font_bold
    ws["F9"].fill = fill_r9
    ws["F9"].border = border_box

    ws["G9"] = "Solapa 'Pendientes Banco' (filas amarillas en Cruce)" if cant_pen_ban > 0 else "Al día (0 pendientes)"
    ws["G9"].font = font_normal
    ws["G9"].fill = fill_r9
    ws["G9"].border = border_box

    # Fila 10: Total de Movimientos Procesados
    ws["B10"] = "TOTAL MOVIMIENTOS DEL MES"
    ws["B10"].font = font_bold
    ws["B10"].fill = fill_sub_blue
    ws["B10"].border = BORDER_TOTAL

    ws["C10"] = f"{total_mov_erp} movs"
    ws["C10"].font = font_bold
    ws["C10"].alignment = ALIGN_CENTER
    ws["C10"].fill = fill_sub_blue
    ws["C10"].border = BORDER_TOTAL

    _formatear_celda_moneda(ws["D10"], total_monto_erp)
    ws["D10"].font = font_bold
    ws["D10"].fill = fill_sub_blue
    ws["D10"].border = BORDER_TOTAL

    ws["E10"] = f"{total_mov_ban} movs"
    ws["E10"].font = font_bold
    ws["E10"].alignment = ALIGN_CENTER
    ws["E10"].fill = fill_sub_blue
    ws["E10"].border = BORDER_TOTAL

    _formatear_celda_moneda(ws["F10"], total_monto_ban)
    ws["F10"].font = font_bold
    ws["F10"].fill = fill_sub_blue
    ws["F10"].border = BORDER_TOTAL

    ws["G10"] = "100% de los insumos leídos procesados"
    ws["G10"].font = font_bold
    ws["G10"].fill = fill_sub_blue
    ws["G10"].border = BORDER_TOTAL

    # -------------------------------------------------------------
    # 3. DETALLE DE LO PENDIENTE (QUÉ FALTA REGISTRAR)
    # -------------------------------------------------------------
    r_idx = 13
    ws[f"B{r_idx}"] = "2. DETALLE RÁPIDO DE LO PENDIENTE DE REGISTRAR"
    ws[f"B{r_idx}"].font = font_seccion
    r_idx += 1

    if cant_pen_erp == 0 and cant_pen_ban == 0:
        ws[f"B{r_idx}"] = f"✔ ¡Excelente! Todos los movimientos del extracto bancario coinciden y están asentados en {erp_nom}."
        ws[f"B{r_idx}"].font = Font(name="Calibri", size=11, bold=True, color="006100")
        r_idx += 1
        ws[f"B{r_idx}"] = "No hay partidas pendientes de registrar ni cheques en tránsito para este período."
        ws[f"B{r_idx}"].font = font_normal
        r_idx += 2
    else:
        # Pendientes en ERP
        if cant_pen_erp > 0:
            ws[f"B{r_idx}"] = f"• En Libros {erp_nom} hay {cant_pen_erp} movimientos pendientes por ${monto_pen_erp:,.2f} netos:"
            ws[f"B{r_idx}"].font = font_bold
            r_idx += 1
            for _, row_p in df_pen_erp.head(5).iterrows():
                comp = str(row_p.get("comprobante", "")).strip()
                num = str(row_p.get("numero", "")).strip()
                desc = str(row_p.get("descripcion", "")).strip()
                imp = Decimal(str(row_p.get("importe", 0)))
                ws[f"B{r_idx}"] = f"    - {comp} {num} | {desc[:40]}: ${imp:,.2f}"
                ws[f"B{r_idx}"].font = font_normal
                r_idx += 1
            if len(df_pen_erp) > 5:
                ws[f"B{r_idx}"] = f"    ... y {len(df_pen_erp) - 5} movimientos más (ver solapa 'Pendientes {erp_nom}')"
                ws[f"B{r_idx}"].font = font_subtitulo
                r_idx += 1
            ws[f"B{r_idx}"] = "    → Acción: Estos pagos o cobranzas ya se cargaron en el sistema pero aún no impactaron en el banco (están en tránsito)."
            ws[f"B{r_idx}"].font = font_subtitulo
            r_idx += 1

        # Pendientes en Banco
        if cant_pen_ban > 0:
            r_idx += 1
            ws[f"B{r_idx}"] = f"• En Extracto Banco hay {cant_pen_ban} movimientos sin registrar en {erp_nom} por ${monto_pen_ban:,.2f} netos:"
            ws[f"B{r_idx}"].font = font_bold
            r_idx += 1
            # Resumen de categorías en banco
            desglose = resumen.get("desglose_gastos_banco", {})
            for cat_k, cat_v in sorted(desglose.items()):
                nom = cat_k.replace("_NO_CONTABILIZADO", "").replace("_", " ").title()
                ws[f"B{r_idx}"] = f"    - {nom}: -${cat_v:,.2f}"
                ws[f"B{r_idx}"].font = font_normal
                r_idx += 1
            cred_no_cont = resumen.get("creditos_no_contabilizados_banco", Decimal("0.00"))
            if cred_no_cont > 0:
                ws[f"B{r_idx}"] = f"    - Créditos / Transferencias recibidas en cuenta: +${cred_no_cont:,.2f}"
                ws[f"B{r_idx}"].font = font_normal
                r_idx += 1
            ws[f"B{r_idx}"] = f"    → Acción: Estos débitos/créditos ocurrieron en el banco y deben contabilizarse en {erp_nom} para cerrar la cuenta."
            ws[f"B{r_idx}"].font = font_subtitulo
            r_idx += 2

    # -------------------------------------------------------------
    # 4. TABLA 2: SALDOS DE CUENTA (EXPLICACIÓN TRANSPARENTE)
    # -------------------------------------------------------------
    ws[f"B{r_idx}"] = "3. CONTROL DE SALDOS DE LA CUENTA BANCARIA"
    ws[f"B{r_idx}"].font = font_seccion
    r_idx += 1

    headers_t2 = [
        (f"B{r_idx}", "Línea de Saldo", ALIGN_LEFT),
        (f"C{r_idx}", "Saldo Banco (Extracto)", ALIGN_RIGHT),
        (f"D{r_idx}", f"Saldo Libros ({erp_nom})", ALIGN_RIGHT),
        (f"E{r_idx}", "Diferencia", ALIGN_RIGHT),
        (f"F{r_idx}", "Explicación Contable", ALIGN_LEFT)
    ]
    for cell_ref, label, align in headers_t2:
        c = ws[cell_ref]
        c.value = label
        c.font = font_hdr
        c.fill = fill_navy
        c.alignment = align
        c.border = border_box
    r_idx += 1

    s_ini_ban = resumen.get("saldo_inicial_banco", Decimal("0.00"))
    s_ini_erp = resumen.get("saldo_inicial_erp", Decimal("0.00"))
    diff_ini = resumen.get("diferencia_saldos_iniciales", Decimal("0.00"))

    # Fila Saldo Inicial
    ws[f"B{r_idx}"] = "Saldo al Inicio del Período"
    ws[f"B{r_idx}"].font = font_normal
    ws[f"B{r_idx}"].border = border_box
    _formatear_celda_moneda(ws[f"C{r_idx}"], s_ini_ban)
    ws[f"C{r_idx}"].border = border_box
    _formatear_celda_moneda(ws[f"D{r_idx}"], s_ini_erp)
    ws[f"D{r_idx}"].border = border_box
    _formatear_celda_moneda(ws[f"E{r_idx}"], diff_ini)
    ws[f"E{r_idx}"].border = border_box
    ws[f"F{r_idx}"] = "Arrastre histórico de meses anteriores" if abs(diff_ini) > Decimal("0.05") else "Saldos iniciales coincidentes"
    ws[f"F{r_idx}"].font = font_normal
    ws[f"F{r_idx}"].border = border_box
    r_idx += 1

    # Fila Movimientos Netos
    diff_movs = total_monto_ban - total_monto_erp
    ws[f"B{r_idx}"] = "(+) Movimientos Netos del Mes"
    ws[f"B{r_idx}"].font = font_normal
    ws[f"B{r_idx}"].border = border_box
    _formatear_celda_moneda(ws[f"C{r_idx}"], total_monto_ban)
    ws[f"C{r_idx}"].border = border_box
    _formatear_celda_moneda(ws[f"D{r_idx}"], total_monto_erp)
    ws[f"D{r_idx}"].border = border_box
    _formatear_celda_moneda(ws[f"E{r_idx}"], diff_movs)
    ws[f"E{r_idx}"].border = border_box
    ws[f"F{r_idx}"] = "Brecha explicada por las partidas pendientes del cuadro 1" if abs(diff_movs) > Decimal("0.05") else "Movimientos del mes coinciden al 100%"
    ws[f"F{r_idx}"].font = font_normal
    ws[f"F{r_idx}"].border = border_box
    r_idx += 1

    # Fila Saldo al Cierre
    s_fin_ban = resumen.get("saldo_final_banco", Decimal("0.00"))
    s_fin_erp = resumen.get("saldo_final_erp", Decimal("0.00"))
    diff_fin = s_fin_ban - s_fin_erp

    ws[f"B{r_idx}"] = "(=) Saldo al Cierre del Período"
    ws[f"B{r_idx}"].font = font_bold
    ws[f"B{r_idx}"].fill = fill_sub_blue
    ws[f"B{r_idx}"].border = BORDER_TOTAL
    _formatear_celda_moneda(ws[f"C{r_idx}"], s_fin_ban)
    ws[f"C{r_idx}"].font = font_bold
    ws[f"C{r_idx}"].fill = fill_sub_blue
    ws[f"C{r_idx}"].border = BORDER_TOTAL
    _formatear_celda_moneda(ws[f"D{r_idx}"], s_fin_erp)
    ws[f"D{r_idx}"].font = font_bold
    ws[f"D{r_idx}"].fill = fill_sub_blue
    ws[f"D{r_idx}"].border = BORDER_TOTAL
    _formatear_celda_moneda(ws[f"E{r_idx}"], diff_fin)
    ws[f"E{r_idx}"].font = font_bold
    ws[f"E{r_idx}"].fill = fill_sub_blue
    ws[f"E{r_idx}"].border = BORDER_TOTAL
    
    if abs(diff_fin - diff_ini) < Decimal("0.05"):
        ws[f"F{r_idx}"] = "✔ Todo el movimiento del mes quedó 100% justificado (desvío propio $0.00)"
        ws[f"F{r_idx}"].font = Font(name="Calibri", size=11, bold=True, color="006100")
    else:
        ws[f"F{r_idx}"] = "Desvío neto propio de este mes a revisar"
        ws[f"F{r_idx}"].font = Font(name="Calibri", size=11, bold=True, color="9C0006")
    ws[f"F{r_idx}"].fill = fill_sub_blue
    ws[f"F{r_idx}"].border = BORDER_TOTAL
    r_idx += 2

    # Ajuste de Anchos de Columna
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 46


def _generar_hoja_cruce_cara_a_cara(ws, bloques_cruce: list, erp_nombre: str = "ERP"):
    """
    Construye la solapa 'Cruce Cara a Cara' con visualización espejo:
    ERP a la izquierda, Banco a la derecha, y control de auditoría al extremo.
    Maneja agrupaciones 1 a N, N a 1, lotes fiscales y partidas pendientes.
    Incluye columna dedicada para Concepto / Categoría de Mapeo.
    """
    erp_nom = (erp_nombre or "ERP").strip() or "ERP"
    erp_upper = erp_nom.upper()
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A3"

    font_super_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_col_header = Font(name="Calibri", size=10, bold=True, color="1F4E79")
    font_section_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10)

    fill_super_erp = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    fill_super_banco = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    fill_super_ctrl = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    fill_col_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_section_banner = PatternFill(start_color="203764", end_color="203764", fill_type="solid")

    fill_block_even = PatternFill(fill_type=None)
    fill_block_odd = PatternFill(start_color="F2F7FA", end_color="F2F7FA", fill_type="solid")

    fill_badge_cat = PatternFill(start_color="EAEEF3", end_color="EAEEF3", fill_type="solid")
    font_badge_cat = Font(name="Calibri", size=9, bold=True, color="1F4E79")

    fill_badge_conc = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    font_badge_conc = Font(name="Calibri", size=9, bold=True, color="006100")

    fill_badge_pen_ban = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    font_badge_pen_ban = Font(name="Calibri", size=9, bold=True, color="9C6500")

    fill_badge_pen_erp = PatternFill(start_color="E9E7F4", end_color="E9E7F4", fill_type="solid")
    font_badge_pen_erp = Font(name="Calibri", size=9, bold=True, color="37146B")

    thin_border_side = Side(border_style="thin", color="E0E0E0")
    medium_bottom_side = Side(border_style="medium", color="8FAADC")
    double_bottom_side = Side(border_style="double", color="1F4E79")

    border_cell = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    border_block_bottom = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=medium_bottom_side)
    border_subtotal = Border(
        left=thin_border_side,
        right=thin_border_side,
        top=Side(border_style="thin", color="8FAADC"),
        bottom=double_bottom_side
    )

    # 1. Fila 1: Super Encabezados (Cols 1..4 ERP, 5 Libre, 6..9 Banco, 10 Libre, 11..14 Control)
    ws.merge_cells("A1:D1")
    ws["A1"] = f"LIBROS CONTABLES ({erp_upper})"
    for col in ["A1", "B1", "C1", "D1"]:
        ws[col].font = font_super_header
        ws[col].fill = fill_super_erp
        ws[col].alignment = ALIGN_CENTER

    ws["E1"] = ""

    ws.merge_cells("F1:I1")
    ws["F1"] = "EXTRACTO BANCARIO (BANCO)"
    for col in ["F1", "G1", "H1", "I1"]:
        ws[col].font = font_super_header
        ws[col].fill = fill_super_banco
        ws[col].alignment = ALIGN_CENTER

    ws["J1"] = ""

    ws.merge_cells("K1:N1")
    ws["K1"] = "AUDITORÍA Y CONTROL"
    for col in ["K1", "L1", "M1", "N1"]:
        ws[col].font = font_super_header
        ws[col].fill = fill_super_ctrl
        ws[col].alignment = ALIGN_CENTER

    ws.row_dimensions[1].height = 24

    # 2. Fila 2: Encabezados de Columna (14 Columnas)
    headers = [
        f"Fecha {erp_nom}", "Comp / Nro", "Detalle / Titular", f"Importe {erp_nom}",
        "",  # Columna E: Espacio Libre ERP
        "Fecha Banco", "Comp / Nro", "Descripción Banco", "Importe Banco",
        "",  # Columna J: Espacio Libre Banco
        "Concepto / Categoría", "Estado de Conciliación", "Diferencia", "Observación / Imputación"
    ]
    ws.append(headers)
    for c_idx in range(1, 15):
        cell = ws.cell(2, c_idx)
        cell.font = font_col_header
        cell.fill = fill_col_header
        cell.alignment = ALIGN_CENTER
        cell.border = border_cell
    ws.row_dimensions[2].height = 22

    # 3. Iteración sobre bloques por sección
    seccion_actual = None
    r_idx = 3
    block_counter = 0

    for b in bloques_cruce:
        secc = b["seccion"]
        # Banner divisor de sección
        if secc != seccion_actual:
            seccion_actual = secc
            block_counter = 0
            ws.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=14)
            cell_banner = ws.cell(r_idx, 1)
            if "CONCILIADOS" in secc:
                cell_banner.value = f"SECCIÓN 1: MOVIMIENTOS CONCILIADOS ({erp_nom} vs Banco — Operativos e Impuestos)"
            elif "PENDIENTES BANCO" in secc:
                cell_banner.value = f"SECCIÓN 2: PARTIDAS PENDIENTES EN BANCO (Registradas en {erp_nom} — En Tránsito)"
            else:
                cell_banner.value = f"SECCIÓN 3: PARTIDAS PENDIENTES EN {erp_upper} (Extracto Bancario no Contabilizado)"

            cell_banner.font = font_section_banner
            cell_banner.fill = fill_section_banner
            cell_banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            for c in range(1, 15):
                ws.cell(r_idx, c).fill = fill_section_banner
                ws.cell(r_idx, c).border = Border(top=thin_border_side, bottom=thin_border_side)
            ws.row_dimensions[r_idx].height = 24
            r_idx += 1

        items_erp = b.get("items_erp", [])
        items_ban = b.get("items_banco", [])
        n_rows = max(len(items_erp), len(items_ban), 1)
        tiene_subtotal = (n_rows > 1 and "CONCILIADOS" in secc)

        fill_actual = fill_block_even if (block_counter % 2 == 0) else fill_block_odd
        block_counter += 1

        badge_fill = fill_badge_conc
        badge_font = font_badge_conc
        if "PENDIENTES BANCO" in secc:
            badge_fill = fill_badge_pen_ban
            badge_font = font_badge_pen_ban
        elif secc.startswith("3."):
            badge_fill = fill_badge_pen_erp
            badge_font = font_badge_pen_erp

        start_data_row = r_idx
        end_data_row = r_idx + n_rows - 1

        cat_mapeo = b.get("categoria_mapeo", b.get("concepto", ""))

        for sub_r in range(n_rows):
            is_last_in_block = (sub_r == n_rows - 1)
            curr_border = border_cell if tiene_subtotal else (border_block_bottom if is_last_in_block else border_cell)

            # Lado ERP (Cols 1..4)
            if sub_r < len(items_erp):
                ia = items_erp[sub_r]
                f_a = str(ia.get("fecha")) if ia.get("fecha") else ""
                comp_a = f"{ia.get('comprobante', '')} {ia.get('numero', '')}".strip()
                desc_a = str(ia.get("descripcion", ""))
                imp_a = float(ia.get("importe", Decimal("0.00")))

                c_fa = ws.cell(r_idx, 1, f_a)
                c_ca = ws.cell(r_idx, 2, comp_a)
                c_da = ws.cell(r_idx, 3, desc_a)
                c_ia = ws.cell(r_idx, 4, imp_a)
                c_ia.number_format = FORMATO_MONEDA
                c_fa.alignment = ALIGN_CENTER
                c_ca.alignment = ALIGN_CENTER
                c_da.alignment = ALIGN_LEFT
                c_ia.alignment = ALIGN_RIGHT
            else:
                for c in range(1, 5):
                    ws.cell(r_idx, c, "")

            # Col 5: Separador / Espacio para chequeos manuales ERP
            c_sep_erp = ws.cell(r_idx, 5, "")
            c_sep_erp.alignment = ALIGN_CENTER

            # Lado Banco (Cols 6..9)
            if sub_r < len(items_ban):
                ib = items_ban[sub_r]
                f_b = str(ib.get("fecha")) if ib.get("fecha") else ""
                comp_b = f"{ib.get('comprobante', '')} {ib.get('numero', '')}".strip()
                desc_b = str(ib.get("descripcion", ""))
                imp_b = float(ib.get("importe", Decimal("0.00")))

                c_fb = ws.cell(r_idx, 6, f_b)
                c_cb = ws.cell(r_idx, 7, comp_b)
                c_db = ws.cell(r_idx, 8, desc_b)
                c_ib = ws.cell(r_idx, 9, imp_b)
                c_ib.number_format = FORMATO_MONEDA
                c_fb.alignment = ALIGN_CENTER
                c_cb.alignment = ALIGN_CENTER
                c_db.alignment = ALIGN_LEFT
                c_ib.alignment = ALIGN_RIGHT
            else:
                for c in range(6, 10):
                    ws.cell(r_idx, c, "")

            # Col 10: Separador / Espacio para chequeos manuales Banco
            c_sep_ban = ws.cell(r_idx, 10, "")
            c_sep_ban.alignment = ALIGN_CENTER

            # Lado Control (Cols 11..14)
            # Col 11: Concepto / Categoría
            c_cat = ws.cell(r_idx, 11, cat_mapeo)
            c_cat.alignment = ALIGN_CENTER
            c_cat.fill = fill_badge_cat
            c_cat.font = font_badge_cat

            # Col 12: Estado de Conciliación
            c_est = ws.cell(r_idx, 12, b["tipo_cruce"])
            c_est.alignment = ALIGN_CENTER
            c_est.fill = badge_fill
            c_est.font = badge_font

            if tiene_subtotal:
                # Si el grupo tiene fila de subtotales, la diferencia y la auditoría van al pie del grupo
                c_dif = ws.cell(r_idx, 13, "")
                c_obs = ws.cell(r_idx, 14, "")
            else:
                if sub_r == 0:
                    diff_val = float(b.get("diferencia", Decimal("0.00")))
                    c_dif = ws.cell(r_idx, 13, diff_val)
                    c_dif.number_format = FORMATO_MONEDA
                    c_dif.alignment = ALIGN_RIGHT

                    c_obs = ws.cell(r_idx, 14, b.get("observacion", ""))
                    c_obs.alignment = ALIGN_LEFT
                else:
                    c_dif = ws.cell(r_idx, 13, "")
                    c_obs = ws.cell(r_idx, 14, "")

            # Aplicar estilos por celda
            for c in range(1, 15):
                cell_item = ws.cell(r_idx, c)
                if c not in (11, 12):  # No sobreescribir badges
                    cell_item.font = font_data
                    cell_item.fill = fill_actual
                cell_item.border = curr_border

            ws.row_dimensions[r_idx].height = 20
            r_idx += 1

        # =====================================================================
        # FILA DE SUBTOTALES POR AGRUPACIÓN (Para n_rows > 1)
        # =====================================================================
        if tiene_subtotal:
            sub_r = r_idx
            fill_subtotal = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")
            font_subtotal = Font(name="Calibri", size=10, bold=True, color="1F4E79")

            # Col A: Etiqueta Subtotales
            c_sub_lbl = ws.cell(sub_r, 1, "Subtotales")
            c_sub_lbl.font = font_subtotal
            c_sub_lbl.alignment = ALIGN_CENTER

            ws.cell(sub_r, 2, "")
            ws.cell(sub_r, 3, "")

            # Col D: Fórmula SUMA de ERP para la agrupación
            c_sub_erp = ws.cell(sub_r, 4, f"=SUM(D{start_data_row}:D{end_data_row})")
            c_sub_erp.font = font_subtotal
            c_sub_erp.number_format = FORMATO_MONEDA
            c_sub_erp.alignment = ALIGN_RIGHT

            # Col E: Vacío
            ws.cell(sub_r, 5, "")
            ws.cell(sub_r, 6, "")
            ws.cell(sub_r, 7, "")
            ws.cell(sub_r, 8, "")

            # Col I: Fórmula SUMA de Banco para la agrupación
            c_sub_ban = ws.cell(sub_r, 9, f"=SUM(I{start_data_row}:I{end_data_row})")
            c_sub_ban.font = font_subtotal
            c_sub_ban.number_format = FORMATO_MONEDA
            c_sub_ban.alignment = ALIGN_RIGHT

            # Col J: Vacío (Espacio Libre Banco)
            ws.cell(sub_r, 10, "")

            # Col K: Categoría en Subtotal
            c_sub_cat = ws.cell(sub_r, 11, cat_mapeo)
            c_sub_cat.font = font_badge_cat
            c_sub_cat.fill = fill_badge_cat
            c_sub_cat.alignment = ALIGN_CENTER

            # Col L: Badge Subtotal
            c_sub_badge = ws.cell(sub_r, 12, "SUBTOTAL GRUPO")
            c_sub_badge.font = Font(name="Calibri", size=9, bold=True, color="1F4E79")
            c_sub_badge.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            c_sub_badge.alignment = ALIGN_CENTER

            # Col M: Fórmula Diferencia entre Subtotales (=D - I)
            c_sub_diff = ws.cell(sub_r, 13, f"=ROUND(D{sub_r}-I{sub_r}, 2)")
            c_sub_diff.font = font_subtotal
            c_sub_diff.number_format = FORMATO_MONEDA
            c_sub_diff.alignment = ALIGN_RIGHT

            # Col N: Detalle del subtotal con omisiones
            obs_b = b.get("observacion", "")
            if obs_b and obs_b != "Ninguna":
                c_sub_obs = ws.cell(sub_r, 14, f"Total grupo ({len(items_erp)} {erp_nom} vs {len(items_ban)} Banco) | {obs_b}")
            else:
                c_sub_obs = ws.cell(sub_r, 14, f"Total grupo ({len(items_erp)} {erp_nom} vs {len(items_ban)} Banco)")
            c_sub_obs.font = Font(name="Calibri", size=9, italic=True, color="595959")
            c_sub_obs.alignment = ALIGN_LEFT

            for c in range(1, 15):
                c_item = ws.cell(sub_r, c)
                if c not in (11, 12):
                    c_item.fill = fill_subtotal
                c_item.border = border_subtotal

            ws.row_dimensions[sub_r].height = 21
            r_idx += 1

    anchos = {
        "A": 13, "B": 18, "C": 34, "D": 18,
        "E": 6,
        "F": 13, "G": 18, "H": 55, "I": 18,
        "J": 6,
        "K": 20, "L": 22, "M": 14, "N": 48
    }
    for col_letter, width in anchos.items():
        ws.column_dimensions[col_letter].width = width



def _generar_hoja_lotes_integrados(ws, lotes_descuento: list, erp_nombre: str = "ERP"):
    """
    Construye la solapa 'Lotes Descuento (Opción B)' con visualización espejo integrada:
    Crédito base y débitos impositivos/intereses secuenciales intercalados por cada pagaré.
    """
    _generar_hoja_cruce_cara_a_cara(ws, lotes_descuento, erp_nombre=erp_nombre)


def _generar_hoja_desglose_pagares(ws, desglose_pagares: list, erp_nombre: str = "ERP"):
    """
    Genera la solapa 'Desglose Pagarés (Opción C)':
    Matriz tabular analítica con segregación por columnas de cada impuesto, interés,
    gastos totales y neto acreditado por cada documento descontado en el banco.
    """
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A4"

    font_banner = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    fill_banner = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")

    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")

    font_data = Font(name="Calibri", size=10)
    font_subtotal = Font(name="Calibri", size=10, bold=True, color="1F4E79")
    fill_subtotal = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")
    fill_total_gral = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    font_total_gral = Font(name="Calibri", size=11, bold=True, color="1F4E79")

    fill_even = PatternFill(fill_type=None)
    fill_odd = PatternFill(start_color="F9FBFD", end_color="F9FBFD", fill_type="solid")

    thin_border = Side(border_style="thin", color="D9D9D9")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    border_subtotal = Border(top=Side(style="thin", color="1F4E79"), bottom=Side(style="thin", color="1F4E79"))
    border_total_gral = Border(top=Side(style="thin", color="1F4E79"), bottom=Side(style="double", color="1F4E79"))

    # Fila 1: Banner de Título
    ws.merge_cells("A1:L1")
    cell_b = ws["A1"]
    cell_b.value = "MATRIZ DE DESGLOSE DE PAGARÉS (DETALLE OPERATIVO Y FISCAL)"
    cell_b.font = font_banner
    cell_b.fill = fill_banner
    cell_b.alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 28

    # Fila 2: Espacio
    ws.row_dimensions[2].height = 8

    # Fila 3: Cabeceras de columnas
    headers = [
        "Fecha", "Mov #", "Nro Documento", "Monto Base (Crédito)",
        "Interés Nominal", "Impuesto Sellos", "Imp. Ing. Brutos", "IVA (21%)",
        "Percep. IVA (3%)", "Total Deducciones", "Neto Acreditado", "Estado Contable"
    ]
    for col_idx, h_text in enumerate(headers, 1):
        c = ws.cell(3, col_idx, h_text)
        c.font = font_header
        c.fill = fill_header
        c.alignment = ALIGN_CENTER
        c.border = border_cell
    ws.row_dimensions[3].height = 24

    if not desglose_pagares:
        ws.cell(4, 1, "No se registraron operaciones de descuento de documentos en el período.")
        return

    # Agrupar por fecha
    fechas = sorted(list(set(p["fecha"] for p in desglose_pagares)))
    r_idx = 4
    subtotal_rows = []

    for f in fechas:
        pags_f = [p for p in desglose_pagares if p["fecha"] == f]
        start_row = r_idx

        for i, p in enumerate(pags_f):
            fill_actual = fill_odd if i % 2 == 1 else fill_even
            
            c_fec = ws.cell(r_idx, 1, str(p["fecha"]))
            c_fec.alignment = ALIGN_CENTER
            
            c_mov = ws.cell(r_idx, 2, f"Mov {p['mov_idx']}")
            c_mov.alignment = ALIGN_CENTER
            
            c_doc = ws.cell(r_idx, 3, str(p["doc_nro"]))
            c_doc.alignment = ALIGN_CENTER
            
            c_base = ws.cell(r_idx, 4, float(p["monto_base"]))
            c_base.number_format = FORMATO_MONEDA
            c_base.alignment = ALIGN_RIGHT
            
            c_int = ws.cell(r_idx, 5, float(p["interes"]))
            c_int.number_format = FORMATO_MONEDA
            c_int.alignment = ALIGN_RIGHT
            
            c_sel = ws.cell(r_idx, 6, float(p["sellos"]))
            c_sel.number_format = FORMATO_MONEDA
            c_sel.alignment = ALIGN_RIGHT
            
            c_iibb = ws.cell(r_idx, 7, float(p["iibb"]))
            c_iibb.number_format = FORMATO_MONEDA
            c_iibb.alignment = ALIGN_RIGHT
            
            c_iva = ws.cell(r_idx, 8, float(p["iva"]))
            c_iva.number_format = FORMATO_MONEDA
            c_iva.alignment = ALIGN_RIGHT
            
            c_piva = ws.cell(r_idx, 9, float(p["percep_iva"]))
            c_piva.number_format = FORMATO_MONEDA
            c_piva.alignment = ALIGN_RIGHT
            
            # Fórmulas para columnas de totales y netos
            c_tg = ws.cell(r_idx, 10, f"=SUM(E{r_idx}:I{r_idx})")
            c_tg.number_format = FORMATO_MONEDA
            c_tg.alignment = ALIGN_RIGHT
            
            c_neto = ws.cell(r_idx, 11, f"=D{r_idx}-J{r_idx}")
            c_neto.number_format = FORMATO_MONEDA
            c_neto.alignment = ALIGN_RIGHT
            
            c_est = ws.cell(r_idx, 12, f"CONCILIADO EN LOTE {(erp_nombre or 'ERP').upper()}")
            c_est.alignment = ALIGN_CENTER
            c_est.font = Font(name="Calibri", size=9, bold=True, color="276A3C")
            c_est.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

            for col_c in range(1, 13):
                cell_item = ws.cell(r_idx, col_c)
                if col_c != 12:
                    cell_item.font = font_data
                    cell_item.fill = fill_actual
                cell_item.border = border_cell

            ws.row_dimensions[r_idx].height = 20
            r_idx += 1

        end_row = r_idx - 1

        # Fila de Subtotal por Fecha
        sub_r = r_idx
        subtotal_rows.append(sub_r)
        
        c_sub_lbl = ws.cell(sub_r, 1, f"Subtotal {f}")
        c_sub_lbl.font = font_subtotal
        c_sub_lbl.alignment = ALIGN_CENTER
        ws.cell(sub_r, 2, "")
        ws.cell(sub_r, 3, "")
        
        for col_sum, let in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I"), (10, "J"), (11, "K")]:
            c_s = ws.cell(sub_r, col_sum, f"=SUM({let}{start_row}:{let}{end_row})")
            c_s.font = font_subtotal
            c_s.number_format = FORMATO_MONEDA
            c_s.alignment = ALIGN_RIGHT
            
        c_sub_tag = ws.cell(sub_r, 12, f"SUBTOTAL {f}")
        c_sub_tag.font = font_subtotal
        c_sub_tag.alignment = ALIGN_CENTER

        for col_c in range(1, 13):
            cell_item = ws.cell(sub_r, col_c)
            cell_item.fill = fill_subtotal
            cell_item.border = border_subtotal

        ws.row_dimensions[sub_r].height = 22
        r_idx += 1

    # Fila de TOTAL GENERAL MES
    tot_r = r_idx
    c_tot_lbl = ws.cell(tot_r, 1, f"TOTAL GENERAL MES ({len(desglose_pagares)} Pagarés)")
    c_tot_lbl.font = font_total_gral
    c_tot_lbl.alignment = ALIGN_CENTER
    ws.cell(tot_r, 2, "")
    ws.cell(tot_r, 3, "")

    for col_sum, let in [(4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I"), (10, "J"), (11, "K")]:
        celdas_sub = "+".join(f"{let}{sr}" for sr in subtotal_rows)
        c_gt = ws.cell(tot_r, col_sum, f"={celdas_sub}")
        c_gt.font = font_total_gral
        c_gt.number_format = FORMATO_MONEDA
        c_gt.alignment = ALIGN_RIGHT

    c_tot_tag = ws.cell(tot_r, 12, "TOTAL CUADRADO")
    c_tot_tag.font = font_total_gral
    c_tot_tag.alignment = ALIGN_CENTER

    for col_c in range(1, 13):
        cell_item = ws.cell(tot_r, col_c)
        cell_item.fill = fill_total_gral
        cell_item.border = border_total_gral

    ws.row_dimensions[tot_r].height = 24

    anchos = {
        "A": 14, "B": 10, "C": 18, "D": 22,
        "E": 18, "F": 18, "G": 18, "H": 18, "I": 18,
        "J": 20, "K": 22, "L": 28
    }
    for col_letter, width in anchos.items():
        ws.column_dimensions[col_letter].width = width


def _generar_hoja_conciliados_operativos(ws, df_conc_op, erp_nombre: str = "ERP"):
    """Genera la solapa de movimientos operativos conciliados."""
    erp_nom = (erp_nombre or "ERP").strip() or "ERP"
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "ID Conciliación", "Método Match", "Dif Días",
        f"ID {erp_nom}", f"Fecha {erp_nom}", f"Comp {erp_nom}", f"Nro {erp_nom}", f"Descripción {erp_nom}", f"Importe {erp_nom}",
        "ID Banco", "Fecha Banco", "Comp Banco", "Nro Banco", "Descripción Banco", "Importe Banco",
        "Dif Importe"
    ]
    ws.append(headers)
    aplicar_estilo_cabecera(ws, row_idx=1)

    thin_border = Side(border_style="thin", color="E0E0E0")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    for _, row in df_conc_op.iterrows():
        fila = [
            row["id_conciliacion"],
            row["tipo_match"],
            int(row["diferencia_dias"]),
            row["id_erp"],
            str(row["fecha_erp"]),
            row["comprobante_erp"],
            row["numero_erp"],
            row["descripcion_erp"],
            float(row["importe_erp"]),
            row["id_banco"],
            str(row["fecha_banco"]),
            row["comprobante_banco"],
            row["numero_banco"],
            row["descripcion_banco"],
            float(row["importe_banco"]),
            float(row["diferencia_importe"])
        ]
        ws.append(fila)

    for r in range(2, ws.max_row + 1):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = FONT_NORMAL
            cell.border = border_cell
        ws.cell(r, 9).number_format = FORMATO_MONEDA
        ws.cell(r, 9).alignment = ALIGN_RIGHT
        ws.cell(r, 15).number_format = FORMATO_MONEDA
        ws.cell(r, 15).alignment = ALIGN_RIGHT
        ws.cell(r, 16).number_format = FORMATO_MONEDA
        ws.cell(r, 16).alignment = ALIGN_RIGHT
        ws.cell(r, 3).alignment = ALIGN_CENTER
        ws.cell(r, 5).alignment = ALIGN_CENTER
        ws.cell(r, 11).alignment = ALIGN_CENTER

    autoajustar_columnas(ws, min_width=12, max_width=45)


def _generar_hoja_conciliados_fiscales(ws, df_conc_fisc, erp_nombre: str = "ERP"):
    """Genera la solapa de bloques impositivos y comisiones bancarias conciliadas."""
    erp_nom = (erp_nombre or "ERP").strip() or "ERP"
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "ID Conciliación", "Fecha / Período", "Método Match",
        f"Cant Movs {erp_nom}", "Cant Movs Banco",
        f"Total {erp_nom}", "Total Banco", "Delta Absorbido", "Omisiones Identificadas (Leave-k-Out)"
    ]
    ws.append(headers)
    aplicar_estilo_cabecera(ws, row_idx=1)

    thin_border = Side(border_style="thin", color="E0E0E0")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    for _, row in df_conc_fisc.iterrows():
        fila = [
            row["id_conciliacion"],
            str(row["fecha"]),
            row["tipo_match"],
            int(row["movimientos_erp_cant"]),
            int(row["movimientos_banco_cant"]),
            float(row["importe_erp_total"]),
            float(row["importe_banco_total"]),
            float(row["diferencia_delta"]),
            row["omisiones_detectadas"]
        ]
        ws.append(fila)

    for r in range(2, ws.max_row + 1):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = FONT_NORMAL
            cell.border = border_cell
        ws.cell(r, 2).alignment = ALIGN_CENTER
        ws.cell(r, 4).alignment = ALIGN_CENTER
        ws.cell(r, 5).alignment = ALIGN_CENTER
        ws.cell(r, 6).number_format = FORMATO_MONEDA
        ws.cell(r, 6).alignment = ALIGN_RIGHT
        ws.cell(r, 7).number_format = FORMATO_MONEDA
        ws.cell(r, 7).alignment = ALIGN_RIGHT
        ws.cell(r, 8).number_format = FORMATO_MONEDA
        ws.cell(r, 8).alignment = ALIGN_RIGHT

    autoajustar_columnas(ws, min_width=14, max_width=55)


def _generar_hoja_pendientes_erp(ws, df_pendientes_erp, erp_nombre: str = "ERP"):
    """Genera la solapa de movimientos del ERP aún no registrados en banco."""
    erp_nom = (erp_nombre or "ERP").strip() or "ERP"
    ws.views.sheetView[0].showGridLines = True
    headers = [
        f"ID {erp_nom}", "Fecha", "Comprobante", "Número", "Titular / Detalle",
        "Importe", "Clase", "Tipo de Partida en Tránsito"
    ]
    ws.append(headers)
    aplicar_estilo_cabecera(ws, row_idx=1)

    thin_border = Side(border_style="thin", color="E0E0E0")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    for _, row in df_pendientes_erp.iterrows():
        fila = [
            row["id_origen"],
            str(row["fecha"]) if row["fecha"] else "",
            row["comprobante"],
            row["numero"],
            row["descripcion"],
            float(row["importe"]),
            row["clase"],
            row["tipo_pendiente"]
        ]
        ws.append(fila)

    for r in range(2, ws.max_row + 1):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = FONT_NORMAL
            cell.border = border_cell
        ws.cell(r, 2).alignment = ALIGN_CENTER
        ws.cell(r, 6).number_format = FORMATO_MONEDA
        ws.cell(r, 6).alignment = ALIGN_RIGHT

        tipo = str(ws.cell(r, 8).value or "")
        if "DEPOSITO" in tipo:
            ws.cell(r, 8).fill = FILL_MATCH
        else:
            ws.cell(r, 8).fill = FILL_PENDING

    autoajustar_columnas(ws, min_width=12, max_width=50)


def _generar_hoja_pendientes_banco(ws, df_pendientes_ban):
    """Genera la solapa de movimientos del extracto bancario no contabilizados con agrupacion por operacion."""
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "ID Banco", "Fecha", "Comprobante", "Número", "Operación / Hecho Generador",
        "Descripción Oficial", "Importe", "Clase", "Categoría", "Clasificación Contable Sugerida"
    ]
    ws.append(headers)
    aplicar_estilo_cabecera(ws, row_idx=1)

    thin_border = Side(border_style="thin", color="E0E0E0")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    border_subtotal = Border(
        left=thin_border, right=thin_border,
        top=Side(border_style="thin", color="1F4E79"),
        bottom=Side(border_style="thin", color="1F4E79")
    )
    fill_subtotal = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")
    font_subtotal = Font(name="Calibri", size=10, bold=True, color="1F4E79")

    # Agrupar preservando el orden cronologico
    grupos = []
    ops_seen = {}
    for _, row in df_pendientes_ban.iterrows():
        op = row.get("operacion_base")
        if op is not None and str(op).strip() not in ("", "nan", "None"):
            op_str = str(op).strip()
            if op_str not in ops_seen:
                g = {
                    "op": op_str,
                    "nombre": row.get("nombre_operacion") or op_str,
                    "rows": []
                }
                ops_seen[op_str] = g
                grupos.append(g)
            ops_seen[op_str]["rows"].append(row)
        else:
            grupos.append({"op": None, "nombre": None, "rows": [row]})

    current_row = 2
    for g in grupos:
        start_row = current_row
        nom_op = g["nombre"] or "-"
        for row in g["rows"]:
            fila = [
                row["id_origen"],
                str(row["fecha"]) if row["fecha"] else "",
                row["comprobante"],
                row["numero"],
                nom_op,
                row["descripcion"],
                float(row["importe"]),
                row["clase"],
                row["categoria"],
                row["clasificacion_banco"]
            ]
            ws.append(fila)

            # Estilo fila estandar
            for c in range(1, len(headers) + 1):
                cell = ws.cell(current_row, c)
                cell.font = FONT_NORMAL
                cell.border = border_cell
            ws.cell(current_row, 2).alignment = ALIGN_CENTER
            ws.cell(current_row, 7).number_format = FORMATO_MONEDA
            ws.cell(current_row, 7).alignment = ALIGN_RIGHT

            clasif = str(ws.cell(current_row, 10).value or "")
            if any(k in clasif for k in ["IMP", "IVA", "IIBB", "SELLOS", "COMISION", "INTERES"]):
                ws.cell(current_row, 10).fill = FILL_SUBHEADER
            elif "CREDITO" in clasif:
                ws.cell(current_row, 10).fill = FILL_MATCH
            else:
                ws.cell(current_row, 10).fill = FILL_PENDING

            current_row += 1

        end_row = current_row - 1
        if len(g["rows"]) > 1:
            fila_subtotal = [
                "",
                "",
                "",
                "",
                f"Subtotal: {nom_op}",
                f"Total no registrado ({len(g['rows'])} movimientos)",
                f"=SUM(G{start_row}:G{end_row})",
                "",
                "",
                "SUBTOTAL OPERACIÓN"
            ]
            ws.append(fila_subtotal)
            for c in range(1, len(headers) + 1):
                cell = ws.cell(current_row, c)
                cell.font = font_subtotal
                cell.fill = fill_subtotal
                cell.border = border_subtotal
            ws.cell(current_row, 5).alignment = ALIGN_LEFT
            ws.cell(current_row, 6).alignment = ALIGN_LEFT
            ws.cell(current_row, 7).number_format = FORMATO_MONEDA
            ws.cell(current_row, 7).alignment = ALIGN_RIGHT
            ws.cell(current_row, 10).alignment = ALIGN_CENTER

            current_row += 1

    last_data_row = current_row - 1
    formula_total = f'=SUMIF(J2:J{last_data_row}, "<>SUBTOTAL OPERACIÓN", G2:G{last_data_row})' if last_data_row >= 2 else 0.0
    fila_total = [
        "",
        "",
        "",
        "",
        "TOTAL GENERAL PARTIDAS PENDIENTES BANCO",
        f"Total extracto no contabilizado ({len(df_pendientes_ban)} movimientos)",
        formula_total,
        "",
        "",
        "TOTAL GRAL"
    ]
    ws.append(fila_total)
    font_total = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_total = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
    for c in range(1, len(headers) + 1):
        cell = ws.cell(current_row, c)
        cell.font = font_total
        cell.fill = fill_total
        cell.border = BORDER_TOTAL
    ws.cell(current_row, 5).alignment = ALIGN_LEFT
    ws.cell(current_row, 6).alignment = ALIGN_LEFT
    ws.cell(current_row, 7).number_format = FORMATO_MONEDA
    ws.cell(current_row, 7).alignment = ALIGN_RIGHT
    ws.cell(current_row, 10).alignment = ALIGN_CENTER

    autoajustar_columnas(ws, min_width=12, max_width=60)


def generar_reporte_conciliacion(
    resultado_conciliacion: Dict[str, Any],
    ruta_salida: Path | str | None = None
) -> Path:
    """
    Genera el libro Excel de conciliación bancaria con sus 5 solapas corporativas.
    
    Args:
        resultado_conciliacion: Salida de conciliacion_bancaria.proc_conciliador.conciliar_movimientos.
        ruta_salida: Ruta específica del reporte (opcional).
        
    Returns:
        Path al archivo Excel generado.
    """
    resumen = resultado_conciliacion["resumen"]
    erp_nom = _nombre_erp(resumen)
    banco = resumen["banco"]
    periodo = resumen["periodo"]

    if ruta_salida is None:
        nombre_archivo = f"{periodo} - Conciliacion_{banco}.xlsx"
        ruta_destino = get_path("conciliacion_bancaria", "2_Resultados") / nombre_archivo
    else:
        ruta_destino = Path(ruta_salida)

    ruta_destino.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()

    # Hoja 1: Resumen de Conciliación
    ws_resumen = wb.active
    ws_resumen.title = "Resumen"
    _generar_hoja_resumen(ws_resumen, resultado_conciliacion)

    # Hoja 2: Cruce Cara a Cara (Espejo Unificado - Opción A)
    if "bloques_cruce" in resultado_conciliacion:
        ws_cruce = wb.create_sheet(title="Cruce Cara a Cara")
        _generar_hoja_cruce_cara_a_cara(ws_cruce, resultado_conciliacion["bloques_cruce"], erp_nombre=erp_nom)

    # Hoja 3: Movimientos Completos (Lotes Integrales por Operación)
    if "bloques_movimientos_completos" in resultado_conciliacion and resultado_conciliacion["bloques_movimientos_completos"]:
        ws_completos = wb.create_sheet(title="Movimientos Completos")
        _generar_hoja_cruce_cara_a_cara(ws_completos, resultado_conciliacion["bloques_movimientos_completos"], erp_nombre=erp_nom)

    # Hoja 4: Lotes Descuento (Opción B: Espejo Integrado Crédito + Débitos)
    if "lotes_descuento_integrados" in resultado_conciliacion and resultado_conciliacion["lotes_descuento_integrados"]:
        ws_lotes = wb.create_sheet(title="Lotes Descuento (Opción B)")
        _generar_hoja_lotes_integrados(ws_lotes, resultado_conciliacion["lotes_descuento_integrados"], erp_nombre=erp_nom)

    # Hoja 5: Pendientes ERP
    ws_pen_erp = wb.create_sheet(title=f"Pendientes {erp_nom}"[:31])
    _generar_hoja_pendientes_erp(ws_pen_erp, resultado_conciliacion["pendientes_erp"], erp_nombre=erp_nom)

    # Hoja 6: Pendientes Banco
    ws_pen_ban = wb.create_sheet(title="Pendientes Banco")
    _generar_hoja_pendientes_banco(ws_pen_ban, resultado_conciliacion["pendientes_banco"])

    ruta_guardada = guardar_libro_resiliente(wb, ruta_destino)
    return ruta_guardada


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.config_negocio import get_bancos_entidades
    from sr_backoffice.conciliacion_bancaria.tool_buscador import buscar_archivos_conciliacion
    from sr_backoffice.conciliacion_bancaria.in_erp import parsear_erp
    from sr_backoffice.conciliacion_bancaria.registry_bancos import obtener_adaptador
    from sr_backoffice.conciliacion_bancaria.proc_conciliador import conciliar_movimientos

    parser = argparse.ArgumentParser(description="Generador de reporte Excel de Conciliación Bancaria")
    parser.add_argument("--banco", type=str, default=None, help="Slug o nombre del banco")
    parser.add_argument("--periodo", type=str, default=None, help="Período YYYY-MM")
    args = parser.parse_args()

    entidades = get_bancos_entidades(solo_habilitadas=True)
    banco_obj = args.banco or (entidades[0]["slug"] if entidades else "galicia")

    print(f"Probando conciliacion_bancaria.out_reporte (v2) para '{banco_obj}'...")
    p_erp, p_ban, per = buscar_archivos_conciliacion(banco_obj, args.periodo)
    res_erp = parsear_erp(p_erp, banco=banco_obj)
    res_ban = obtener_adaptador(banco_obj).parsear(p_ban, periodo=per)
    conc = conciliar_movimientos(res_erp, res_ban)

    ruta_excel = generar_reporte_conciliacion(conc)
    print(f"Reporte generado con éxito en: {ruta_excel}")
