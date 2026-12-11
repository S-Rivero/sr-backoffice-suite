import os
import sys
import time
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from sr_backoffice.conciliaciones_mp.ingesta_mp.in_movimientos import obtener_cuentas_billetera
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def escribir_hoja_doble(
    ws,
    df_left,
    label_left,
    df_right,
    label_right,
    f_header,
    fill_header,
    f_normal,
    border_thin,
    fill_zebra,
    num_fmt,
    f_bold,
    border_total,
    align_center,
    align_left,
    align_right,
    cols_monetarias_mp=None,
):
    if cols_monetarias_mp is None:
        col_neto, col_ret, col_com = obtener_cuentas_billetera()
        cols_monetarias_mp = {"Bruto_MP", col_neto, col_ret, col_com, "Envios", "Cargos_MP"}
    else:
        cols_monetarias_mp = set(cols_monetarias_mp)

    ws.views.sheetView[0].showGridLines = True

    headers_left = list(df_left.columns)
    for col_idx, h in enumerate(headers_left, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = f_header
        cell.fill = fill_header
        cell.alignment = align_center

    for row_idx, row in enumerate(df_left.itertuples(index=False), 2):
        is_zebra = row_idx % 2 == 0
        for col_idx, val in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = f_normal
            cell.border = border_thin
            if is_zebra:
                cell.fill = fill_zebra

            if col_idx == 1:
                cell.alignment = align_center
                cell.number_format = "dd/mm/yyyy"
            elif col_idx == 2:
                cell.alignment = align_left
            elif col_idx == 3:
                cell.alignment = align_right
                cell.number_format = num_fmt
                if cell.value is not None:
                    try:
                        cell.value = float(cell.value)
                    except Exception:
                        pass

    max_r_left = len(df_left) + 1
    if max_r_left > 1:
        tot_r = max_r_left + 2
        ws.cell(row=tot_r, column=2, value="TOTAL " + label_left).font = f_bold
        ws.cell(row=tot_r, column=2).alignment = align_right

        c_let = get_column_letter(3)
        cell = ws.cell(row=tot_r, column=3, value=f"=SUM({c_let}2:{c_let}{max_r_left})")
        cell.font = f_bold
        cell.alignment = align_right
        cell.number_format = num_fmt
        cell.border = border_total

    headers_right = list(df_right.columns)
    for col_idx, h in enumerate(headers_right, 5):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = f_header
        cell.fill = fill_header
        cell.alignment = align_center

    for row_idx, row in enumerate(df_right.itertuples(index=False), 2):
        is_zebra = row_idx % 2 == 0
        for col_idx_rel, val in enumerate(row):
            col_idx = col_idx_rel + 5
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = f_normal
            cell.border = border_thin
            if is_zebra:
                cell.fill = fill_zebra

            col_name = headers_right[col_idx_rel]
            if col_name == "Fecha":
                cell.alignment = align_center
                cell.number_format = "dd/mm/yyyy hh:mm:ss"
            elif col_name in ["Grupo", "ID", "ID_MP"]:
                cell.alignment = align_center
                cell.number_format = "@"
            elif col_name in ["Detalle"]:
                cell.alignment = align_left
            elif col_name in cols_monetarias_mp:
                cell.alignment = align_right
                cell.number_format = num_fmt
                if cell.value is not None:
                    try:
                        cell.value = float(cell.value)
                    except Exception:
                        pass

    max_r_right = len(df_right) + 1
    if max_r_right > 1:
        tot_r = max_r_right + 2
        ws.cell(row=tot_r, column=8, value="TOTAL " + label_right).font = f_bold
        ws.cell(row=tot_r, column=8).alignment = align_right

        num_cols_rel = [i for i, h in enumerate(headers_right) if h in cols_monetarias_mp]
        for col_idx_rel in num_cols_rel:
            col_idx = col_idx_rel + 5
            c_let = get_column_letter(col_idx)
            cell = ws.cell(row=tot_r, column=col_idx, value=f"=SUM({c_let}2:{c_let}{max_r_right})")
            cell.font = f_bold
            cell.alignment = align_right
            cell.number_format = num_fmt
            cell.border = border_total

    ws.row_dimensions[1].height = 25
    for r in range(2, max(max_r_left, max_r_right) + 3):
        ws.row_dimensions[r].height = 18

    ws.column_dimensions["D"].width = 4
    for c_idx in range(1, 4):
        col_let = get_column_letter(c_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=c_idx).value or ""))
            for r in range(1, max(max_r_left, max_r_right) + 3)
        )
        ws.column_dimensions[col_let].width = max(max_len + 3, 12)

    for c_idx in range(5, 16):
        col_let = get_column_letter(c_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=c_idx).value or ""))
            for r in range(1, max(max_r_left, max_r_right) + 3)
        )
        ws.column_dimensions[col_let].width = max(max_len + 3, 12)


def guardar_libro_resiliente(wb: openpyxl.Workbook, ruta_destino: Path) -> Path:
    """Guarda el archivo manejando posibles bloqueos de `PermissionError` por tenerlo abierto en Excel."""
    ruta_final = Path(ruta_destino)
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
                ruta_final = ruta_final.parent / f"{ruta_final.stem}_{timestamp}{ruta_final.suffix}"
                print(f"[AVISO] Archivo bloqueado por Excel. Guardando alternativa en: {ruta_final.name}")
                wb.save(ruta_final)
                return ruta_final
    return ruta_final


def escribir_plantilla_pendientes(
    ws,
    df_plantilla,
    f_header,
    fill_header,
    f_normal,
    border_thin,
    fill_zebra,
    num_fmt,
    f_bold,
    border_total,
    align_center,
    align_left,
    align_right,
    col_neto=None,
):
    """
    Renderiza la solapa 'Plantilla Pendientes' con el formato corporativo oficial.
    """
    if col_neto is None:
        col_neto, _, _ = obtener_cuentas_billetera()
    col_caja_neto = f"Monto en Caja {col_neto}"

    ws.views.sheetView[0].showGridLines = True
    headers = ["ID_MP", "Fecha", "Tipo de Mov", "Descripción", "Monto", "Impuestos", col_caja_neto, "Situacion"]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = f_header
        cell.fill = fill_header
        cell.alignment = align_center
    ws.row_dimensions[1].height = 26

    max_row = len(df_plantilla) + 1 if df_plantilla is not None and not df_plantilla.empty else 1
    if df_plantilla is not None and not df_plantilla.empty:
        for row_idx, row in enumerate(df_plantilla.itertuples(index=False), 2):
            ws.row_dimensions[row_idx].height = 19
            is_zebra = row_idx % 2 == 0

            for col_idx, val in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = f_normal
                cell.border = border_thin
                if is_zebra:
                    cell.fill = fill_zebra

                col_name = headers[col_idx - 1]
                if col_name == "ID_MP":
                    cell.alignment = align_center
                    cell.number_format = "@"
                    if cell.value is not None:
                        cell.value = str(cell.value)
                elif col_name == "Fecha":
                    cell.alignment = align_center
                    cell.number_format = "dd/mm/yyyy"
                elif col_name == "Tipo de Mov":
                    cell.alignment = align_center
                    cell.number_format = "@"
                elif col_name in ["Descripción", "Situacion"]:
                    cell.alignment = align_left
                elif col_name in ["Monto", "Impuestos", col_caja_neto]:
                    cell.alignment = align_right
                    cell.number_format = num_fmt
                    if cell.value is not None:
                        try:
                            cell.value = float(cell.value)
                        except Exception:
                            pass

    if max_row > 1:
        tot_row = max_row + 2
        ws.row_dimensions[tot_row].height = 21
        cell_lbl = ws.cell(row=tot_row, column=4, value="TOTALES")
        cell_lbl.font = f_bold
        cell_lbl.alignment = align_right

        for col_idx in [5, 6, 7]:
            c_let = get_column_letter(col_idx)
            cell = ws.cell(row=tot_row, column=col_idx, value=f"=SUM({c_let}2:{c_let}{max_row})")
            cell.font = f_bold
            cell.alignment = align_right
            cell.number_format = num_fmt
            cell.border = border_total

    min_widths = {
        "A": 18,
        "B": 14,
        "C": 16,
        "D": 44,
        "E": 16,
        "F": 14,
        "G": 22,
        "H": 52,
    }
    for col_idx in range(1, len(headers) + 1):
        col_let = get_column_letter(col_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, max(max_row, 2) + 3)
        )
        ws.column_dimensions[col_let].width = max(max_len + 3, min_widths.get(col_let, 14))


def generar_excel_plantilla_pendientes_standalone(
    df_plantilla: pd.DataFrame, mes: str, anio: str, col_neto: str | None = None
) -> str:
    """
    Genera el archivo Excel independiente de Pendientes Billetera MP a Informar.
    """
    if col_neto is None:
        col_neto, _, _ = obtener_cuentas_billetera()
    col_caja_neto = f"Monto en Caja {col_neto}"

    if df_plantilla is None or df_plantilla.empty:
        df_plantilla = pd.DataFrame(
            columns=["ID_MP", "Fecha", "Tipo de Mov", "Descripción", "Monto", "Impuestos", col_caja_neto, "Situacion"]
        )

    path_out = obtener_ruta("matcheo_billetera")
    os.makedirs(path_out, exist_ok=True)
    file_base = Path(path_out) / f"{anio}_{str(mes).zfill(2)} - Pendientes Billetera MP a Informar.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plantilla Pendientes"

    f_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    f_normal = Font(name="Calibri", size=11)
    f_bold = Font(name="Calibri", size=11, bold=True)
    fill_zebra = PatternFill(start_color="F9FBFD", end_color="F9FBFD", fill_type="solid")
    num_fmt = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    border_thin = Border(bottom=Side(style="thin", color="D9D9D9"))
    border_total = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))

    escribir_plantilla_pendientes(
        ws,
        df_plantilla,
        f_header,
        fill_header,
        f_normal,
        border_thin,
        fill_zebra,
        num_fmt,
        f_bold,
        border_total,
        align_center,
        align_left,
        align_right,
        col_neto=col_neto,
    )

    ruta_guardada = guardar_libro_resiliente(wb, file_base)
    return str(ruta_guardada)


def generar_excel_matcheo_billetera(datos_core: dict, mes: str, anio: str) -> bool:
    """
    Renderiza el Excel completo de Conciliación Billetera MP con los estilos corporativos.
    """
    if not datos_core or "df_resumen" not in datos_core:
        print("[ERROR] Datos de core insuficientes para generar Excel de Billetera MP.")
        return False

    col_neto_def, col_ret_def, col_com_def = obtener_cuentas_billetera()
    col_neto = datos_core.get("col_neto", col_neto_def)
    col_ret = datos_core.get("col_ret", col_ret_def)
    col_com = datos_core.get("col_com", col_com_def)
    codigos_tiendas = set(datos_core.get("codigos_tiendas") or [])
    cols_monetarias_mp = {"Bruto_MP", col_neto, col_ret, col_com, "Envios", "Cargos_MP"}

    path_out = obtener_ruta("matcheo_billetera")
    os.makedirs(path_out, exist_ok=True)
    file_out = os.path.join(path_out, f"{anio}_{str(mes).zfill(2)} - Conciliacion Billetera MP.xlsx")

    df_resumen = datos_core["df_resumen"]
    detalle_sheets = datos_core["detalle_sheets"]
    df_cart_cf = datos_core["df_cart_cf"]
    df_mp_cf = datos_core["df_mp_cf"]
    df_pendientes_cart = datos_core["df_pendientes_cart"]
    df_pendientes_mp = datos_core["df_pendientes_mp"]
    df_plantilla_pendientes = datos_core.get("df_plantilla_pendientes")

    ruta_salida = Path(file_out)
    for intento in range(3):
        try:
            with open(ruta_salida, "a"):
                pass
            break
        except PermissionError:
            if intento < 2:
                time.sleep(0.5)
            else:
                timestamp = time.strftime("%H%M%S")
                ruta_salida = ruta_salida.parent / f"{ruta_salida.stem}_{timestamp}{ruta_salida.suffix}"
                print(f"[AVISO] Archivo bloqueado por Excel. Guardando alternativa en: {ruta_salida.name}")

    try:
        f_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        f_normal = Font(name="Calibri", size=11)
        f_bold = Font(name="Calibri", size=11, bold=True)
        fill_zebra = PatternFill(start_color="F9FBFD", end_color="F9FBFD", fill_type="solid")
        fill_conciliado = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        font_conciliado = Font(name="Calibri", size=11, color="375623", bold=True)
        fill_split = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        font_split = Font(name="Calibri", size=11, color="375623", bold=True)
        fill_pendiente = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        font_pendiente = Font(name="Calibri", size=11, color="C65911", bold=True)
        num_fmt = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
        align_center = Alignment(horizontal="center", vertical="center")
        align_left = Alignment(horizontal="left", vertical="center")
        align_right = Alignment(horizontal="right", vertical="center")
        border_thin = Border(bottom=Side(style="thin", color="D9D9D9"))
        border_total = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))

        with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
            df_resumen.to_excel(writer, sheet_name="Resumen Carteras", index=False)
            for grp, df_sheet in detalle_sheets.items():
                if str(grp).strip().upper() not in codigos_tiendas:
                    df_sheet.to_excel(writer, sheet_name=f"Detalle_{grp}", index=False)

            workbook = writer.book
            ws_cf = workbook.create_sheet(title="Pendientes_Consumidor_Final")
            ws_pend = workbook.create_sheet(title="Pendientes")
            ws_plantilla = workbook.create_sheet(title="Plantilla Pendientes")

            escribir_hoja_doble(
                ws_cf,
                df_cart_cf,
                "Carteras CF",
                df_mp_cf,
                "MP Consumidor Final",
                f_header,
                fill_header,
                f_normal,
                border_thin,
                fill_zebra,
                num_fmt,
                f_bold,
                border_total,
                align_center,
                align_left,
                align_right,
                cols_monetarias_mp=cols_monetarias_mp,
            )

            escribir_hoja_doble(
                ws_pend,
                df_pendientes_cart,
                "Carteras Pendientes",
                df_pendientes_mp,
                "MP Pendientes",
                f_header,
                fill_header,
                f_normal,
                border_thin,
                fill_zebra,
                num_fmt,
                f_bold,
                border_total,
                align_center,
                align_left,
                align_right,
                cols_monetarias_mp=cols_monetarias_mp,
            )

            escribir_plantilla_pendientes(
                ws_plantilla,
                df_plantilla_pendientes,
                f_header,
                fill_header,
                f_normal,
                border_thin,
                fill_zebra,
                num_fmt,
                f_bold,
                border_total,
                align_center,
                align_left,
                align_right,
                col_neto=col_neto,
            )

            ws_resumen = workbook["Resumen Carteras"]
            ws_resumen.views.sheetView[0].showGridLines = True

            for col_idx in range(1, 16):
                cell = ws_resumen.cell(row=1, column=col_idx)
                cell.font = f_header
                cell.fill = fill_header
                cell.alignment = align_center
            ws_resumen.row_dimensions[1].height = 25

            max_row = len(df_resumen) + 1
            for row_idx in range(2, max_row + 1):
                ws_resumen.row_dimensions[row_idx].height = 18
                is_zebra = row_idx % 2 == 0
                for col_idx in range(1, 16):
                    cell = ws_resumen.cell(row=row_idx, column=col_idx)
                    cell.font = f_normal
                    cell.border = border_thin
                    if is_zebra:
                        cell.fill = fill_zebra
                    if col_idx in [1, 7]:
                        cell.alignment = align_center
                        cell.number_format = "dd/mm/yyyy"
                    elif col_idx in [2, 8, 9]:
                        cell.alignment = align_left
                    elif col_idx == 4:
                        cell.alignment = align_center
                        estado = cell.value
                        if "CONCILIADO" in str(estado):
                            if "BRUTO" in str(estado) or "RETENCION" in str(estado):
                                cell.fill = fill_split
                                cell.font = font_split
                            else:
                                cell.fill = fill_conciliado
                                cell.font = font_conciliado
                        else:
                            cell.fill = fill_pendiente
                            cell.font = font_pendiente
                    elif col_idx == 5:
                        cell.alignment = align_center
                    elif col_idx in [3, 6, 10, 11, 12, 13, 14, 15]:
                        cell.alignment = align_right
                        cell.number_format = num_fmt
                        if cell.value is not None:
                            try:
                                cell.value = float(cell.value)
                            except Exception:
                                pass

            tot_row = max_row + 2
            ws_resumen.row_dimensions[tot_row].height = 20
            ws_resumen.cell(row=tot_row, column=2, value="TOTALES").font = f_bold
            ws_resumen.cell(row=tot_row, column=2).alignment = align_right

            for col in [3, 6, 10, 11, 12, 13, 14, 15]:
                col_letter = get_column_letter(col)
                cell = ws_resumen.cell(row=tot_row, column=col, value=f"=SUM({col_letter}2:{col_letter}{max_row})")
                cell.font = f_bold
                cell.alignment = align_right
                cell.number_format = num_fmt
                cell.border = border_total

            column_widths = [14, 35, 16, 23, 12, 14, 19, 16, 45, 16, 16, 16, 16, 14, 14]
            for i, w in enumerate(column_widths, 1):
                ws_resumen.column_dimensions[get_column_letter(i)].width = w

            cols_num_detalle = cols_monetarias_mp | {"Monto"}
            for sheet_name in workbook.sheetnames:
                if sheet_name in ["Resumen Carteras", "Pendientes_Consumidor_Final", "Pendientes", "Plantilla Pendientes"]:
                    continue
                ws = workbook[sheet_name]
                ws.views.sheetView[0].showGridLines = True
                num_cols = ws.max_column
                for col_idx in range(1, num_cols + 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.font = f_header
                    cell.fill = fill_header
                    cell.alignment = align_center
                ws.row_dimensions[1].height = 25

                max_r = ws.max_row
                for r_idx in range(2, max_r + 1):
                    ws.row_dimensions[r_idx].height = 18
                    is_z = r_idx % 2 == 0
                    for c_idx in range(1, num_cols + 1):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        cell.font = f_normal
                        cell.border = border_thin
                        if is_z:
                            cell.fill = fill_zebra
                        col_name = ws.cell(row=1, column=c_idx).value
                        if col_name in ["Fecha"]:
                            cell.alignment = align_center
                            cell.number_format = "dd/mm/yyyy hh:mm:ss"
                        elif col_name in ["ID", "ID_MP", "Grupo"]:
                            cell.alignment = align_center
                            cell.number_format = "@"
                        elif col_name in ["Detalle", "Descripción"]:
                            cell.alignment = align_left
                        elif col_name in cols_num_detalle:
                            cell.alignment = align_right
                            cell.number_format = num_fmt
                            if cell.value is not None:
                                try:
                                    cell.value = float(cell.value)
                                except Exception:
                                    pass
                if max_r > 1:
                    t_row = max_r + 2
                    ws.row_dimensions[t_row].height = 20
                    for c_idx in range(1, num_cols + 1):
                        col_name = ws.cell(row=1, column=c_idx).value
                        if col_name in ["Detalle", "Descripción"]:
                            ws.cell(row=t_row, column=c_idx, value="TOTALES").font = f_bold
                            ws.cell(row=t_row, column=c_idx).alignment = align_right
                        elif col_name in cols_num_detalle:
                            c_let = get_column_letter(c_idx)
                            cell = ws.cell(row=t_row, column=c_idx, value=f"=SUM({c_let}2:{c_let}{max_r})")
                            cell.font = f_bold
                            cell.alignment = align_right
                            cell.number_format = num_fmt
                            cell.border = border_total
                for col in ws.columns:
                    max_len = max(len(str(cell.value or "")) for cell in col)
                    col_letter = get_column_letter(col[0].column)
                    ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

        if df_plantilla_pendientes is not None:
            file_standalone = generar_excel_plantilla_pendientes_standalone(
                df_plantilla_pendientes, mes, anio, col_neto=col_neto
            )
            print(f"  - Plantilla independiente generada en: {file_standalone}")

        return True
    except Exception as e:
        print(f"[ERROR] Falló la generación de Excel Billetera MP: {e}")
        import traceback

        traceback.print_exc()
        return False


if __name__ == "__main__":
    from sr_backoffice.conciliaciones_mp.billetera_mp.proc_billetera import ejecutar_matcheo_billetera_core

    mes_t = sys.argv[1] if len(sys.argv) >= 2 and sys.argv[1] != "--test" else "10"
    anio_t = sys.argv[2] if len(sys.argv) >= 3 else "2026"
    print(f"[TEST] Generando Excel Billetera MP para {mes_t}/{anio_t}...")
    datos = ejecutar_matcheo_billetera_core(mes_t, anio_t)
    ok = generar_excel_matcheo_billetera(datos, mes_t, anio_t)
    print(f"  -> Resultado generación Excel: {'OK' if ok else 'ERROR'}")
