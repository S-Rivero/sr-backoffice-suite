"""
facturas_proveedores/in_pdf_andreani.py
Rol: Ingestor / Parser de Facturas de Andreani en formato PDF.

Extrae campos fiscales, datos de cabecera, importes, CAE y detalle
de órdenes de envío (OPs) de las facturas de Correo Andreani S.A.
"""

import os
import re
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pypdf

from sr_backoffice.core.excel_writer import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    BORDER_THIN_BOTTOM,
    BORDER_TOTAL,
    COLOR_ALERT_RED,
    COLOR_LIGHT_BLUE,
    COLOR_MATCH_GREEN,
    COLOR_NAVY,
    FILL_HEADER,
    FILL_SUBHEADER,
    FONT_BOLD,
    FONT_HEADER,
    FONT_NORMAL,
    autoajustar_columnas,
)
from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_path
from sr_backoffice.facturas_proveedores.proc_facturas import obtener_cuit_fallback_proveedor

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

FORMAT_MONEDA = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'


def limpiar_monto(match_obj) -> float:
    """Convierte un string numérico argentino (ej. 30.041,87) a float redondeado a 2 decimales."""
    if not match_obj:
        return 0.0
    val_str = match_obj.group(1).strip()
    val_str = val_str.replace(".", "").replace(",", ".")
    try:
        return round(float(val_str), 2)
    except ValueError:
        return 0.0


def procesar_pdf_andreani(filepath: str, mes_folder: str = "") -> tuple[dict, list[dict]]:
    """
    Parsea una factura individual de Andreani en formato PDF.
    Retorna (datos_factura, lista_items_ops).

    Extrae metadatos fiscales completos y el desglose de órdenes de envío (OPs).
    """
    p_path = Path(filepath)
    fname = p_path.name
    reader = pypdf.PdfReader(str(filepath))
    text = "\n".join([p.extract_text() for p in reader.pages if p.extract_text()])

    # 1. Comprobante y numeración
    comp_m = re.search(r"Nro de Comprobante:\s*([0-9A-Za-z]+)", text)
    comp_raw = comp_m.group(1).strip() if comp_m else ""

    # 04148A00224690 -> Pto Venta: 04148, Letra: A, Nro: 00224690
    if len(comp_raw) >= 13:
        pv = comp_raw[:5]
        letra = comp_raw[5]
        nro = comp_raw[6:]
    else:
        pv = "04148"
        letra = "A"
        nro = comp_raw

    tipo_erp = f"FAC{letra}"
    if letra == "A":
        tipo_erp = "FACPA"  # Factura A Proveedor en ERP
    elif letra == "B":
        tipo_erp = "FACPB"

    comp_erp = f"{tipo_erp} {pv}-{nro}"

    # 2. Fechas
    fecha_m = re.search(r"Fecha:\s*(\d{2}\.\d{2}\.\d{4})", text)
    fecha_str = fecha_m.group(1).replace(".", "/") if fecha_m else ""

    venc_m = re.search(r"Vencimiento\s*\n\s*(\d{2}\.\d{2}\.\d{4})", text)
    if not venc_m:
        venc_m = re.search(r"Vencimiento:?\s*(\d{2}\.\d{2}\.\d{4})", text)
    venc_str = venc_m.group(1).replace(".", "/") if venc_m else fecha_str

    fecha_iso = ""
    if fecha_str:
        try:
            f_dt = datetime.strptime(fecha_str, "%d/%m/%Y")
            fecha_iso = f_dt.strftime("%Y_%m_%d")
            if not mes_folder:
                mes_folder = f_dt.strftime("%Y_%m")
        except Exception:
            pass

    # 3. CUITs y Proveedor
    cuit_emisor_m = re.search(r"CUIT:\s*(\d{11})", text)
    if cuit_emisor_m:
        cuit_raw = cuit_emisor_m.group(1)
        cuit_formateado = f"{cuit_raw[:2]}-{cuit_raw[2:10]}-{cuit_raw[10:]}"
    else:
        cuit_fb = obtener_cuit_fallback_proveedor("andreani")
        cuit_dig = re.sub(r"\D", "", cuit_fb)
        cuit_formateado = (
            f"{cuit_dig[:2]}-{cuit_dig[2:10]}-{cuit_dig[10:]}"
            if len(cuit_dig) == 11
            else cuit_fb
        )

    # 4. Importes Fiscales
    subt_m = re.search(r"Subtotal\s*\n\s*([\d\.,]+)", text)
    iva_m = re.search(r"IVA Inscripto\s*\n\s*([\d\.,]+)", text)
    iibb_m = re.search(r"IIBB Percepci.n\s*\n\s*([\d\.,]+)", text)
    perc_iva_m = re.search(r"Percepci.n IVA\s*\n\s*([\d\.,]+)", text)
    tot_m = re.search(r"Total\s*\n\s*([\d\.,]+)", text)

    neto = limpiar_monto(subt_m)
    iva = limpiar_monto(iva_m)
    iibb = limpiar_monto(iibb_m)
    perc_iva = limpiar_monto(perc_iva_m)
    total = limpiar_monto(tot_m)

    # 5. Datos de Trazabilidad y Fiscales
    cae_m = re.search(r"C\.A\.E\.\s*N[°]:\s*(\d+)", text)
    cae = cae_m.group(1).strip() if cae_m else ""

    venc_cae_m = re.search(r"Vencimiento CAE:?\s*(\d{2}\.\d{2}\.\d{4})", text)
    venc_cae = venc_cae_m.group(1).replace(".", "/") if venc_cae_m else ""

    nro_int_m = re.search(r"Nro interno:\s*(\d+)", text)
    nro_interno = nro_int_m.group(1).strip() if nro_int_m else ""

    nro_mp_m = re.search(r"Nro MP:\s*(\d+)", text)
    nro_mp = nro_mp_m.group(1).strip() if nro_mp_m else ""

    # 6. Desglose de Órdenes de Envío (OPs)
    # Ej: 600000000000000084  Distribución Nº OP AO:C0C53D0B          6.761,33
    op_matches = re.findall(r"(\d{18})\s+(Distribuci.n\s+N.\s+OP\s+([A-Z0-9:]+))\s+([\d\.,]+)", text)
    items_ops = []
    for op in op_matches:
        cod_concepto = op[0]
        desc_servicio = op[1]
        nro_op = op[2]
        monto_op = round(float(op[3].replace(".", "").replace(",", ".")), 2)
        items_ops.append({
            "Periodo": mes_folder,
            "Comprobante": comp_erp,
            "Fecha": fecha_str,
            "Concepto": cod_concepto,
            "Descripcion": desc_servicio,
            "OP": nro_op,
            "Neto": monto_op,
            "NroMP": nro_mp,
            "Archivo": fname,
        })

    datos_factura = {
        "Periodo": mes_folder,
        "Fecha": fecha_str,
        "Fecha_ISO": fecha_iso,
        "Vencimiento": venc_str,
        "Tipo": tipo_erp,
        "PtoVenta": pv,
        "NroComp": nro,
        "Comprobante": comp_erp,
        "Proveedor": "CORREO ANDREANI S.A.",
        "CUIT": cuit_formateado,
        "NetoGravado": neto,
        "IVA21": iva,
        "PercepIIBB": iibb,
        "PercepIVA": perc_iva,
        "NoGravado": 0.0,
        "Total": total,
        "CAE": cae,
        "VencCAE": venc_cae,
        "NroMP": nro_mp,
        "NroInterno": nro_interno,
        "CantEnvios": len(items_ops),
        "Archivo": fname,
        "ArchivoOriginal": fname,
    }

    return datos_factura, items_ops


def crear_excel_resumen(facturas: list, ops: list, path_destino: str):
    """
    Genera el libro Excel profesional con estilos corporativos para carga en el ERP.
    """
    erp_nombre = str(get_erp_config().get("nombre", "ERP") or "ERP").strip() or "ERP"
    wb = openpyxl.Workbook()

    # ----------------------------------------------------
    # HOJA 1: CARGA ERP
    # ----------------------------------------------------
    ws_erp = wb.active
    ws_erp.title = f"Carga {erp_nombre}"
    ws_erp.views.sheetView[0].showGridLines = True

    headers_erp = [
        "Período", "CUIT Proveedor", "Proveedor", f"Comprobante {erp_nombre}", f"Tipo {erp_nombre}",
        "Pto Venta", "Nro Comprobante", "Fecha Emisión", "Neto Gravado (21%)",
        "IVA (21%)", "Percep. IIBB", "Percep. IVA", "No Gravado", "Total Factura",
        "Nro MP (Pago)", "Nro Interno Andreani", "Cant. Envíos", "Archivo PDF",
        "C.A.E.", "Vto. CAE", "Fecha Vto",
    ]

    ws_erp.append(headers_erp)
    for col_idx in range(1, len(headers_erp) + 1):
        cell = ws_erp.cell(row=1, column=col_idx)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER

    row_idx = 2
    for f in facturas:
        try:
            nro_comp_val = int(f["NroComp"])
        except (ValueError, TypeError):
            nro_comp_val = f["NroComp"]

        ws_erp.append([
            f.get("Periodo", ""),
            f.get("CUIT", ""),
            f.get("Proveedor", ""),
            f.get("Comprobante", ""),
            f.get("Tipo", ""),
            f.get("PtoVenta", ""),
            nro_comp_val,
            f.get("Fecha", ""),
            f.get("NetoGravado", 0.0),
            f.get("IVA21", 0.0),
            f.get("PercepIIBB", 0.0),
            f.get("PercepIVA", 0.0),
            f.get("NoGravado", 0.0),
            f.get("Total", 0.0),
            str(f.get("NroMP", "")),
            str(f.get("NroInterno", "")),
            f.get("CantEnvios", 0),
            f.get("Archivo", ""),
            str(f.get("CAE", "")),
            f.get("VencCAE", ""),
            f.get("Vencimiento", ""),
        ])

        # Formatos por celda
        ws_erp.cell(row=row_idx, column=1).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=2).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=3).alignment = ALIGN_LEFT
        ws_erp.cell(row=row_idx, column=4).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=5).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=6).alignment = ALIGN_CENTER

        # Col 7: Nro Comprobante con separador de miles
        cell_nro = ws_erp.cell(row=row_idx, column=7)
        if isinstance(nro_comp_val, (int, float)):
            cell_nro.number_format = "#,##0"
            cell_nro.alignment = ALIGN_RIGHT
        else:
            cell_nro.alignment = ALIGN_CENTER

        ws_erp.cell(row=row_idx, column=8).alignment = ALIGN_CENTER

        # Moneda: Cols 9, 10, 11, 12, 13, 14
        for c in range(9, 15):
            cell_mon = ws_erp.cell(row=row_idx, column=c)
            cell_mon.number_format = FORMAT_MONEDA
            cell_mon.alignment = ALIGN_RIGHT

        # Trazabilidad / Texto
        ws_erp.cell(row=row_idx, column=15).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=15).number_format = "@"
        ws_erp.cell(row=row_idx, column=16).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=17).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=18).alignment = ALIGN_LEFT
        ws_erp.cell(row=row_idx, column=19).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=19).number_format = "@"
        ws_erp.cell(row=row_idx, column=20).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=21).alignment = ALIGN_CENTER

        # Borde inferior sutil
        for c in range(1, len(headers_erp) + 1):
            ws_erp.cell(row=row_idx, column=c).border = BORDER_THIN_BOTTOM
            ws_erp.cell(row=row_idx, column=c).font = FONT_NORMAL

        row_idx += 1

    # Fila de Totales Generales
    if facturas:
        tot_neto = sum(f.get("NetoGravado", 0.0) for f in facturas)
        tot_iva = sum(f.get("IVA21", 0.0) for f in facturas)
        tot_iibb = sum(f.get("PercepIIBB", 0.0) for f in facturas)
        tot_perc_iva = sum(f.get("PercepIVA", 0.0) for f in facturas)
        tot_nograv = sum(f.get("NoGravado", 0.0) for f in facturas)
        tot_total = sum(f.get("Total", 0.0) for f in facturas)
        tot_ops = sum(f.get("CantEnvios", 0) for f in facturas)

        fila_tot = [
            "TOTALES", "", "", f"Facturas: {len(facturas)}", "", "", "", "",
            tot_neto, tot_iva, tot_iibb, tot_perc_iva, tot_nograv, tot_total,
            "", "", tot_ops, "", "", "", "",
        ]
        ws_erp.append(fila_tot)

        for c in range(1, len(headers_erp) + 1):
            cell = ws_erp.cell(row=row_idx, column=c)
            cell.font = FONT_BOLD
            cell.border = BORDER_TOTAL
            cell.fill = FILL_SUBHEADER
            if c in range(9, 15):
                cell.number_format = FORMAT_MONEDA
                cell.alignment = ALIGN_RIGHT
            elif c == 17:
                cell.alignment = ALIGN_CENTER
            elif c in [1, 4]:
                cell.alignment = ALIGN_CENTER

    autoajustar_columnas(ws_erp, min_width=12, max_width=45)

    # ----------------------------------------------------
    # HOJA 2: DETALLE ENVÍOS (OPS)
    # ----------------------------------------------------
    ws_ops = wb.create_sheet(title="Detalle Envíos (OPs)")
    ws_ops.views.sheetView[0].showGridLines = True

    headers_ops = [
        "Período", f"Comprobante {erp_nombre}", "Fecha Emisión", "N° Orden / Envío (OP)",
        "Concepto / Servicio", "Descripción Servicio", "Importe Neto ($)",
        "Nro MP (Pago)", "Archivo PDF",
    ]

    ws_ops.append(headers_ops)
    for col_idx in range(1, len(headers_ops) + 1):
        cell = ws_ops.cell(row=1, column=col_idx)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER

    row_op_idx = 2
    for op in ops:
        ws_ops.append([
            op.get("Periodo", ""),
            op.get("Comprobante", ""),
            op.get("Fecha", ""),
            op.get("OP", ""),
            str(op.get("Concepto", "")),
            op.get("Descripcion", ""),
            op.get("Neto", 0.0),
            str(op.get("NroMP", "")),
            op.get("Archivo", ""),
        ])
        ws_ops.cell(row=row_op_idx, column=1).alignment = ALIGN_CENTER
        ws_ops.cell(row=row_op_idx, column=2).alignment = ALIGN_CENTER
        ws_ops.cell(row=row_op_idx, column=3).alignment = ALIGN_CENTER
        ws_ops.cell(row=row_op_idx, column=4).alignment = ALIGN_CENTER
        ws_ops.cell(row=row_op_idx, column=5).alignment = ALIGN_CENTER
        ws_ops.cell(row=row_op_idx, column=6).alignment = ALIGN_LEFT

        cell_neto = ws_ops.cell(row=row_op_idx, column=7)
        cell_neto.number_format = FORMAT_MONEDA
        cell_neto.alignment = ALIGN_RIGHT

        ws_ops.cell(row=row_op_idx, column=8).alignment = ALIGN_CENTER
        ws_ops.cell(row=row_op_idx, column=9).alignment = ALIGN_LEFT

        for c in range(1, len(headers_ops) + 1):
            ws_ops.cell(row=row_op_idx, column=c).border = BORDER_THIN_BOTTOM
            ws_ops.cell(row=row_op_idx, column=c).font = FONT_NORMAL

        row_op_idx += 1

    if ops:
        tot_neto_ops = sum(item.get("Neto", 0.0) for item in ops)
        fila_tot_ops = ["TOTALES", "", "", f"Envíos: {len(ops)}", "", "", tot_neto_ops, "", ""]
        ws_ops.append(fila_tot_ops)
        for c in range(1, len(headers_ops) + 1):
            cell = ws_ops.cell(row=row_op_idx, column=c)
            cell.font = FONT_BOLD
            cell.border = BORDER_TOTAL
            cell.fill = FILL_SUBHEADER
            if c == 7:
                cell.number_format = FORMAT_MONEDA
                cell.alignment = ALIGN_RIGHT
            elif c in [1, 4]:
                cell.alignment = ALIGN_CENTER

    autoajustar_columnas(ws_ops, min_width=14, max_width=45)

    # Guardar archivo con manejo defensivo
    os.makedirs(os.path.dirname(path_destino), exist_ok=True)
    try:
        wb.save(path_destino)
    except PermissionError:
        print(f"[ALERTA PERMISSION_ERROR] El archivo {path_destino} está abierto en otra aplicación.")
        raise


def ejecutar_extraccion_andreani(mes=None, anio=None, modo="todos") -> dict:
    """
    Función orquestadora para la extracción consolidada de facturas Andreani.
    """
    erp_nombre = str(get_erp_config().get("nombre", "ERP") or "ERP").strip() or "ERP"
    print("=" * 65)
    print(f"      EXTRACTOR DE FACTURAS ANDREANI - CARGA EN {erp_nombre.upper()}")
    print("=" * 65)

    dir_andreani = get_path("facturas_proveedores", "1_Entrada/andreani")
    if not dir_andreani.exists():
        print(f"[ERROR CRÍTICO] La carpeta de Facturas Andreani no existe:\n  {dir_andreani}")
        return {"status": "error", "mensaje": "Carpeta origen inexistente"}

    subcarpetas = []
    if modo == "mes" and mes and anio:
        mes_str = str(mes).zfill(2)
        anio_str = str(anio).strip()
        filtro_nombre = f"{anio_str}_{mes_str}"
        target_dir = dir_andreani / filtro_nombre
        if target_dir.exists() and target_dir.is_dir():
            subcarpetas = [target_dir]
        else:
            print(f"[AVISO] No se encontró la carpeta del período: {filtro_nombre}")
    else:
        subcarpetas = sorted([d for d in dir_andreani.iterdir() if d.is_dir() and not d.name.startswith((".", "_"))])

    if not subcarpetas:
        pdf_directos = list(dir_andreani.glob("*.pdf")) + list(dir_andreani.glob("*.PDF"))
        if pdf_directos:
            subcarpetas = [dir_andreani]
        else:
            print(f"[AVISO] No hay comprobantes para procesar en {dir_andreani}")
            return {"status": "vacio", "mensaje": "Sin archivos para procesar"}

    print(f"-> Carpetas a escanear: {[d.name for d in subcarpetas]}")

    todas_facturas = []
    todos_ops = []

    for folder in subcarpetas:
        pdf_files = sorted(
            list({p.resolve(): p for p in (list(folder.glob("*.pdf")) + list(folder.glob("*.PDF")))}.values()),
            key=lambda x: x.name,
        )
        print(f"\n[-] Procesando [{folder.name}]: {len(pdf_files)} comprobantes encontrados...")

        facturas_mes = []
        ops_mes = []

        for pdf_path in pdf_files:
            try:
                factura, items = procesar_pdf_andreani(str(pdf_path), folder.name)
                todas_facturas.append(factura)
                todos_ops.extend(items)
                facturas_mes.append(factura)
                ops_mes.extend(items)
            except Exception as e:
                print(f"  [ERROR] Error al procesar {pdf_path.name}: {e}")

        if facturas_mes:
            subt_mes = sum(f.get("NetoGravado", 0.0) for f in facturas_mes)
            iva_mes = sum(f.get("IVA21", 0.0) for f in facturas_mes)
            tot_mes = sum(f.get("Total", 0.0) for f in facturas_mes)
            print(f"   [OK] Facturas procesadas para {folder.name}: {len(facturas_mes)}")
            print(f"        Neto: ${subt_mes:,.2f} | IVA: ${iva_mes:,.2f} | Total: ${tot_mes:,.2f}")

    if not todas_facturas:
        print("\n[AVISO] No se pudo extraer ninguna factura válida.")
        return {"status": "sin_datos", "mensaje": "0 facturas extraídas"}

    todas_facturas.sort(key=lambda x: (x.get("Periodo", ""), x.get("Fecha", ""), x.get("NroComp", "")))
    todos_ops.sort(key=lambda x: (x.get("Periodo", ""), x.get("Fecha", ""), x.get("Comprobante", "")))

    path_consolidado = get_path("facturas_proveedores", "2_Resultados/Resumen_Facturas_Andreani.xlsx")
    crear_excel_resumen(todas_facturas, todos_ops, str(path_consolidado))

    tot_neto_gral = sum(f.get("NetoGravado", 0.0) for f in todas_facturas)
    tot_iva_gral = sum(f.get("IVA21", 0.0) for f in todas_facturas)
    tot_gral = sum(f.get("Total", 0.0) for f in todas_facturas)

    print("\n" + "=" * 65)
    print("           RESUMEN CONSOLIDADO FINAL")
    print("=" * 65)
    print(f" Comprobantes procesados:  {len(todas_facturas)}")
    print(f" Envíos / OPs detallados:  {len(todos_ops)}")
    print(f" Neto Gravado Total:       $ {tot_neto_gral:>14,.2f}")
    print(f" IVA (21%) Total:          $ {tot_iva_gral:>14,.2f}")
    print(f" Total Comprobantes:       $ {tot_gral:>14,.2f}")
    print("\n Archivo maestro guardado:")
    print(f" -> {path_consolidado}")
    print("=" * 65)

    return {
        "status": "ok",
        "total_facturas": len(todas_facturas),
        "total_ops": len(todos_ops),
        "total_neto": tot_neto_gral,
        "total_iva": tot_iva_gral,
        "total_general": tot_gral,
        "archivo_salida": str(path_consolidado),
    }


if __name__ == "__main__":
    if len(sys.argv) == 3:
        ejecutar_extraccion_andreani(mes=sys.argv[1], anio=sys.argv[2], modo="mes")
    elif len(sys.argv) == 2:
        param = sys.argv[1].strip()
        if "_" in param:
            partes = param.split("_")
            ejecutar_extraccion_andreani(mes=partes[1], anio=partes[0], modo="mes")
        else:
            ejecutar_extraccion_andreani(modo="todos")
    else:
        ejecutar_extraccion_andreani(modo="todos")
