"""
facturas_proveedores/in_pdf_linkedstore.py
Rol: Ingestor / Parser de Facturas de LinkedStore SRL (Tiendanube) en formato PDF.

Extrae campos fiscales, datos de emisor/receptor, desglose de planes y tarifas
por transacción, CAE y alícuotas impositivas de las facturas de Linkedstore Argentina SRL.
"""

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
from sr_backoffice.facturas_proveedores.proc_facturas import (
    obtener_config_proveedor,
    obtener_cuit_fallback_proveedor,
)

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

FORMAT_MONEDA = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'


def limpiar_monto_robusto(val) -> float:
    """
    Convierte de forma segura strings con montos (formato argentino o internacional) a float.
    Ej: '65288.43', '1.234,56', '$979.6' -> float
    """
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return round(float(val), 2)

    s = str(val).replace("$", "").strip()
    if not s:
        return 0.0

    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")

    try:
        return round(float(s), 2)
    except ValueError:
        return 0.0


def procesar_pdf_linkedstore(filepath: str) -> dict:
    """
    Parsea una factura o nota de crédito individual de Linkedstore Argentina SRL (Tiendanube).
    Extrae todos los atributos fiscales, datos de emisor/receptor, conceptos e impuestos.
    """
    path_obj = Path(filepath)
    fname = path_obj.name

    reader = pypdf.PdfReader(str(filepath))
    text = "\n".join([p.extract_text() for p in reader.pages if p.extract_text()])

    # 1. Tipo de Comprobante (Factura vs Nota de Crédito)
    es_nc = bool(re.search(r"Nota\s+de\s+cr[eé]dito", text, re.IGNORECASE))
    tipo_erp = "NCPA" if es_nc else "FACPA"
    tipo_desc = "Nota de Crédito A" if es_nc else "Factura A"

    # 2. Punto de Venta y Número de Comprobante
    comp_m = re.search(r"N[º°\?]?\s*:\s*(\d{4,5})-(\d+)", text)
    if comp_m:
        pv = comp_m.group(1).zfill(4)
        nro = comp_m.group(2)
        if nro.isdigit():
            nro = nro.zfill(8)
    else:
        pv = "0003"
        nro_m = re.search(r"0003-(\d+)", text)
        nro = nro_m.group(1) if nro_m else ""
        if nro.isdigit():
            nro = nro.zfill(8)

    comp_erp = f"{tipo_erp} {pv}-{nro}"

    # 3. Fecha de Emisión y Período Contable
    fecha_m = re.search(r"Fecha:\s*(\d{2}/\d{2}/\d{4})", text)
    fecha_str = fecha_m.group(1) if fecha_m else ""

    if fecha_str and len(fecha_str) == 10:
        d, m, y = fecha_str.split("/")
        periodo_fiscal = f"{y}_{m}"
        fecha_iso = f"{y}_{m}_{d}"
    else:
        periodo_fiscal = "SIN_FECHA"
        fecha_iso = ""

    # Fecha Vencimiento de pago / CAE
    venc_pago_m = re.search(r"Fecha\s+(?:de\s+)?Vto\.?\s+(?:para\s+el\s+)?pago\s*:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
    venc_pago = venc_pago_m.group(1).strip() if venc_pago_m else ""

    # 4. Datos del Emisor y Receptor
    cuit_em_m = re.search(r"CUIT:\s*([\d-]+)", text)
    cuit_emisor = cuit_em_m.group(1) if cuit_em_m else obtener_cuit_fallback_proveedor("linkedstore")
    proveedor = "LINKEDSTORE ARGENTINA SRL"

    iibb_em_m = re.search(r"Nro\.\s*Ing\.\s*Brutos:\s*([\d-]+)", text)
    nro_iibb_fb = str(obtener_config_proveedor("linkedstore").get("nro_iibb_fallback", "") or "").strip()
    nro_iibb_emisor = iibb_em_m.group(1) if iibb_em_m else nro_iibb_fb

    # 5. Concepto y Período del Servicio
    conc_m = re.search(r"1\s+((Plan|Tarifa por transacci[oó\?]?n)[^\$]+)\s*\$\s*([\d\.,]+)", text, re.IGNORECASE)
    if conc_m:
        detalle_raw = conc_m.group(1).strip()
        tipo_servicio = "Plan" if "Plan" in conc_m.group(2) else "Tarifa por transacción"
        monto_neto = limpiar_monto_robusto(conc_m.group(3))

        f_desde_m = re.search(r"del\s+(\d{2}/\d{2}/\d{4})", detalle_raw)
        f_hasta_m = re.search(r"hasta\s+(\d{2}/\d{2}/\d{4})", detalle_raw)
        serv_desde = f_desde_m.group(1) if f_desde_m else ""
        serv_hasta = f_hasta_m.group(1) if f_hasta_m else ""
        periodo_servicio = f"{serv_desde} hasta {serv_hasta}" if (serv_desde and serv_hasta) else detalle_raw
    else:
        tipo_servicio = "Servicio Tiendanube"
        detalle_raw = "Servicio de Plataforma"
        monto_neto = 0.0
        serv_desde = ""
        serv_hasta = ""
        periodo_servicio = ""

    # 6. Importes Fiscales
    tot_m = re.search(r"Total\s*\$?\s*([\d\.,]+)", text)
    iva_m = re.search(r"IVA\s*\(21%\)\s*\$?\s*([\d\.,]+)", text)
    iibb_m = re.search(r"Percepci[oó\?]?n\s+seg[uú\?]?n\s+IIBB.*?\$\s*([\d\.,]+)", text, re.IGNORECASE)

    total = limpiar_monto_robusto(tot_m.group(1)) if tot_m else 0.0
    iva21 = limpiar_monto_robusto(iva_m.group(1)) if iva_m else 0.0
    percep_iibb = limpiar_monto_robusto(iibb_m.group(1)) if iibb_m else 0.0

    # Si monto_neto no se extrajo del concepto, calcular por diferencia
    if monto_neto == 0.0 and total > 0.0:
        monto_neto = round(total - iva21 - percep_iibb, 2)

    # 7. Fiscal AFIP / CAE
    cae_m = re.search(r"C\.A\.E\.?\s*N[º°\?]?\s*:\s*(\d{14})", text)
    cae = cae_m.group(1).strip() if cae_m else ""

    venc_cae_m = re.search(r"Fecha\s+Vto\.?\s+C\.A\.E\.?\s*:\s*(\d{2}/\d{2}/\d{4})", text)
    venc_cae = venc_cae_m.group(1).strip() if venc_cae_m else ""

    if not venc_pago:
        venc_pago = venc_cae if venc_cae else fecha_str

    return {
        "Periodo": periodo_fiscal,
        "Fecha": fecha_str,
        "Fecha_ISO": fecha_iso,
        "Vencimiento": venc_pago,
        "Tipo": tipo_erp,
        "TipoDesc": tipo_desc,
        "PtoVenta": pv,
        "NroComp": nro,
        "Comprobante": comp_erp,
        "Proveedor": proveedor,
        "CUIT": cuit_emisor,
        "NroIIBB": nro_iibb_emisor,
        "NetoGravado": monto_neto,
        "IVA21": iva21,
        "PercepIIBB": percep_iibb,
        "PercepIVA": 0.0,
        "NoGravado": 0.0,
        "Total": total,
        "CAE": cae,
        "VencCAE": venc_cae,
        "TipoServicio": tipo_servicio,
        "DetalleServicio": detalle_raw,
        "ServicioDesde": serv_desde,
        "ServicioHasta": serv_hasta,
        "PeriodoServicio": periodo_servicio,
        "Archivo": fname,
        "ArchivoOriginal": fname,
        "RutaArchivo": str(filepath),
    }


def crear_excel_resumen_linkedstore(facturas_unicas: list, duplicados_omitidos: list, path_destino: str):
    """
    Genera el libro Excel corporativo con 3 hojas:
      1. Carga ERP
      2. Detalle Conceptos
      3. Duplicados Omitidos
    """
    erp_nombre = str(get_erp_config().get("nombre", "ERP") or "ERP").strip() or "ERP"
    wb = openpyxl.Workbook()

    ws_erp = wb.active
    ws_erp.title = f"Carga {erp_nombre}"
    ws_erp.views.sheetView[0].showGridLines = True

    headers_erp = [
        "Período", "CUIT Proveedor", "Proveedor", f"Comprobante {erp_nombre}", f"Tipo {erp_nombre}",
        "Pto Venta", "Nro Comprobante", "Fecha Emisión", "Neto Gravado (21%)",
        "IVA (21%)", "Percep. IIBB", "Percep. IVA", "No Gravado", "Total Factura",
        "Concepto / Servicio", "Período Servicio", "Archivo PDF",
        "C.A.E.", "Vto. CAE",
    ]

    ws_erp.append(headers_erp)
    for col_idx in range(1, len(headers_erp) + 1):
        cell = ws_erp.cell(row=1, column=col_idx)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER

    row_idx = 2
    for f in facturas_unicas:
        try:
            nro_val = int(f["NroComp"])
        except (ValueError, TypeError):
            nro_val = f["NroComp"]

        ws_erp.append([
            f["Periodo"], f["CUIT"], f["Proveedor"], f["Comprobante"], f["Tipo"],
            f["PtoVenta"], nro_val, f["Fecha"], f["NetoGravado"], f["IVA21"],
            f["PercepIIBB"], f["PercepIVA"], f["NoGravado"], f["Total"],
            f["TipoServicio"], f["PeriodoServicio"], f["Archivo"],
            str(f["CAE"]), f["VencCAE"],
        ])

        ws_erp.cell(row=row_idx, column=1).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=2).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=3).alignment = ALIGN_LEFT
        ws_erp.cell(row=row_idx, column=4).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=5).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=6).alignment = ALIGN_CENTER

        cell_nro = ws_erp.cell(row=row_idx, column=7)
        if isinstance(nro_val, int):
            cell_nro.number_format = "#,##0"
            cell_nro.alignment = ALIGN_RIGHT
        else:
            cell_nro.alignment = ALIGN_CENTER

        ws_erp.cell(row=row_idx, column=8).alignment = ALIGN_CENTER

        for c in range(9, 15):
            cell_mon = ws_erp.cell(row=row_idx, column=c)
            cell_mon.number_format = FORMAT_MONEDA
            cell_mon.alignment = ALIGN_RIGHT

        ws_erp.cell(row=row_idx, column=15).alignment = ALIGN_LEFT
        ws_erp.cell(row=row_idx, column=16).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=17).alignment = ALIGN_LEFT

        ws_erp.cell(row=row_idx, column=18).number_format = "@"
        ws_erp.cell(row=row_idx, column=18).alignment = ALIGN_CENTER
        ws_erp.cell(row=row_idx, column=19).alignment = ALIGN_CENTER

        row_idx += 1

    if facturas_unicas:
        ws_erp.cell(row=row_idx, column=8, value="TOTAL GENERAL").font = FONT_BOLD
        ws_erp.cell(row=row_idx, column=8).alignment = ALIGN_RIGHT

        for c_idx, col_name in enumerate(["NetoGravado", "IVA21", "PercepIIBB", "PercepIVA", "NoGravado", "Total"], start=9):
            tot_val = sum(f[col_name] for f in facturas_unicas)
            c_cell = ws_erp.cell(row=row_idx, column=c_idx, value=tot_val)
            c_cell.font = FONT_BOLD
            c_cell.number_format = FORMAT_MONEDA
            c_cell.alignment = ALIGN_RIGHT
            c_cell.border = BORDER_TOTAL

    autoajustar_columnas(ws_erp)

    ws_conc = wb.create_sheet(title="Detalle Conceptos")
    ws_conc.views.sheetView[0].showGridLines = True

    headers_conc = [
        "Período", f"Comprobante {erp_nombre}", "Fecha Emisión", "Tipo Servicio",
        "Detalle Completo", "Servicio Desde", "Servicio Hasta",
        "Neto Gravado", "IVA (21%)", "Percep. IIBB (AGIP)", "Total Comprobante", "Archivo PDF",
    ]

    ws_conc.append(headers_conc)
    for col_idx in range(1, len(headers_conc) + 1):
        cell = ws_conc.cell(row=1, column=col_idx)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER

    row_c = 2
    for f in facturas_unicas:
        ws_conc.append([
            f["Periodo"], f["Comprobante"], f["Fecha"], f["TipoServicio"],
            f["DetalleServicio"], f["ServicioDesde"], f["ServicioHasta"],
            f["NetoGravado"], f["IVA21"], f["PercepIIBB"], f["Total"], f["Archivo"],
        ])

        ws_conc.cell(row=row_c, column=1).alignment = ALIGN_CENTER
        ws_conc.cell(row=row_c, column=2).alignment = ALIGN_CENTER
        ws_conc.cell(row=row_c, column=3).alignment = ALIGN_CENTER
        ws_conc.cell(row=row_c, column=4).alignment = ALIGN_CENTER
        ws_conc.cell(row=row_c, column=5).alignment = ALIGN_LEFT
        ws_conc.cell(row=row_c, column=6).alignment = ALIGN_CENTER
        ws_conc.cell(row=row_c, column=7).alignment = ALIGN_CENTER

        for c in range(8, 12):
            cell_mon = ws_conc.cell(row=row_c, column=c)
            cell_mon.number_format = FORMAT_MONEDA
            cell_mon.alignment = ALIGN_RIGHT

        ws_conc.cell(row=row_c, column=12).alignment = ALIGN_LEFT
        row_c += 1

    if facturas_unicas:
        ws_conc.cell(row=row_c, column=7, value="TOTALES").font = FONT_BOLD
        ws_conc.cell(row=row_c, column=7).alignment = ALIGN_RIGHT
        for c_idx, col_name in enumerate(["NetoGravado", "IVA21", "PercepIIBB", "Total"], start=8):
            tot_val = sum(f[col_name] for f in facturas_unicas)
            c_cell = ws_conc.cell(row=row_c, column=c_idx, value=tot_val)
            c_cell.font = FONT_BOLD
            c_cell.number_format = FORMAT_MONEDA
            c_cell.alignment = ALIGN_RIGHT
            c_cell.border = BORDER_TOTAL

    autoajustar_columnas(ws_conc)

    ws_dup = wb.create_sheet(title="Duplicados Omitidos")
    ws_dup.views.sheetView[0].showGridLines = True

    headers_dup = [
        "Archivo Omitido", "Archivo Original Conservado", "Tipo Comprobante",
        "Comprobante", "Fecha Emisión", "Total", "C.A.E.", "Motivo de Descarte",
    ]

    ws_dup.append(headers_dup)
    for col_idx in range(1, len(headers_dup) + 1):
        cell = ws_dup.cell(row=1, column=col_idx)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER

    row_d = 2
    if duplicados_omitidos:
        for d in duplicados_omitidos:
            ws_dup.append([
                d["ArchivoOmitido"], d["ArchivoConservado"], d["Tipo"],
                d["Comprobante"], d["Fecha"], d["Total"], str(d["CAE"]), d["Motivo"],
            ])

            ws_dup.cell(row=row_d, column=1).alignment = ALIGN_LEFT
            ws_dup.cell(row=row_d, column=2).alignment = ALIGN_LEFT
            ws_dup.cell(row=row_d, column=3).alignment = ALIGN_CENTER
            ws_dup.cell(row=row_d, column=4).alignment = ALIGN_CENTER
            ws_dup.cell(row=row_d, column=5).alignment = ALIGN_CENTER

            cell_tot = ws_dup.cell(row=row_d, column=6)
            cell_tot.number_format = FORMAT_MONEDA
            cell_tot.alignment = ALIGN_RIGHT

            ws_dup.cell(row=row_d, column=7).number_format = "@"
            ws_dup.cell(row=row_d, column=7).alignment = ALIGN_CENTER
            ws_dup.cell(row=row_d, column=8).alignment = ALIGN_LEFT

            row_d += 1
    else:
        ws_dup.append(["(Ninguno)", "-", "-", "-", "-", 0.0, "-", "No se detectaron archivos duplicados"])
        ws_dup.cell(row=row_d, column=1).alignment = ALIGN_CENTER
        ws_dup.cell(row=row_d, column=8).alignment = ALIGN_CENTER

    autoajustar_columnas(ws_dup)

    dest_path = Path(path_destino)
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(str(dest_path))
    except PermissionError:
        print(f"[ALERTA] Archivo en uso: {dest_path.name}. Guardando con timestamp...")
        path_alt = dest_path.with_name(f"{dest_path.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{dest_path.suffix}")
        wb.save(str(path_alt))
        print(f" -> Guardado exitosamente en: {path_alt}")


def ejecutar_extraccion_linkedstore(periodo=None, modo="todos") -> dict:
    """
    Función orquestadora principal para la extracción, deduplicación y reporte
    de facturas de Linkedstore Argentina SRL (Tiendanube).
    """
    erp_nombre = str(get_erp_config().get("nombre", "ERP") or "ERP").strip() or "ERP"
    print("=" * 65)
    print(f"    EXTRACTOR DE FACTURAS LINKEDSTORE - CARGA EN {erp_nombre.upper()}")
    print("=" * 65)

    dir_ls = get_path("facturas_proveedores", "1_Entrada/linkedstore")
    if not dir_ls.exists():
        print(f"[ERROR CRÍTICO] La carpeta de Facturas Linkedstore no existe:\n  {dir_ls}")
        return {"status": "error", "mensaje": "Carpeta origen inexistente"}

    pdf_files_raw = list(dir_ls.glob("*.pdf")) + list(dir_ls.glob("*.PDF"))
    for sub in dir_ls.iterdir():
        if sub.is_dir() and not sub.name.startswith((".", "_")):
            pdf_files_raw.extend(list(sub.glob("*.pdf")) + list(sub.glob("*.PDF")))

    archivos_pdf = sorted(list({p.resolve(): p for p in pdf_files_raw}.values()), key=lambda x: x.name)

    if not archivos_pdf:
        print(f"[AVISO] No se encontraron archivos PDF en: {dir_ls}")
        return {"status": "vacio", "mensaje": "Sin archivos PDF"}

    print(f"-> Archivos PDF detectados en carpeta: {len(archivos_pdf)}")

    vistos_por_clave = {}
    duplicados_omitidos = []
    errores = []

    print("\n[-] Escaneando comprobantes...")
    for pdf_path in archivos_pdf:
        try:
            datos = procesar_pdf_linkedstore(str(pdf_path))
            clave_comp = (datos["Tipo"], datos["PtoVenta"], datos["NroComp"])

            if clave_comp in vistos_por_clave:
                existente = vistos_por_clave[clave_comp]
                actual_es_copia = (" (" in datos["Archivo"]) or (len(datos["Archivo"]) > len(existente["Archivo"]))

                if actual_es_copia:
                    omitido = datos
                    conservado = existente
                else:
                    omitido = existente
                    conservado = datos
                    vistos_por_clave[clave_comp] = datos

                duplicados_omitidos.append({
                    "ArchivoOmitido": omitido["Archivo"],
                    "ArchivoConservado": conservado["Archivo"],
                    "Tipo": omitido["Tipo"],
                    "Comprobante": omitido["Comprobante"],
                    "Fecha": omitido["Fecha"],
                    "Total": omitido["Total"],
                    "CAE": omitido["CAE"],
                    "Motivo": "Copia duplicada con idéntico número de comprobante y CAE",
                })
                print(f"   [DUPLICADO OMITIDO] {omitido['Archivo']} -> Duplica a: {conservado['Archivo']} ({omitido['Comprobante']})")
            else:
                vistos_por_clave[clave_comp] = datos
                print(f"   [OK] {datos['Archivo']:<36} | {datos['Comprobante']:<20} | ${datos['Total']:>10,.2f} | CAE: {datos['CAE']}")

        except Exception as e:
            print(f"   [ERROR] No se pudo procesar {pdf_path.name}: {e}")
            errores.append({"archivo": pdf_path.name, "error": str(e)})

    facturas_unicas = list(vistos_por_clave.values())

    if modo == "periodo" and periodo:
        p_filtro = str(periodo).strip()
        facturas_unicas = [f for f in facturas_unicas if f["Periodo"] == p_filtro]
        print(f"\n-> Filtrado por período {p_filtro}: {len(facturas_unicas)} comprobantes")

    if not facturas_unicas:
        print("\n[AVISO] No se obtuvieron comprobantes válidos para generar el reporte.")
        return {"status": "sin_datos", "mensaje": "0 comprobantes procesados"}

    facturas_unicas.sort(key=lambda x: (x["Periodo"], x["Fecha"], x["NroComp"]))

    path_salida = get_path("facturas_proveedores", "2_Resultados/Resumen_Facturas_Linkedstore.xlsx")
    crear_excel_resumen_linkedstore(facturas_unicas, duplicados_omitidos, str(path_salida))

    tot_neto = sum(f["NetoGravado"] for f in facturas_unicas)
    tot_iva = sum(f["IVA21"] for f in facturas_unicas)
    tot_iibb = sum(f["PercepIIBB"] for f in facturas_unicas)
    tot_gral = sum(f["Total"] for f in facturas_unicas)

    print("\n" + "=" * 65)
    print("           RESUMEN CONSOLIDADO FINAL LINKEDSTORE")
    print("=" * 65)
    print(f" Archivos PDF escaneados:   {len(archivos_pdf)}")
    print(f" Comprobantes únicos:       {len(facturas_unicas)}")
    print(f" Duplicados omitidos:       {len(duplicados_omitidos)}")
    print(f" Neto Gravado Total:        $ {tot_neto:>14,.2f}")
    print(f" IVA (21%) Total:           $ {tot_iva:>14,.2f}")
    print(f" Percepción IIBB Total:     $ {tot_iibb:>14,.2f}")
    print(f" Total Comprobantes:        $ {tot_gral:>14,.2f}")
    print("\n Reporte generado exitosamente:")
    print(f" -> {path_salida}")
    print("=" * 65)

    return {
        "status": "ok",
        "archivos_escaneados": len(archivos_pdf),
        "total_comprobantes": len(facturas_unicas),
        "duplicados_omitidos": len(duplicados_omitidos),
        "total_neto": tot_neto,
        "total_iva": tot_iva,
        "total_iibb": tot_iibb,
        "total_general": tot_gral,
        "archivo_salida": str(path_salida),
    }


if __name__ == "__main__":
    if len(sys.argv) >= 2:
        param = sys.argv[1].strip()
        if param.lower() == "todos":
            ejecutar_extraccion_linkedstore(modo="todos")
        elif "_" in param or "-" in param:
            ejecutar_extraccion_linkedstore(periodo=param.replace("-", "_"), modo="periodo")
        else:
            ejecutar_extraccion_linkedstore(modo="todos")
    else:
        ejecutar_extraccion_linkedstore(modo="todos")
