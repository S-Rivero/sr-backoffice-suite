"""
facturas_proveedores/in_pdf_dlocal.py
Rol: Ingestor / Parser de Facturas de DLocal (DLOCAL ARGENTINA S.A.) en formato PDF.

Extrae campos fiscales, datos de emisor/receptor, conceptos de servicios (Payin,
tasas Pago Nube, cuotas simples), CAE y alícuotas impositivas de las facturas
y notas de crédito de DLocal Argentina S.A.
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
from sr_backoffice.facturas_proveedores.proc_facturas import obtener_cuit_fallback_proveedor

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

FORMAT_MONEDA = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'


def limpiar_monto_robusto(val) -> float:
    """
    Convierte de forma segura strings con montos (formato argentino o internacional) a float redondeado a 2 decimales.
    Ej: '1.729,71', '$ 1.729,710', '2110.25' -> float
    """
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return round(float(val), 2)

    s = str(val).replace("$", "").strip()
    if not s:
        return 0.0

    if "." in s and "," in s:
        # Formato argentino con separador de miles '.' y decimal ','
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        # Decimal con coma
        s = s.replace(",", ".")

    try:
        return round(float(s), 2)
    except ValueError:
        return 0.0


def procesar_pdf_dlocal(filepath: str) -> dict:
    """
    Parsea una factura o nota de crédito individual de DLOCAL ARGENTINA S.A.
    Extrae todos los atributos fiscales, datos de emisor/receptor, conceptos e impuestos.
    Nota: Los PDFs de DLocal habitualmente incluyen Original, Duplicado y Triplicado (3 páginas).
    Se lee la primera página representativa del comprobante descartando duplicados internos.
    """
    path_obj = Path(filepath)
    fname = path_obj.name

    reader = pypdf.PdfReader(str(filepath))
    if not reader.pages:
        raise ValueError("El archivo PDF no contiene páginas legibles.")

    # Tomar la página 1 donde están todos los datos fiscales del Original
    text = reader.pages[0].extract_text() or ""
    if not text.strip() and len(reader.pages) > 1:
        text = "\n".join([p.extract_text() for p in reader.pages if p.extract_text()])

    # 1. Tipo de Comprobante (Factura vs Nota de Crédito / Letra A o B)
    es_nc = bool(re.search(r"Nota\s+de\s+cr[eé]dito", text, re.IGNORECASE))
    es_letra_b = bool(re.search(r"(?:FACTURA|NOTA\s+DE\s+CR[EÉ]DITO)\s+B", text, re.IGNORECASE))

    if es_nc:
        tipo_erp = "NCPB" if es_letra_b else "NCPA"
        tipo_desc = "Nota de Crédito B" if es_letra_b else "Nota de Crédito A"
    else:
        tipo_erp = "FACPB" if es_letra_b else "FACPA"
        tipo_desc = "Factura B" if es_letra_b else "Factura A"

    # 2. Punto de Venta y Número de Comprobante
    comp_m = re.search(r"Nro\.?\s*:\s*(\d{4,5})-(\d+)", text)
    if comp_m:
        pv = comp_m.group(1).zfill(5)
        nro = comp_m.group(2)
        if nro.isdigit():
            nro = nro.zfill(8)
    else:
        pv = "00007"
        nro_m = re.search(r"00007-(\d+)", text)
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

    # Fecha Vencimiento de pago
    venc_pago_m = re.search(r"Fecha\s+(?:de\s+)?Vto\.?\s+(?:para\s+el\s+)?pago\s*:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
    venc_pago = venc_pago_m.group(1).strip() if venc_pago_m else ""

    # Período Facturado / Prestación de Servicio
    perf_m = re.search(r"Per[ií]odo\s+facturado:\s*(\d{2}/\d{2}/\d{4})\s+al\s+(\d{2}/\d{2}/\d{4})", text)
    if perf_m:
        serv_desde = perf_m.group(1)
        serv_hasta = perf_m.group(2)
        periodo_servicio = f"{serv_desde} al {serv_hasta}"
    else:
        serv_desde = ""
        serv_hasta = ""
        periodo_servicio = ""

    # 4. Datos del Emisor y Receptor
    cuit_em_m = re.search(r"CUIT:\s*(\d{11})", text)
    if cuit_em_m:
        cuit_raw = cuit_em_m.group(1)
        cuit_emisor = f"{cuit_raw[:2]}-{cuit_raw[2:10]}-{cuit_raw[10:]}"
    else:
        cuit_emisor = obtener_cuit_fallback_proveedor("dlocal")
    proveedor = "DLOCAL ARGENTINA S.A"

    iibb_em_m = re.search(r"Ingresos\s+Brutos:\s*([\d-]+)", text)
    nro_iibb_emisor = iibb_em_m.group(1) if iibb_em_m else "153887610"

    # 5. Concepto y Período del Servicio
    conc_m = re.search(r"1\s+unidades\s+(.*?)\s*[\$]?\s*[\d\.,]+\s+0%", text, re.DOTALL)
    if conc_m:
        detalle_raw = conc_m.group(1).replace("\n", " ").strip()
        tipo_servicio = "Payin - Tasa Pago Nube / Cuota Simple"
    else:
        tipo_servicio = "Servicio DLocal"
        detalle_raw = "Payin - Tasa Pago Nube / Cuota Simple"

    # 6. Importes Fiscales
    neto_m = re.search(r"Importe\s+neto\s+gravado\s*[\$\s]*([\d\.,]+)", text)
    iva_m = re.search(r"IVA\s*21%\s*[\$\s]*([\d\.,]+)", text)
    iibb_m = re.search(r"(?:Percepcion|Percepci[oó]n)\s+de\s+IIBB.*?\s+([\d\.,]+)", text, re.IGNORECASE)
    tot_m = re.search(r"Importe\s+Total\s*[\$\s]*([\d\.,]+)", text)

    monto_neto = limpiar_monto_robusto(neto_m.group(1)) if neto_m else 0.0
    iva21 = limpiar_monto_robusto(iva_m.group(1)) if iva_m else 0.0
    percep_iibb = limpiar_monto_robusto(iibb_m.group(1)) if iibb_m else 0.0
    total = limpiar_monto_robusto(tot_m.group(1)) if tot_m else 0.0

    # Fallback si monto_neto no vino explícito
    if monto_neto == 0.0 and total > 0.0:
        monto_neto = round(total - iva21 - percep_iibb, 2)

    # 7. Fiscal AFIP / CAE
    cae_m = re.search(r"CAE\s+N[^\d]*(\d{14})", text)
    cae = cae_m.group(1).strip() if cae_m else ""

    venc_cae_m = re.search(r"vencimiento\s+CAE\s*:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)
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


def crear_excel_resumen_dlocal(facturas_unicas: list, duplicados_omitidos: list, path_destino: str):
    """
    Genera el libro Excel corporativo con 3 hojas:
      1. Carga ERP (formato homologado para carga en ERP)
      2. Detalle Conceptos (análisis gerencial de Payin, Cuota Simple y vigencias)
      3. Duplicados Omitidos (auditoría de archivos repetidos descartados)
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
        "Neto Gravado", "IVA (21%)", "Percep. IIBB (CABA)", "Total Comprobante", "Archivo PDF",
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


def ejecutar_extraccion_dlocal(periodo=None, modo="todos") -> dict:
    """
    Función orquestadora principal para la extracción, deduplicación y reporte
    de facturas de DLOCAL ARGENTINA S.A.
    """
    erp_nombre = str(get_erp_config().get("nombre", "ERP") or "ERP").strip() or "ERP"
    print("=" * 65)
    print(f"       EXTRACTOR DE FACTURAS DLOCAL - CARGA EN {erp_nombre.upper()}")
    print("=" * 65)

    dir_dl = get_path("facturas_proveedores", "1_Entrada/dlocal")
    if not dir_dl.exists():
        print(f"[ERROR CRÍTICO] La carpeta de Facturas DLocal no existe:\n  {dir_dl}")
        return {"status": "error", "mensaje": "Carpeta origen inexistente"}

    pdf_files_raw = list(dir_dl.glob("*.pdf")) + list(dir_dl.glob("*.PDF"))
    for sub in dir_dl.iterdir():
        if sub.is_dir() and not sub.name.startswith((".", "_")):
            pdf_files_raw.extend(list(sub.glob("*.pdf")) + list(sub.glob("*.PDF")))

    archivos_pdf = sorted(list({p.resolve(): p for p in pdf_files_raw}.values()), key=lambda x: x.name)

    if not archivos_pdf:
        print(f"[AVISO] No se encontraron archivos PDF en: {dir_dl}")
        return {"status": "vacio", "mensaje": "Sin archivos PDF"}

    print(f"-> Archivos PDF detectados en carpeta: {len(archivos_pdf)}")

    vistos_por_clave = {}
    duplicados_omitidos = []
    errores = []

    print("\n[-] Escaneando comprobantes...")
    for pdf_path in archivos_pdf:
        try:
            datos = procesar_pdf_dlocal(str(pdf_path))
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
                print(f"   [OK] {datos['Archivo']:<22} | {datos['Comprobante']:<22} | ${datos['Total']:>10,.2f} | CAE: {datos['CAE']}")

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

    path_salida = get_path("facturas_proveedores", "2_Resultados/Resumen_Facturas_DLocal.xlsx")
    crear_excel_resumen_dlocal(facturas_unicas, duplicados_omitidos, str(path_salida))

    tot_neto = sum(f["NetoGravado"] for f in facturas_unicas)
    tot_iva = sum(f["IVA21"] for f in facturas_unicas)
    tot_iibb = sum(f["PercepIIBB"] for f in facturas_unicas)
    tot_gral = sum(f["Total"] for f in facturas_unicas)

    print("\n" + "=" * 65)
    print("             RESUMEN CONSOLIDADO FINAL DLOCAL")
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
            ejecutar_extraccion_dlocal(modo="todos")
        elif "_" in param or "-" in param:
            ejecutar_extraccion_dlocal(periodo=param.replace("-", "_"), modo="periodo")
        else:
            ejecutar_extraccion_dlocal(modo="todos")
    else:
        ejecutar_extraccion_dlocal(modo="todos")
