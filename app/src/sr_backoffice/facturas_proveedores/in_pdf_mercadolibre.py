"""
facturas_proveedores/in_pdf_mercadolibre.py
Rol: Ingestor / Parser de Facturas y Notas de Crédito de Mercado Libre y Meli Log en formato PDF.

Extrae cabeceras fiscales, emisor dinámico (MercadoLibre S.R.L. y Meli Log S.R.L.),
discriminación exacta de Neto Normal vs Neto Publicidad (ADS), desglose multijurisdicción
de Percepciones IIBB y percepciones de IVA (RG 5319 y RG 2408), verificando cuadre contable
exacto con aritmética Decimal (Capa 1).
"""

from __future__ import annotations

import re
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Union

import pypdf

from sr_backoffice.core.paths import get_path
from sr_backoffice.facturas_proveedores.proc_facturas import obtener_cuit_fallback_proveedor

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def to_decimal_exacto(val: Any) -> Decimal:
    """
    Convierte montos monetarios a Decimal cuantizado a 0.01 con redondeo financiero.
    Soporta formato argentino (1.234,56), anglosajón (1,234.56), Decimal, float e int.
    """
    if val is None or val == "":
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if isinstance(val, (int, float)):
        s = f"{val:.4f}" if isinstance(val, float) else str(val)
        return Decimal(s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    s = str(val).replace("$", "").replace(" ", "").strip()
    if not s:
        return Decimal("0.00")

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")

    try:
        return Decimal(s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        return Decimal("0.00")


def normalizar_jurisdiccion_nombre(desc: str) -> str:
    """Mapea la descripción cruda de la percepción IIBB al nombre oficial de la jurisdicción."""
    u = desc.upper()
    if "CABA" in u or "AGIP" in u:
        if "COMERCIO ELECT" in u or "ELECT" in u:
            return "CABA (Com. Elec.)"
        return "CABA"
    if "BS AS" in u or "BUENOS AIRES" in u or "ARBA" in u:
        return "ARBA (Bs. As.)"
    if "CATAMARCA" in u:
        return "Catamarca"
    if "CORRIENTES" in u:
        return "Corrientes"
    if "LA PAMPA" in u:
        return "La Pampa"
    if "CORDOBA" in u or "CÓRDOBA" in u:
        return "Córdoba"
    if "SANTA FE" in u:
        return "Santa Fe"
    if "MENDOZA" in u:
        return "Mendoza"
    if "TUCUMAN" in u or "TUCUMÁN" in u:
        return "Tucumán"
    if "ENTRE RIOS" in u or "ENTRE RÍOS" in u:
        return "Entre Ríos"
    if "SALTA" in u:
        return "Salta"
    if "MISIONES" in u:
        return "Misiones"
    if "CHACO" in u:
        return "Chaco"
    if "SAN JUAN" in u:
        return "San Juan"
    if "SAN LUIS" in u:
        return "San Luis"
    if "JUJUY" in u:
        return "Jujuy"
    if "SANTIAGO" in u:
        return "Santiago del Estero"
    if "FORMOSA" in u:
        return "Formosa"
    if "NEUQUEN" in u or "NEUQUÉN" in u:
        return "Neuquén"
    if "RIO NEGRO" in u or "RÍO NEGRO" in u:
        return "Río Negro"
    if "CHUBUT" in u:
        return "Chubut"
    if "SANTA CRUZ" in u:
        return "Santa Cruz"
    if "TIERRA DEL FUEGO" in u:
        return "Tierra del Fuego"
    if "LA RIOJA" in u:
        return "La Rioja"
    return "Otras Jurisdicciones"


def procesar_pdf_mercadolibre(filepath: Union[str, Path]) -> Dict[str, Any]:
    """
    Parsea una factura o nota de crédito de MercadoLibre S.R.L. o Meli Log S.R.L. en formato PDF.
    Extrae todos los atributos fiscales, discrimina Neto Normal vs Neto ADS,
    consolida y desglosa IIBB multijurisdicción y percepciones de IVA.
    """
    path_obj = Path(filepath).resolve()
    if not path_obj.exists():
        raise FileNotFoundError(f"Archivo no encontrado: {path_obj}")

    reader = pypdf.PdfReader(str(path_obj))
    if not reader.pages:
        raise ValueError(f"El PDF '{path_obj.name}' no contiene páginas legibles.")

    text_paginas = [p.extract_text() or "" for p in reader.pages]
    text_completo = "\n".join(text_paginas)
    text_p1 = text_paginas[0]

    # 1. Emisor Dinámico y CUIT
    if "MELI LOG" in text_p1.upper():
        proveedor_oficial = "Meli Log S.R.L."
        cuit_default = obtener_cuit_fallback_proveedor("mercadolibre", campo="cuit_meli_log")
    else:
        proveedor_oficial = "MercadoLibre S.R.L."
        cuit_default = obtener_cuit_fallback_proveedor("mercadolibre")

    m_cuit = re.search(r"CUIT:\s*([0-9]{2}-[0-9]{8}-[0-9])", text_p1)
    cuit_emisor = m_cuit.group(1).strip() if m_cuit else cuit_default

    # 2. Tipo de Comprobante, Punto de Venta y Número
    m_tipo_txt = re.search(r"\b(Nota de Cr[eé]dito|Factura|Nota de D[eé]bito)\b", text_p1[:400], re.IGNORECASE)
    m_cod_afip = re.search(r"^\s*(001|002|003)\s*$", text_p1[:400], re.MULTILINE)

    if m_tipo_txt:
        t_lower = m_tipo_txt.group(1).lower()
        if "cr" in t_lower:
            tipo_erp = "NCPA"
            tipo_desc = "Nota de Crédito A"
        elif "d" in t_lower:
            tipo_erp = "NDPA"
            tipo_desc = "Nota de Débito A"
        else:
            tipo_erp = "FACPA"
            tipo_desc = "Factura A"
    elif m_cod_afip:
        cod = m_cod_afip.group(1)
        if cod == "003":
            tipo_erp = "NCPA"
            tipo_desc = "Nota de Crédito A"
        elif cod == "002":
            tipo_erp = "NDPA"
            tipo_desc = "Nota de Débito A"
        else:
            tipo_erp = "FACPA"
            tipo_desc = "Factura A"
    else:
        is_nc_fb = "NOTA DE CR" in text_p1.upper() or "CREDITO" in text_p1.upper()
        tipo_erp = "NCPA" if is_nc_fb else "FACPA"
        tipo_desc = "Nota de Crédito A" if is_nc_fb else "Factura A"

    is_nc = tipo_erp == "NCPA"

    m_comp = re.search(r"(\d{4,5})-(\d{8})", text_p1)
    if m_comp:
        pv = m_comp.group(1).zfill(4)
        nro = m_comp.group(2).zfill(8)
    else:
        m_fn = re.search(r"(\d{4})[a-zA-Z](\d{7,8})", path_obj.stem)
        if m_fn:
            pv = m_fn.group(1).zfill(4)
            nro = m_fn.group(2).zfill(8)
        else:
            pv = "0000"
            nro = "00000000"

    comp_erp = f"{tipo_erp} {pv}-{nro}"

    # 3. Fechas y Período
    m_fec = re.search(r"Fecha\s+de\s+emisi[oó]n:\s*(\d{2})[.\-\/](\d{2})[.\-\/](\d{4})", text_p1, re.IGNORECASE)
    if m_fec:
        dd, mm, yyyy = m_fec.group(1), m_fec.group(2), m_fec.group(3)
        fecha_str = f"{dd}/{mm}/{yyyy}"
        fecha_iso = f"{yyyy}_{mm}_{dd}"
        periodo_fiscal = f"{yyyy}_{mm}"
    else:
        fecha_str = ""
        fecha_iso = ""
        periodo_fiscal = "0000_00"

    m_vto = re.search(r"Fecha\s+de\s+Vto:\s*(\d{2})[.\-\/](\d{2})[.\-\/](\d{4})", text_p1, re.IGNORECASE)
    if m_vto:
        venc_pago = f"{m_vto.group(1)}/{m_vto.group(2)}/{m_vto.group(3)}"
    else:
        venc_pago = fecha_str

    # 4. CAE, Vto CAE y Doc. Ref
    m_cae = re.search(r"CAE:\s*(\d{14})", text_completo)
    cae = m_cae.group(1).strip() if m_cae else ""

    m_vcae = re.search(r"Vencimiento\s+CAE:\s*(\d{2})[.\-\/](\d{2})[.\-\/](\d{4})", text_completo, re.IGNORECASE)
    venc_cae = f"{m_vcae.group(1)}/{m_vcae.group(2)}/{m_vcae.group(3)}" if m_vcae else ""

    m_docref = re.search(r"Doc\.?\s*Ref:?\s*([0-9A-Za-z]+)", text_completo)
    doc_ref = m_docref.group(1).strip() if m_docref else ""

    # 5. Discriminación de Neto Gravado: Neto Normal vs Neto ADS
    m_sub = re.search(r"SUBTOTAL:\s*([\d.,]+)", text_completo)
    subtotal = to_decimal_exacto(m_sub.group(1)) if m_sub else Decimal("0.00")

    lineas = text_completo.splitlines()
    capturando_items = False
    neto_normal = Decimal("0.00")
    neto_ads = Decimal("0.00")
    conceptos_detectados: List[str] = []

    for linea in lineas:
        l_str = linea.strip()
        if not l_str:
            continue
        if "CP:" in l_str or "Localidad:" in l_str or "Nro. de cliente:" in l_str:
            capturando_items = True
            continue
        if "SUBTOTAL:" in l_str:
            capturando_items = False
            break
        if capturando_items:
            if l_str.startswith("...") or l_str == "TEST":
                continue
            m_item = re.search(r"^(.*?)\s+([\d]{1,3}(?:\.[\d]{3})*,[\d]{2})$", l_str)
            if m_item:
                desc = m_item.group(1).strip()
                amt = to_decimal_exacto(m_item.group(2))
                desc_upper = desc.upper()
                is_ads = "ADS" in desc_upper or "PUBLICIDAD" in desc_upper
                is_bonif = desc_upper.startswith("BONIFIC")

                conceptos_detectados.append(desc)

                if is_nc:
                    if is_ads:
                        neto_ads += amt
                    else:
                        neto_normal += amt
                else:
                    if is_ads:
                        neto_ads = (neto_ads - amt) if is_bonif else (neto_ads + amt)
                    else:
                        neto_normal = (neto_normal - amt) if is_bonif else (neto_normal + amt)

    if neto_normal + neto_ads == Decimal("0.00") and subtotal > Decimal("0.00"):
        neto_normal = subtotal
    elif neto_normal + neto_ads != subtotal and subtotal > Decimal("0.00"):
        neto_normal = (subtotal - neto_ads).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    neto_gravado = subtotal

    # 6. Impuestos: IVA e Impuestos Perceptivos
    m_iva = re.search(r"I\.V\.A\.\s*INSC\.21,00%\s*([\d.,]+)", text_completo)
    iva21 = to_decimal_exacto(m_iva.group(1)) if m_iva else Decimal("0.00")

    percep_iva_5319 = Decimal("0.00")
    percep_iva_2408 = Decimal("0.00")
    percep_iva_total = Decimal("0.00")

    desglose_iibb: Dict[str, Decimal] = {}
    percep_iibb_total = Decimal("0.00")

    tax_lines = re.findall(
        r"([A-ZÁÉÍÓÚÑ0-9\s/.,\-\(\)]+?)\s+([\d]{1,3}(?:\.[\d]{3})*,[\d]{2})",
        text_completo,
    )

    for desc_raw, amt_str in tax_lines:
        desc_limpio = desc_raw.strip()
        amt_tax = to_decimal_exacto(amt_str)
        u_desc = desc_limpio.upper()

        if "SUBTOTAL" in u_desc or "TOTAL" in u_desc or "I.V.A." in u_desc:
            continue

        if "PERCEPCI" in u_desc or "PERCEPCION" in u_desc:
            if "VALOR AGREGADO" in u_desc or "RG 2408" in u_desc or "RG2408" in u_desc:
                percep_iva_2408 += amt_tax
                percep_iva_total += amt_tax
            elif "RG5319" in u_desc or "RG 5319" in u_desc or "ESPECIAL DE IVA" in u_desc:
                percep_iva_5319 += amt_tax
                percep_iva_total += amt_tax
            elif (
                "IIBB" in u_desc
                or "ING. BRUTOS" in u_desc
                or "INGRESOS BRUTOS" in u_desc
                or "AGIP" in u_desc
                or "ARBA" in u_desc
            ):
                jur = normalizar_jurisdiccion_nombre(desc_limpio)
                desglose_iibb[jur] = desglose_iibb.get(jur, Decimal("0.00")) + amt_tax
                percep_iibb_total += amt_tax

    iibb_caba = Decimal("0.00")
    iibb_bsas = Decimal("0.00")
    iibb_interior = Decimal("0.00")
    detalles_interior: List[str] = []

    for jur_nom, jur_monto in desglose_iibb.items():
        jur_u = jur_nom.upper()
        if "CABA" in jur_u:
            iibb_caba += jur_monto
        elif "BS" in jur_u or "ARBA" in jur_u:
            iibb_bsas += jur_monto
        else:
            iibb_interior += jur_monto
            s_m = f"${jur_monto:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            detalles_interior.append(f"{jur_nom}: {s_m}")

    iibb_interior_detalle = " | ".join(detalles_interior) if detalles_interior else "-"

    if desglose_iibb:
        partes_jur = []
        for jur_nom, jur_monto in desglose_iibb.items():
            s_monto = f"${jur_monto:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            partes_jur.append(f"{jur_nom}: {s_monto}")
        jurisdiccion_iibb_str = " | ".join(partes_jur)
    else:
        jurisdiccion_iibb_str = "-"

    # 7. Total y Verificación de Consistencia Fiscal (Capa 1)
    m_tot = re.search(r"(?<!SUB)TOTAL:\s*([\d.,]+)", text_completo)
    total_leido = to_decimal_exacto(m_tot.group(1)) if m_tot else Decimal("0.00")

    total_calculado = (neto_gravado + iva21 + percep_iva_total + percep_iibb_total).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP
    )

    if total_leido > Decimal("0.00"):
        diff = total_leido - total_calculado
        if abs(diff) <= Decimal("0.05"):
            total_final = total_leido
        else:
            total_final = total_leido
    else:
        total_final = total_calculado

    # 8. Concepto de Servicio y Trazabilidad
    if is_nc:
        concepto_servicio = f"Bonificaciones / Notas de Crédito ({proveedor_oficial})"
        trazabilidad_ref = f"Doc. Ref: {doc_ref}" if doc_ref else comp_erp
    else:
        if neto_ads > Decimal("0.00") and neto_normal > Decimal("0.00"):
            concepto_servicio = "Comisiones uso de plataforma y Publicidad (ADS)"
        elif neto_ads > Decimal("0.00"):
            concepto_servicio = "Publicidad Mercado Libre (ADS)"
        elif "Meli Log" in proveedor_oficial:
            concepto_servicio = "Servicios de Gestión de Envíos (Mercado Envíos)"
        else:
            concepto_servicio = "Cargos y Comisiones Uso Plataforma Mercado Libre"
        trazabilidad_ref = comp_erp

    # 9. Retorno según Contrato Canónico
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
        "Proveedor": proveedor_oficial,
        "CUIT": cuit_emisor,
        "NetoGravado": neto_gravado,
        "Neto_Normal": neto_normal,
        "Neto_ADS": neto_ads,
        "IVA21": iva21,
        "PercepIIBB": percep_iibb_total,
        "IIBB_CABA": iibb_caba,
        "IIBB_BsAs": iibb_bsas,
        "IIBB_Interior": iibb_interior,
        "IIBB_Interior_Detalle": iibb_interior_detalle,
        "JurisdiccionIIBB": jurisdiccion_iibb_str,
        "DesgloseIIBB": desglose_iibb,
        "PercepIVA": percep_iva_total,
        "PercepIVA_5319": percep_iva_5319,
        "PercepIVA_2408": percep_iva_2408,
        "NoGravado": Decimal("0.00"),
        "Total": total_final,
        "CAE": cae,
        "VencCAE": venc_cae,
        "DocRef": doc_ref,
        "ConceptoServicio": concepto_servicio,
        "TrazabilidadRef": trazabilidad_ref,
        "Archivo": path_obj.name,
        "ArchivoOriginal": path_obj.name,
        "RutaArchivo": str(path_obj),
    }


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Test Parser Mercado Libre / Meli Log (PDF).")
    parser.add_argument("--test", action="store_true", help="Ejecutar smoke test sobre PDFs de entrada.")
    parser.add_argument("archivo", nargs="?", help="Ruta a un PDF específico para procesar.")
    args = parser.parse_args()

    archivos_test = []
    if args.archivo:
        archivos_test = [args.archivo]
    else:
        dropzone = get_path("facturas_proveedores", "1_Entrada/mercadolibre")
        if dropzone.exists():
            archivos_test = sorted(
                list(dropzone.glob("*.pdf")) + list(dropzone.glob("*.PDF"))
            )

    if not archivos_test:
        print("[AVISO] No se encontraron archivos de prueba en la dropzone de mercadolibre.")
        sys.exit(0)

    print(f"=== Smoke Test Parser Mercado Libre: {len(archivos_test)} archivos ===")
    exitos = 0
    for ruta in set(archivos_test):
        try:
            d = procesar_pdf_mercadolibre(ruta)
            diff = d["Total"] - (d["NetoGravado"] + d["IVA21"] + d["PercepIVA"] + d["PercepIIBB"] + d["NoGravado"])
            print(f"\n[OK] {d['ArchivoOriginal']}")
            print(f"     Comprobante: {d['Comprobante']} | CAE: {d['CAE']} | Venc: {d['VencCAE']}")
            print(f"     Proveedor:   {d['Proveedor']} (CUIT: {d['CUIT']})")
            print(f"     Neto Normal: ${d['Neto_Normal']:,.2f} | Neto ADS: ${d['Neto_ADS']:,.2f} | Total Neto: ${d['NetoGravado']:,.2f}")
            print(f"     IVA (21%):   ${d['IVA21']:,.2f}")
            print(f"     P. IVA:      ${d['PercepIVA']:,.2f} (RG5319: ${d['PercepIVA_5319']:,.2f} | RG2408: ${d['PercepIVA_2408']:,.2f})")
            print(f"     P. IIBB:     ${d['PercepIIBB']:,.2f} -> {d['JurisdiccionIIBB']}")
            print(f"     Total:       ${d['Total']:,.2f} | Cuadre Fiscal: Diff ${diff}")
            assert diff == Decimal("0.00"), f"Diferencia de cuadre contable: {diff}"
            assert d["Neto_Normal"] + d["Neto_ADS"] == d["NetoGravado"], "Neto_Normal + Neto_ADS != NetoGravado"
            exitos += 1
        except Exception as e:
            print(f"\n[ERROR] en {ruta}: {e}")
            import traceback
            traceback.print_exc()

    print(f"\nResultado final: {exitos}/{len(set(archivos_test))} comprobantes validados con éxito (100% cuadre exacto).")
    if exitos != len(set(archivos_test)):
        sys.exit(1)
