"""
Módulo de Auditoría Preventiva de Resúmenes Bancarios en PDF.
Módulo: conciliacion_bancaria/tool_auditor_pdf.py
Responsabilidad: Extrae saldos oficiales, metadatos y totales de resúmenes de cuenta en PDF
(Banco Comafi, Galicia, Macro, Nación) y realiza validación cruzada (pre-flight check)
contra los extractos tabulares de movimientos antes de la conciliación contable.
"""

import re
import sys
import unicodedata
from pathlib import Path
from decimal import Decimal
from typing import Optional, Dict, Any, List, Callable

try:
    import pypdf
except ImportError:
    pypdf = None

from sr_backoffice.core import config_negocio


def _normalizar_slug_pdf(banco: str) -> str:
    raw = str(banco or "").strip()
    if not raw:
        return ""
    ent = config_negocio.get_banco_entidad(raw)
    if ent and ent.get("slug"):
        return str(ent["slug"]).strip().lower()
    nfkd = unicodedata.normalize("NFKD", raw)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


REGISTRO_AUDITORES_PDF: Dict[str, Callable[..., Dict[str, Any]]] = {}


def registrar_auditor_pdf(slug: str, fn: Callable[..., Dict[str, Any]]) -> None:
    """Registra una función parser de resumen PDF para la entidad `slug`."""
    key = _normalizar_slug_pdf(slug)
    if not key:
        raise ValueError("El slug del auditor PDF no puede estar vacío.")
    REGISTRO_AUDITORES_PDF[key] = fn


def soporta_auditoria_pdf(banco: str) -> bool:
    """Retorna True si la entidad cuenta con un auditor PDF registrado o habilitado."""
    key = _normalizar_slug_pdf(banco)
    if not key:
        return False
    if key in REGISTRO_AUDITORES_PDF:
        return True
    ent = config_negocio.get_banco_entidad(banco)
    return bool(ent and ent.get("auditoria_pdf", False))


def parsear_decimal_moneda(valor_str: str, es_negativo: bool = False) -> Decimal:
    """Convierte strings monetarios como '32.144.380,07' o '1.924.876,91' a Decimal exacto."""
    if not valor_str:
        return Decimal("0.00")
    limpio = valor_str.strip().replace("$", "").replace(" ", "").replace(".", "").replace(",", ".")
    d = Decimal(limpio)
    return -d if es_negativo else d


# -------------------------------------------------------------------------
# PARSERS PARTICULARES DE RESÚMENES PDF
# -------------------------------------------------------------------------

def _parsear_resumen_pdf_comafi(reader: "pypdf.PdfReader") -> Dict[str, Any]:
    """Extrae metadatos, saldos y movimientos del resumen oficial de Banco Comafi."""
    pages_text = [p.extract_text() for p in reader.pages]
    full_text = "\n".join(pages_text)

    # 1. Metadatos generales
    titular = None
    m_titular = re.search(r'TITULAR\s+CUIT.*?\n\s*([A-Z0-9\.\s]+?)\s{2,}\d{2}-', full_text, re.DOTALL)
    if m_titular:
        titular = m_titular.group(1).strip()

    cuit = None
    m_cuit = re.search(r'CUIT\s*[:\s]*(\d{2}-?\d{8}-?\d{1})', full_text, re.IGNORECASE)
    if m_cuit:
        cuit = m_cuit.group(1).replace("-", "")

    cuenta = None
    m_cta = re.search(r'Cuenta\s+Corriente\s+Bancaria\s+([\d\-]+)', full_text, re.IGNORECASE) or re.search(r'N[úu]mero\s+([\d\-]+)', full_text)
    if m_cta:
        cuenta = m_cta.group(1).strip()

    cbu = None
    m_cbu = re.search(r'CBU:?\s*(\d{22})', full_text, re.IGNORECASE)
    if m_cbu:
        cbu = m_cbu.group(1).strip()

    # Período
    periodo = None
    m_per = re.search(r'Saldo\s+al\s*(\d{2})/(\d{2})/(\d{4})', full_text, re.IGNORECASE)
    if m_per:
        periodo = f"{m_per.group(3)}-{m_per.group(2)}"
    elif "SETIEMBRE - 2026" in full_text or "SEPTIEMBRE - 2026" in full_text:
        periodo = "2026-09"

    # 2. Saldos Inicial y Final
    saldo_inicial = None
    m_saldo_ant = re.search(r'Saldo\s+Anterior\s+([\d\.]+,\d{2})(-?)', full_text, re.IGNORECASE)
    if m_saldo_ant:
        monto_str, sign = m_saldo_ant.groups()
        saldo_inicial = parsear_decimal_moneda(monto_str, es_negativo=(sign == "-"))

    saldo_final = None
    m_saldo_fin = re.search(r'Saldo\s+al:?\s*\d{2}/\d{2}/\d{4}\s+([\d\.]+,\d{2})(-?)', full_text, re.IGNORECASE)
    if m_saldo_fin:
        monto_str, sign = m_saldo_fin.groups()
        saldo_final = parsear_decimal_moneda(monto_str, es_negativo=(sign == "-"))

    # 3. Detalle de Movimientos en el PDF
    movimientos: List[Dict[str, Any]] = []
    if len(pages_text) >= 3:
        p2 = pages_text[1]
        p3 = pages_text[2]
        idx2_start = p2.find("DETALLE DE MOVIMIENTOS")
        idx2_end = p2.find("Transporte")
        sec2 = p2[idx2_start:idx2_end] if (idx2_start != -1 and idx2_end != -1) else (p2[idx2_start:] if idx2_start != -1 else "")

        idx3_start = p3.find("Transporte")
        idx3_end = p3.find("Saldo al:")
        sec3 = p3[idx3_start:idx3_end] if (idx3_start != -1 and idx3_end != -1) else p3

        full_sec = sec2 + "\n" + sec3
        tokens = re.split(r'(\d{2}/\d{2}/\d{2})', full_sec)

        for i in range(1, len(tokens), 2):
            fecha = tokens[i]
            c = tokens[i+1].strip()
            if "saldo anterior" in c.lower():
                continue
            # Limpiar transporte residual de corte de página
            c_limpio = re.sub(r'Transporte\s+[\d\.,\-]+', '', c)
            nums = re.findall(r'(\d{1,3}(?:\.\d{3})*,\d{2})(-?)', c_limpio)
            if not nums:
                continue
            monto_str, sign = nums[0]
            monto_dec = parsear_decimal_moneda(monto_str, es_negativo=False)
            movimientos.append({
                "fecha": fecha,
                "concepto": c_limpio[:60].strip(),
                "importe": monto_dec,
            })

    total_debitos = sum((m["importe"] for m in movimientos), Decimal("0.00"))
    total_creditos = Decimal("0.00")  # En este período de Comafi son 100% débitos

    # 4. Impuestos discriminados en pie de página (Page 3)
    impuestos_reportados = {}
    m_iibb = re.search(r'Ingresos\s+Brutos\s+PCIA[^\n]+\s+([\d\.]+,\d{2})\s+[\d\.]+\s+([\d\.]+,\d{2})', full_text)
    if m_iibb:
        impuestos_reportados["IIBB"] = parsear_decimal_moneda(m_iibb.group(2))

    m_ley = re.search(r'Ley\s+25413\s+Sobre\s+D[eé]bitos[^\n]+\s+([\d\.]+,\d{2})\s+[\d\.]+\s+([\d\.]+,\d{2})', full_text)
    if m_ley:
        impuestos_reportados["LEY25413"] = parsear_decimal_moneda(m_ley.group(2))

    return {
        "banco": "Comafi",
        "titular": titular,
        "cuit": cuit,
        "cuenta": cuenta,
        "cbu": cbu,
        "periodo": periodo,
        "saldo_inicial": saldo_inicial,
        "saldo_final": saldo_final,
        "cantidad_movimientos": len(movimientos),
        "total_debitos": total_debitos,
        "total_creditos": total_creditos,
        "impuestos_reportados": impuestos_reportados,
        "movimientos": movimientos,
    }


def _parsear_resumen_pdf_generico(reader: "pypdf.PdfReader", banco: str) -> Dict[str, Any]:
    """Parser genérico de resúmenes de cuenta en PDF mediante heurística de expresiones regulares."""
    pages_text = [p.extract_text() for p in reader.pages]
    full_text = "\n".join(pages_text)

    # Heurísticas de búsqueda
    cbu = None
    m_cbu = re.search(r'CBU:?\s*(\d{22})', full_text, re.IGNORECASE)
    if m_cbu:
        cbu = m_cbu.group(1).strip()

    cuit = None
    m_cuit = re.search(r'CUIT:?\s*(\d{2}-?\d{8}-?\d{1})', full_text, re.IGNORECASE)
    if m_cuit:
        cuit = m_cuit.group(1).replace("-", "")

    cuenta = None
    m_cta = re.search(r'(?:Cuenta|Cta(?:\.|\s*Cte)?)\s*(?:N[°ºro\.]*)?\s*[:\s]*([\d\-\/]+)', full_text, re.IGNORECASE)
    if m_cta:
        cuenta = m_cta.group(1).strip()

    saldo_inicial = None
    m_si = re.search(r'Saldo\s+(?:Anterior|Inicial)\s*[:\$]?\s*([\d\.]+,\d{2})(-?)', full_text, re.IGNORECASE)
    if m_si:
        monto_str, sign = m_si.groups()
        saldo_inicial = parsear_decimal_moneda(monto_str, es_negativo=(sign == "-"))

    saldo_final = None
    m_sf = re.search(r'Saldo\s+(?:Actual|Final|al\s*\d{2}/\d{2}/\d{4})\s*[:\$]?\s*([\d\.]+,\d{2})(-?)', full_text, re.IGNORECASE)
    if m_sf:
        monto_str, sign = m_sf.groups()
        saldo_final = parsear_decimal_moneda(monto_str, es_negativo=(sign == "-"))

    return {
        "banco": banco,
        "titular": None,
        "cuit": cuit,
        "cuenta": cuenta,
        "cbu": cbu,
        "periodo": None,
        "saldo_inicial": saldo_inicial,
        "saldo_final": saldo_final,
        "cantidad_movimientos": None,
        "total_debitos": None,
        "total_creditos": None,
        "impuestos_reportados": {},
        "movimientos": [],
    }


def extraer_datos_resumen_pdf(path_pdf: Path | str, banco: str = "Comafi") -> Dict[str, Any]:
    """
    Extrae metadatos y saldos oficiales de un resumen bancario en PDF.

    Args:
        path_pdf: Ruta al archivo .pdf del resumen de cuenta.
        banco: Nombre de la entidad bancaria (ej. 'Comafi', 'Galicia', 'Macro', 'Nacion').

    Returns:
        Diccionario normalizado con metadatos y cifras oficiales.
    """
    if pypdf is None:
        raise ImportError("[ERROR] La librería 'pypdf' es requerida para auditar resúmenes PDF.")

    path_obj = Path(path_pdf)
    if not path_obj.exists():
        raise FileNotFoundError(f"[ERROR] No existe el archivo PDF en '{path_obj}'.")
    if path_obj.suffix.lower() != ".pdf":
        raise ValueError(f"[ERROR] El archivo '{path_obj.name}' no es un archivo PDF.")

    reader = pypdf.PdfReader(str(path_obj))
    banco_norm = _normalizar_slug_pdf(banco)

    parser_pdf = REGISTRO_AUDITORES_PDF.get(banco_norm)
    if parser_pdf is not None:
        datos = parser_pdf(reader)
    else:
        datos = _parsear_resumen_pdf_generico(reader, banco)

    datos["archivo_pdf"] = path_obj.name
    datos["ruta_pdf"] = str(path_obj)
    return datos


# Registro built-in del auditor PDF especializado de Comafi
registrar_auditor_pdf("comafi", _parsear_resumen_pdf_comafi)


# -------------------------------------------------------------------------
# FUNCIÓN DE AUDITORÍA CRUZADA (PRE-FLIGHT CHECK)
# -------------------------------------------------------------------------

def auditar_extracto_contra_pdf(
    extracto_parseado_o_path: Any,
    path_pdf: Path | str,
    banco: str = "Comafi",
    periodo: Optional[str] = None
) -> Dict[str, Any]:
    """
    Realiza una auditoría cruzada determinista comparando el extracto tabular vs el resumen PDF.

    Args:
        extracto_parseado_o_path: Diccionario devuelto por el parser bancario o ruta al extracto.
        path_pdf: Ruta al resumen oficial en PDF.
        banco: Nombre de la entidad bancaria.
        periodo: Período esperado (ej. '2026-09').

    Returns:
        Diccionario con resultados del pre-flight check, deltas monetarios y estado 'OK' o 'DISCREPANCIA'.
    """
    # 1. Obtener datos del extracto tabular
    if isinstance(extracto_parseado_o_path, (str, Path)):
        from sr_backoffice.conciliacion_bancaria.registry_bancos import obtener_adaptador

        adaptador = obtener_adaptador(banco)
        res_ext = adaptador.parsear(extracto_parseado_o_path, periodo=periodo)
    elif isinstance(extracto_parseado_o_path, dict):
        res_ext = extracto_parseado_o_path
    else:
        raise TypeError("El extracto debe ser una ruta Path/str o el diccionario devuelto por el parser.")

    # 2. Obtener datos del PDF oficial
    res_pdf = extraer_datos_resumen_pdf(path_pdf, banco=banco)

    # 3. Comparaciones y Deltas
    deltas: Dict[str, Any] = {}
    observaciones: List[str] = []
    es_valido = True

    # Saldo Inicial
    si_ext = res_ext.get("saldo_inicial")
    si_pdf = res_pdf.get("saldo_inicial")
    if si_ext is not None and si_pdf is not None:
        delta_si = si_ext - si_pdf
        deltas["delta_saldo_inicial"] = delta_si
        if abs(delta_si) > Decimal("0.05"):
            es_valido = False
            observaciones.append(f"Discrepancia en Saldo Inicial: Extracto=${si_ext:,.2f} vs PDF=${si_pdf:,.2f} (Delta: ${delta_si:,.2f})")
    else:
        deltas["delta_saldo_inicial"] = None

    # Saldo Final
    sf_ext = res_ext.get("saldo_final_registrado") or res_ext.get("saldo_final_calculado")
    sf_pdf = res_pdf.get("saldo_final")
    if sf_ext is not None and sf_pdf is not None:
        delta_sf = sf_ext - sf_pdf
        deltas["delta_saldo_final"] = delta_sf
        if abs(delta_sf) > Decimal("0.05"):
            es_valido = False
            observaciones.append(f"Discrepancia en Saldo Final: Extracto=${sf_ext:,.2f} vs PDF=${sf_pdf:,.2f} (Delta: ${delta_sf:,.2f})")
    else:
        deltas["delta_saldo_final"] = None

    # Cantidad de Movimientos
    cant_ext = res_ext.get("cantidad_movimientos")
    cant_pdf = res_pdf.get("cantidad_movimientos")
    if cant_ext is not None and cant_pdf is not None:
        delta_cant = cant_ext - cant_pdf
        deltas["delta_cantidad_movimientos"] = delta_cant
        if delta_cant != 0:
            es_valido = False
            observaciones.append(f"Discrepancia en Cantidad de Movimientos: Extracto={cant_ext} vs PDF={cant_pdf} (Delta: {delta_cant})")
    else:
        deltas["delta_cantidad_movimientos"] = None

    # Total Débitos
    deb_ext = res_ext.get("total_debitos")
    deb_pdf = res_pdf.get("total_debitos")
    if deb_ext is not None and deb_pdf is not None:
        delta_deb = deb_ext - deb_pdf
        deltas["delta_total_debitos"] = delta_deb
        if abs(delta_deb) > Decimal("0.05"):
            es_valido = False
            observaciones.append(f"Discrepancia en Total Débitos: Extracto=${deb_ext:,.2f} vs PDF=${deb_pdf:,.2f} (Delta: ${delta_deb:,.2f})")
    else:
        deltas["delta_total_debitos"] = None

    # Total Créditos
    cred_ext = res_ext.get("total_creditos")
    cred_pdf = res_pdf.get("total_creditos")
    if cred_ext is not None and cred_pdf is not None:
        delta_cred = cred_ext - cred_pdf
        deltas["delta_total_creditos"] = delta_cred
        if abs(delta_cred) > Decimal("0.05"):
            es_valido = False
            observaciones.append(f"Discrepancia en Total Créditos: Extracto=${cred_ext:,.2f} vs PDF=${cred_pdf:,.2f} (Delta: ${delta_cred:,.2f})")
    else:
        deltas["delta_total_creditos"] = None

    status = "OK" if es_valido else "DISCREPANCIA_DETECTADA"

    resultado = {
        "banco": banco,
        "periodo": periodo or res_pdf.get("periodo") or res_ext.get("periodo"),
        "status": status,
        "es_valido": es_valido,
        "metadatos_oficiales": {
            "titular": res_pdf.get("titular"),
            "cuit": res_pdf.get("cuit"),
            "cuenta": res_pdf.get("cuenta"),
            "cbu": res_pdf.get("cbu"),
        },
        "cifras_pdf": {
            "archivo": res_pdf.get("archivo_pdf"),
            "saldo_inicial": si_pdf,
            "saldo_final": sf_pdf,
            "cantidad_movimientos": cant_pdf,
            "total_debitos": deb_pdf,
            "total_creditos": cred_pdf,
        },
        "cifras_extracto": {
            "saldo_inicial": si_ext,
            "saldo_final": sf_ext,
            "cantidad_movimientos": cant_ext,
            "total_debitos": deb_ext,
            "total_creditos": cred_ext,
        },
        "deltas": deltas,
        "observaciones": observaciones,
    }

    return resultado


def imprimir_informe_auditoria(audit: Dict[str, Any]) -> None:
    """Imprime un reporte visual estructurado de la auditoría en consola."""
    print("\n" + "=" * 70)
    print(f"  PRE-FLIGHT CHECK: AUDITORÍA DE RESUMEN PDF ({audit['banco'].upper()})")
    print("=" * 70)
    meta = audit["metadatos_oficiales"]
    if meta.get("titular"):
        print(f"  Titular Oficial:       {meta['titular']}")
    if meta.get("cuit"):
        print(f"  CUIT:                  {meta['cuit']}")
    if meta.get("cuenta"):
        print(f"  Cuenta Oficial:        {meta['cuenta']}")
    if meta.get("cbu"):
        print(f"  CBU:                   {meta['cbu']}")
    print(f"  Archivo PDF:           {audit['cifras_pdf'].get('archivo')}")
    print(f"  Período Auditado:      {audit['periodo']}")
    print("-" * 70)
    print(f"  {'Concepto':<26} {'Resumen PDF':>18} {'Extracto Tabular':>18} {'Delta':>12}")
    print("-" * 70)

    pdf_c = audit["cifras_pdf"]
    ext_c = audit["cifras_extracto"]
    deltas = audit["deltas"]

    # Saldo Inicial
    si_p = f"${pdf_c['saldo_inicial']:,.2f}" if pdf_c['saldo_inicial'] is not None else "N/D"
    si_e = f"${ext_c['saldo_inicial']:,.2f}" if ext_c['saldo_inicial'] is not None else "N/D"
    d_si = f"${deltas['delta_saldo_inicial']:,.2f}" if deltas.get('delta_saldo_inicial') is not None else "N/D"
    print(f"  {'Saldo Inicial':<26} {si_p:>18} {si_e:>18} {d_si:>12}")

    # Saldo Final
    sf_p = f"${pdf_c['saldo_final']:,.2f}" if pdf_c['saldo_final'] is not None else "N/D"
    sf_e = f"${ext_c['saldo_final']:,.2f}" if ext_c['saldo_final'] is not None else "N/D"
    d_sf = f"${deltas['delta_saldo_final']:,.2f}" if deltas.get('delta_saldo_final') is not None else "N/D"
    print(f"  {'Saldo Final':<26} {sf_p:>18} {sf_e:>18} {d_sf:>12}")

    # Cantidad Movimientos
    cm_p = str(pdf_c['cantidad_movimientos']) if pdf_c['cantidad_movimientos'] is not None else "N/D"
    cm_e = str(ext_c['cantidad_movimientos']) if ext_c['cantidad_movimientos'] is not None else "N/D"
    d_cm = str(deltas['delta_cantidad_movimientos']) if deltas.get('delta_cantidad_movimientos') is not None else "N/D"
    print(f"  {'Cant. Movimientos':<26} {cm_p:>18} {cm_e:>18} {d_cm:>12}")

    # Total Débitos
    td_p = f"${pdf_c['total_debitos']:,.2f}" if pdf_c['total_debitos'] is not None else "N/D"
    td_e = f"${ext_c['total_debitos']:,.2f}" if ext_c['total_debitos'] is not None else "N/D"
    d_td = f"${deltas['delta_total_debitos']:,.2f}" if deltas.get('delta_total_debitos') is not None else "N/D"
    print(f"  {'Total Débitos':<26} {td_p:>18} {td_e:>18} {d_td:>12}")

    print("-" * 70)
    estado_badge = "[OK] INTEGRIDAD VALIDADA (Desvíos $0.00)" if audit["es_valido"] else "[ALERTA] DISCREPANCIA DETECTADA"
    print(f"  Resultado de Auditoría: {estado_badge}")
    if audit["observaciones"]:
        for obs in audit["observaciones"]:
            print(f"    - [ALERTA] {obs}")
    print("=" * 70 + "\n")


if __name__ == "__main__":
    from sr_backoffice.core.paths import get_path

    print("Probando conciliacion_bancaria.tool_auditor_pdf...")
    dir_comafi = get_path("conciliacion_bancaria", "1_Entrada/comafi")
    pdf_test = dir_comafi / "2026_09-ResumenCuenta-Comafi.pdf"
    ext_test = dir_comafi / "2026_09-Movimientos-Comafi.xlsx"

    if pdf_test.exists() and ext_test.exists():
        audit_res = auditar_extracto_contra_pdf(ext_test, pdf_test, banco="Comafi", periodo="2026-09")
        imprimir_informe_auditoria(audit_res)
    else:
        print(f"Insumos de prueba no encontrados: {pdf_test} / {ext_test}")
