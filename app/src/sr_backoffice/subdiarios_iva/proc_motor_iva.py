"""
subdiarios_iva/proc_motor_iva.py
Motor Contable Único de Conciliación de Subdiarios IVA (ARCA vs ERP) para Compras y Ventas.

Invariantes de dominio:
- 100% aritmética monetaria en `Decimal` (`ROUND_HALF_UP` al centavo vía `core.decimal_utils`).
- Cruce jerárquico en 3 niveles por `CUIT/DNI`:
  - Nivel 1: `CUIT + Familia/Tipo + PV + Nro` (nunca cruza Factura con Nota de Crédito).
  - Nivel 2: `CUIT + PV + Nro` con distinto tipo/familia -> `[ALERTA TIPO]`.
  - Nivel 3: `CUIT + Total ± tolerancia` con distinto PV/Nro -> `[NRO DISTINTO]`.
- Regla de fechas:
  - Mismo mes, distinto día -> `EXACTO` sin alerta.
  - Distinto mes (tanto en mensual como en cruce inter-período de rango) -> matcheado con
    `[ALERTA MES] ARCA MM/AAAA vs ERP MM/AAAA`.
- Regla de moneda extranjera (USD / no ARS):
  - ARCA es fuente de verdad (convertido por `Tipo Cambio` en `in_insumos`).
  - Si el ERP difiere > tolerancia -> `[ALERTA USD]`.
- Validación separada de Total, Neto, IVA y Percepciones/Otros Tributos:
  - `[DIF. PERCEPCIONES]` / `[DIF. IVA]` / `[DIF. NETO]` / `[DIF. TOTAL]`.
"""

from __future__ import annotations

from copy import deepcopy
from datetime import date
from decimal import Decimal
from typing import Any, Dict, List, Literal, Optional, Sequence, Tuple

from sr_backoffice.core.decimal_utils import parse_decimal, redondear_moneda

TipoLibro = Literal["compras", "ventas"]

TOLERANCIA_DEFAULT = Decimal("0.10")
CERO = Decimal("0.00")


def _dec(val: Any) -> Decimal:
    return redondear_moneda(parse_decimal(val, default=CERO))


def _formatear_mm_aaaa(periodo: str) -> str:
    """Convierte `'2026-05'` o `'2026_05'` a `'05/2026'`."""
    s = str(periodo or "").strip()
    if len(s) == 7 and s[4] in ("-", "_"):
        return f"{s[5:7]}/{s[0:4]}"
    return s


def _tipo_compatible(a: Dict[str, Any], p: Dict[str, Any]) -> bool:
    """Verifica compatibilidad de familia/tipo evitando cruzar Factura con Nota de Crédito."""
    fam_a = str(a.get("familia") or "OTRO")
    fam_p = str(p.get("familia") or "OTRO")
    if fam_a != "OTRO" and fam_p != "OTRO":
        return fam_a == fam_p
    return str(a.get("tipo_canonico") or "") == str(p.get("tipo_canonico") or "")


def _dias_diferencia(a: Dict[str, Any], p: Dict[str, Any]) -> int:
    da = a.get("fecha_date")
    dp = p.get("fecha_date")
    if isinstance(da, date) and isinstance(dp, date):
        return abs((da - dp).days)
    return 9999


def _formatear_comp_arca(a: Dict[str, Any]) -> str:
    pv = int(a.get("pv", 0))
    num = int(a.get("num", 0))
    tipo = str(a.get("tipo_raw") or a.get("tipo_canonico") or "").strip()
    return f"{tipo} {pv:05d}-{num:08d}".strip()


def _evaluar_par(
    a: Dict[str, Any],
    p: Dict[str, Any],
    nivel: int,
    tolerancia: Decimal,
    erp_nombre: str = "ERP",
    periodo_origen_arca: Optional[str] = None,
    periodo_origen_erp: Optional[str] = None,
) -> Dict[str, Any]:
    """Construye el registro conciliado y clasifica alertas y diferencias de montos."""
    tol = _dec(tolerancia)

    neto_a = _dec(a.get("neto"))
    neto_e = _dec(p.get("neto"))
    no_grav_a = _dec(a.get("no_grav")) + _dec(a.get("exento"))
    no_grav_e = _dec(p.get("no_grav")) + _dec(p.get("exento"))
    iva_a = _dec(a.get("iva"))
    iva_e = _dec(p.get("iva"))
    otros_a = _dec(a.get("otros_tributos"))
    percep_e = _dec(p.get("percepciones_total", p.get("percepciones", CERO)))
    total_a = _dec(a.get("total"))
    total_e = _dec(p.get("total"))

    diff_neto = redondear_moneda(abs(neto_a) - abs(neto_e))
    diff_no_grav = redondear_moneda(abs(no_grav_a) - abs(no_grav_e))
    diff_iva = redondear_moneda(abs(iva_a) - abs(iva_e))
    diff_otros = redondear_moneda(abs(otros_a) - abs(percep_e))
    diff_total = redondear_moneda(abs(total_a) - abs(total_e))

    alertas_tags: List[str] = []
    dif_tags: List[str] = []

    # 1. Alerta de nivel de cruce
    if nivel == 2:
        alertas_tags.append(
            f"[ALERTA TIPO] ARCA {a.get('tipo_canonico')} vs {erp_nombre} {p.get('tipo_canonico')}"
        )
    elif nivel == 3:
        alertas_tags.append(
            f"[NRO DISTINTO] ARCA {int(a.get('pv', 0)):05d}-{int(a.get('num', 0)):08d} "
            f"vs {erp_nombre} {int(p.get('pv', 0)):05d}-{int(p.get('num', 0)):08d}"
        )

    # 2. Regla de fechas (D4): mismo mes distinto día = sin alerta; distinto mes = [ALERTA MES]
    per_f_a = str(a.get("periodo_fecha") or "")
    per_f_e = str(p.get("periodo_fecha") or "")
    es_interperiodo = False
    if per_f_a and per_f_e and per_f_a != per_f_e:
        es_interperiodo = True
        alertas_tags.append(
            f"[ALERTA MES] ARCA {_formatear_mm_aaaa(per_f_a)} vs {erp_nombre} {_formatear_mm_aaaa(per_f_e)}"
        )
    elif periodo_origen_arca and periodo_origen_erp and periodo_origen_arca != periodo_origen_erp:
        es_interperiodo = True
        alertas_tags.append(
            f"[ALERTA MES] ARCA {_formatear_mm_aaaa(periodo_origen_arca)} vs "
            f"{erp_nombre} {_formatear_mm_aaaa(periodo_origen_erp)}"
        )

    # 3. Validación separada de importes y percepciones (D5)
    hay_dif_total = abs(diff_total) > tol
    hay_dif_iva = abs(diff_iva) > tol
    hay_dif_neto = abs(diff_neto) > tol
    hay_dif_otros = abs(diff_otros) > tol

    # 4. Regla moneda extranjera (D4): ARCA es fuente de verdad
    es_usd = bool(a.get("es_moneda_extranjera"))
    if es_usd and (hay_dif_total or hay_dif_iva or hay_dif_neto):
        tc_str = f"{parse_decimal(a.get('tipo_cambio', Decimal('1'))):.4f}".rstrip("0").rstrip(".")
        mon = str(a.get("moneda") or "USD")
        alertas_tags.append(f"[ALERTA USD] TC ARCA {tc_str} ({mon}) Dif. ${abs(diff_total):,.2f}")

    if hay_dif_otros:
        dif_tags.append(f"[DIF. PERCEPCIONES] (${diff_otros:+,.2f})")
    if hay_dif_iva:
        dif_tags.append(f"[DIF. IVA] (${diff_iva:+,.2f})")
    if hay_dif_neto:
        dif_tags.append(f"[DIF. NETO] (${diff_neto:+,.2f})")
    if hay_dif_total:
        dif_tags.append(f"[DIF. TOTAL] (${diff_total:+,.2f})")

    if alertas_tags:
        categoria = "ALERTA"
    elif dif_tags:
        categoria = "DIF_MONTOS"
    else:
        categoria = "EXACTO"

    diagnostico = " | ".join(alertas_tags + dif_tags) if (alertas_tags or dif_tags) else "OK"

    contraparte_arca = str(a.get("contraparte") or a.get("prov") or a.get("cliente") or "")
    contraparte_erp = str(p.get("contraparte") or p.get("prov") or p.get("cliente") or "")
    metodo_map = {
        1: "Nivel 1 (Tipo + PV + Nro)",
        2: "Nivel 2 (PV + Nro / Distinto Tipo)",
        3: "Nivel 3 (CUIT + Total / Nro Distinto)",
    }

    return {
        "categoria": categoria,
        "nivel_match": nivel,
        "metodo": metodo_map.get(nivel, "Nivel 1"),
        "diagnostico": diagnostico,
        "alertas_tags": alertas_tags,
        "dif_tags": dif_tags,
        "es_interperiodo": es_interperiodo,
        "es_moneda_extranjera": es_usd,
        "moneda": str(a.get("moneda") or "$"),
        "tipo_cambio": parse_decimal(a.get("tipo_cambio", Decimal("1"))),
        "periodo_arca": periodo_origen_arca or per_f_a.replace("-", "_"),
        "periodo_erp": periodo_origen_erp or per_f_e.replace("-", "_"),
        "cuit": str(a.get("cuit") or p.get("cuit") or ""),
        "contraparte": contraparte_erp or contraparte_arca,
        "prov_arca": contraparte_arca,
        "prov_erp": contraparte_erp,
        "cliente_arca": contraparte_arca,
        "cliente_erp": contraparte_erp,
        "tipo_arca": str(a.get("tipo_raw") or ""),
        "tipo_erp": str(p.get("pfx_raw") or ""),
        "comp_arca": _formatear_comp_arca(a),
        "comp_formateado": _formatear_comp_arca(a),
        "pv_num_arca": f"{int(a.get('pv', 0)):05d}-{int(a.get('num', 0)):08d}",
        "comp_erp": str(p.get("comp_raw") or ""),
        "fecha_arca": str(a.get("fecha") or ""),
        "fecha_erp": str(p.get("fecha") or ""),
        "neto_arca": neto_a,
        "neto_erp": neto_e,
        "diff_neto": diff_neto,
        "no_grav_arca": no_grav_a,
        "no_grav_erp": no_grav_e,
        "diff_no_grav": diff_no_grav,
        "iva_arca": iva_a,
        "iva_erp": iva_e,
        "diff_iva": diff_iva,
        "otros_tributos_arca": otros_a,
        "percepciones_erp": percep_e,
        "diff_otros": diff_otros,
        "total_arca": total_a,
        "total_erp": total_e,
        "diff_total": diff_total,
        "fila_arca": int(a.get("row_excel", 0)),
        "fila_erp": int(p.get("row_excel", 0)),
    }


def _fila_solo_arca(a: Dict[str, Any], erp_nombre: str = "ERP") -> Dict[str, Any]:
    contraparte = str(a.get("contraparte") or a.get("prov") or a.get("cliente") or "")
    neto_a = _dec(a.get("neto"))
    iva_a = _dec(a.get("iva"))
    otros_a = _dec(a.get("otros_tributos"))
    total_a = _dec(a.get("total"))
    return {
        "categoria": "SOLO_ARCA",
        "diagnostico": f"[SOLO ARCA] Falta cargar en {erp_nombre}",
        "cuit": str(a.get("cuit") or ""),
        "contraparte": contraparte,
        "comp_arca": _formatear_comp_arca(a),
        "comp_erp": "",
        "fecha_arca": str(a.get("fecha") or ""),
        "fecha_erp": "",
        "neto_arca": neto_a,
        "neto_erp": CERO,
        "iva_arca": iva_a,
        "iva_erp": CERO,
        "otros_tributos_arca": otros_a,
        "percepciones_erp": CERO,
        "total_arca": total_a,
        "total_erp": CERO,
        "diff_total": abs(total_a),
        "fila_arca": int(a.get("row_excel", 0)),
        "fila_erp": "",
        "periodo_arca": str(a.get("periodo_origen") or a.get("periodo_fecha") or "").replace("-", "_"),
        "periodo_erp": "",
    }


def _fila_solo_erp(p: Dict[str, Any], erp_nombre: str = "ERP") -> Dict[str, Any]:
    contraparte = str(p.get("contraparte") or p.get("prov") or p.get("cliente") or "")
    neto_e = _dec(p.get("neto"))
    iva_e = _dec(p.get("iva"))
    percep_e = _dec(p.get("percepciones_total", p.get("percepciones", CERO)))
    total_e = _dec(p.get("total"))
    pfx = str(p.get("pfx_raw") or "")
    comp_raw = str(p.get("comp_raw") or "")
    pv = int(p.get("pv", 0))
    if pv == 0 or "INT" in pfx or "PRESU" in pfx:
        diag = f"[SOLO {erp_nombre}] Comprobante interno / PV 00000"
    elif "RCTAB" in comp_raw:
        diag = f"[SOLO {erp_nombre}] Resumen bancario sin ARCA"
    elif "FPE" in comp_raw:
        diag = f"[SOLO {erp_nombre}] Factura exterior (FPE)"
    else:
        diag = f"[SOLO {erp_nombre}] Sin comprobante en ARCA"
    return {
        "categoria": "SOLO_ERP",
        "diagnostico": diag,
        "cuit": str(p.get("cuit") or ""),
        "contraparte": contraparte,
        "comp_arca": "",
        "comp_erp": comp_raw,
        "fecha_arca": "",
        "fecha_erp": str(p.get("fecha") or ""),
        "neto_arca": CERO,
        "neto_erp": neto_e,
        "iva_arca": CERO,
        "iva_erp": iva_e,
        "otros_tributos_arca": CERO,
        "percepciones_erp": percep_e,
        "total_arca": CERO,
        "total_erp": total_e,
        "diff_total": -abs(total_e),
        "fila_arca": "",
        "fila_erp": int(p.get("row_excel", 0)),
        "periodo_arca": "",
        "periodo_erp": str(p.get("periodo_origen") or p.get("periodo_fecha") or "").replace("-", "_"),
    }


def _calcular_resumen(
    exactos: List[Dict[str, Any]],
    alertas: List[Dict[str, Any]],
    dif_montos: List[Dict[str, Any]],
    solo_arca: List[Dict[str, Any]],
    solo_erp: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Calcula KPIs y totales en `Decimal` exacto por categoría y totales generales."""

    def _sum_pairs(lista: List[Dict[str, Any]]) -> Dict[str, Any]:
        neto_a = sum((abs(_dec(x["neto_arca"])) for x in lista), CERO)
        neto_e = sum((abs(_dec(x["neto_erp"])) for x in lista), CERO)
        iva_a = sum((abs(_dec(x["iva_arca"])) for x in lista), CERO)
        iva_e = sum((abs(_dec(x["iva_erp"])) for x in lista), CERO)
        otros_a = sum((abs(_dec(x["otros_tributos_arca"])) for x in lista), CERO)
        percep_e = sum((abs(_dec(x["percepciones_erp"])) for x in lista), CERO)
        tot_a = sum((abs(_dec(x["total_arca"])) for x in lista), CERO)
        tot_e = sum((abs(_dec(x["total_erp"])) for x in lista), CERO)
        return {
            "cantidad": len(lista),
            "neto_arca": neto_a,
            "neto_erp": neto_e,
            "iva_arca": iva_a,
            "iva_erp": iva_e,
            "otros_arca": otros_a,
            "percep_erp": percep_e,
            "total_arca": tot_a,
            "total_erp": tot_e,
            "diferencia": redondear_moneda(tot_a - tot_e),
        }

    def _sum_solo_arca(lista: List[Dict[str, Any]]) -> Dict[str, Any]:
        neto_a = sum((abs(_dec(x.get("neto"))) for x in lista), CERO)
        iva_a = sum((abs(_dec(x.get("iva"))) for x in lista), CERO)
        otros_a = sum((abs(_dec(x.get("otros_tributos"))) for x in lista), CERO)
        tot_a = sum((abs(_dec(x.get("total"))) for x in lista), CERO)
        return {
            "cantidad": len(lista),
            "neto_arca": neto_a,
            "neto_erp": CERO,
            "iva_arca": iva_a,
            "iva_erp": CERO,
            "otros_arca": otros_a,
            "percep_erp": CERO,
            "total_arca": tot_a,
            "total_erp": CERO,
            "diferencia": tot_a,
        }

    def _sum_solo_erp(lista: List[Dict[str, Any]]) -> Dict[str, Any]:
        neto_e = sum((abs(_dec(x.get("neto"))) for x in lista), CERO)
        iva_e = sum((abs(_dec(x.get("iva"))) for x in lista), CERO)
        percep_e = sum((abs(_dec(x.get("percepciones_total", x.get("percepciones", CERO)))) for x in lista), CERO)
        tot_e = sum((abs(_dec(x.get("total"))) for x in lista), CERO)
        return {
            "cantidad": len(lista),
            "neto_arca": CERO,
            "neto_erp": neto_e,
            "iva_arca": CERO,
            "iva_erp": iva_e,
            "otros_arca": CERO,
            "percep_erp": percep_e,
            "total_arca": CERO,
            "total_erp": tot_e,
            "diferencia": -tot_e,
        }

    cats = {
        "EXACTO": _sum_pairs(exactos),
        "ALERTA": _sum_pairs(alertas),
        "DIF_MONTOS": _sum_pairs(dif_montos),
        "SOLO_ARCA": _sum_solo_arca(solo_arca),
        "SOLO_ERP": _sum_solo_erp(solo_erp),
    }

    tot_neto_a = sum((c["neto_arca"] for c in cats.values()), CERO)
    tot_neto_e = sum((c["neto_erp"] for c in cats.values()), CERO)
    tot_iva_a = sum((c["iva_arca"] for c in cats.values()), CERO)
    tot_iva_e = sum((c["iva_erp"] for c in cats.values()), CERO)
    tot_otros_a = sum((c["otros_arca"] for c in cats.values()), CERO)
    tot_percep_e = sum((c["percep_erp"] for c in cats.values()), CERO)
    tot_a = sum((c["total_arca"] for c in cats.values()), CERO)
    tot_e = sum((c["total_erp"] for c in cats.values()), CERO)

    return {
        "categorias": cats,
        "cant_arca": len(exactos) + len(alertas) + len(dif_montos) + len(solo_arca),
        "cant_erp": len(exactos) + len(alertas) + len(dif_montos) + len(solo_erp),
        "cant_exactos": len(exactos),
        "cant_alertas": len(alertas),
        "cant_dif_montos": len(dif_montos),
        "cant_solo_arca": len(solo_arca),
        "cant_solo_erp": len(solo_erp),
        "cant_revisar": len(alertas) + len(dif_montos) + len(solo_arca) + len(solo_erp),
        "neto_arca": tot_neto_a,
        "neto_erp": tot_neto_e,
        "dif_neto": redondear_moneda(tot_neto_a - tot_neto_e),
        "iva_arca": tot_iva_a,
        "iva_erp": tot_iva_e,
        "dif_iva": redondear_moneda(tot_iva_a - tot_iva_e),
        "otros_arca": tot_otros_a,
        "percep_erp": tot_percep_e,
        "dif_otros": redondear_moneda(tot_otros_a - tot_percep_e),
        "total_arca": tot_a,
        "total_erp": tot_e,
        "diferencia_total": redondear_moneda(tot_a - tot_e),
    }


def _correr_3_niveles(
    arca_items: List[Dict[str, Any]],
    erp_items: List[Dict[str, Any]],
    tolerancia: Decimal,
    erp_nombre: str,
    exigir_distinto_periodo: bool = False,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Ejecuta el cruce jerárquico en 3 niveles sobre las listas recibidas (en sitio,
    marcando `matched=True`). Retorna `(exactos, alertas, dif_montos)`.
    """
    tol = _dec(tolerancia)

    arca_by_cuit: Dict[str, List[Dict[str, Any]]] = {}
    for a in arca_items:
        arca_by_cuit.setdefault(str(a.get("cuit") or ""), []).append(a)

    erp_by_cuit: Dict[str, List[Dict[str, Any]]] = {}
    for p in erp_items:
        erp_by_cuit.setdefault(str(p.get("cuit") or ""), []).append(p)

    todos_cuits = sorted(set(arca_by_cuit.keys()) | set(erp_by_cuit.keys()))

    exactos: List[Dict[str, Any]] = []
    alertas: List[Dict[str, Any]] = []
    dif_montos: List[Dict[str, Any]] = []

    def _permitido(a: Dict[str, Any], p: Dict[str, Any]) -> bool:
        if not exigir_distinto_periodo:
            return True
        return str(a.get("periodo_origen") or "") != str(p.get("periodo_origen") or "")

    def _registrar_par(a: Dict[str, Any], p: Dict[str, Any], nivel: int) -> None:
        a["matched"] = True
        p["matched"] = True
        a["match_method"] = f"NIVEL_{nivel}"
        p["match_method"] = f"NIVEL_{nivel}"
        par = _evaluar_par(
            a,
            p,
            nivel=nivel,
            tolerancia=tol,
            erp_nombre=erp_nombre,
            periodo_origen_arca=a.get("periodo_origen"),
            periodo_origen_erp=p.get("periodo_origen"),
        )
        if par["categoria"] == "EXACTO":
            exactos.append(par)
        elif par["categoria"] == "ALERTA":
            alertas.append(par)
        else:
            dif_montos.append(par)

    for cuit in todos_cuits:
        la = arca_by_cuit.get(cuit, [])
        le = erp_by_cuit.get(cuit, [])
        if not la or not le:
            continue

        # --- NIVEL 1: CUIT + Familia/Tipo + PV + Nro ---
        for a in la:
            if a["matched"]:
                continue
            candidatos_n1 = [
                p for p in le
                if not p["matched"]
                and _permitido(a, p)
                and a["pv"] == p["pv"]
                and a["num"] == p["num"]
                and _tipo_compatible(a, p)
            ]
            if candidatos_n1:
                candidatos_n1.sort(
                    key=lambda p: (
                        abs(abs(_dec(a["total"])) - abs(_dec(p["total"]))),
                        _dias_diferencia(a, p),
                    )
                )
                _registrar_par(a, candidatos_n1[0], nivel=1)

        # --- NIVEL 2: CUIT + PV + Nro (distinto tipo/familia) -> [ALERTA TIPO] ---
        for a in la:
            if a["matched"]:
                continue
            candidatos_n2 = [
                p for p in le
                if not p["matched"]
                and _permitido(a, p)
                and a["pv"] == p["pv"]
                and a["num"] == p["num"]
            ]
            if candidatos_n2:
                candidatos_n2.sort(
                    key=lambda p: (
                        abs(abs(_dec(a["total"])) - abs(_dec(p["total"]))),
                        _dias_diferencia(a, p),
                    )
                )
                _registrar_par(a, candidatos_n2[0], nivel=2)

        # --- NIVEL 3: CUIT (no vacío) + Total ± tolerancia -> [NRO DISTINTO] ---
        if cuit:
            for a in la:
                if a["matched"]:
                    continue
                tot_a = abs(_dec(a["total"]))
                candidatos_n3 = [
                    p for p in le
                    if not p["matched"]
                    and _permitido(a, p)
                    and abs(tot_a - abs(_dec(p["total"]))) <= tol
                ]
                if candidatos_n3:
                    candidatos_n3.sort(
                        key=lambda p: (
                            0 if _tipo_compatible(a, p) else 1,
                            _dias_diferencia(a, p),
                            abs(tot_a - abs(_dec(p["total"]))),
                        )
                    )
                    _registrar_par(a, candidatos_n3[0], nivel=3)

    return exactos, alertas, dif_montos


def _construir_lista_revisar(
    alertas: List[Dict[str, Any]],
    dif_montos: List[Dict[str, Any]],
    solo_arca: List[Dict[str, Any]],
    solo_erp: List[Dict[str, Any]],
    erp_nombre: str,
) -> List[Dict[str, Any]]:
    revisar: List[Dict[str, Any]] = []
    revisar.extend(alertas)
    revisar.extend(dif_montos)
    revisar.extend(_fila_solo_arca(a, erp_nombre=erp_nombre) for a in solo_arca)
    revisar.extend(_fila_solo_erp(p, erp_nombre=erp_nombre) for p in solo_erp)
    return revisar


def conciliar_periodo(
    arca_list: Sequence[Dict[str, Any]],
    erp_list: Sequence[Dict[str, Any]],
    tipo_libro: TipoLibro = "compras",
    tolerancia: Decimal = TOLERANCIA_DEFAULT,
    erp_nombre: str = "ERP",
) -> Dict[str, Any]:
    """
    Concilia un período individual de Compras o Ventas con cruce jerárquico de 3 niveles.
    No muta las listas de entrada recibidas.
    """
    tol = _dec(tolerancia)
    arca_work = deepcopy(list(arca_list))
    erp_work = deepcopy(list(erp_list))
    for item in arca_work:
        item["matched"] = False
    for item in erp_work:
        item["matched"] = False

    exactos, alertas, dif_montos = _correr_3_niveles(
        arca_work,
        erp_work,
        tolerancia=tol,
        erp_nombre=erp_nombre,
        exigir_distinto_periodo=False,
    )

    solo_arca = [a for a in arca_work if not a["matched"]]
    solo_erp = [p for p in erp_work if not p["matched"]]
    revisar = _construir_lista_revisar(alertas, dif_montos, solo_arca, solo_erp, erp_nombre=erp_nombre)
    resumen = _calcular_resumen(exactos, alertas, dif_montos, solo_arca, solo_erp)

    return {
        "tipo_libro": tipo_libro,
        "erp_nombre": erp_nombre,
        "tolerancia": tol,
        "exactos": exactos,
        "alertas": alertas,
        "dif_montos": dif_montos,
        "solo_arca": solo_arca,
        "solo_erp": solo_erp,
        "revisar": revisar,
        "resumen": resumen,
    }


def conciliar_rango(
    periodos_datos: Sequence[Tuple[str, Sequence[Dict[str, Any]], Sequence[Dict[str, Any]]]],
    tipo_libro: TipoLibro = "compras",
    tolerancia: Decimal = TOLERANCIA_DEFAULT,
    erp_nombre: str = "ERP",
) -> Dict[str, Any]:
    """
    Concilia un rango multi-período en 2 pasadas:
      1. Conciliación individual por cada mes `AAAA_MM`.
      2. Cruce inter-período sobre los remanentes `SOLO_ARCA` vs `SOLO_ERP` de meses distintos,
         marcando cada vínculo encontrado con `[ALERTA MES] ARCA MM1/AAAA1 vs ERP MM2/AAAA2`.
    """
    tol = _dec(tolerancia)
    resultados_por_mes: Dict[str, Dict[str, Any]] = {}
    orden_periodos: List[str] = []

    pendientes_arca_global: List[Dict[str, Any]] = []
    pendientes_erp_global: List[Dict[str, Any]] = []

    # --- 1ª PASADA: Mes a mes ---
    for periodo_key, arca_list, erp_list in periodos_datos:
        orden_periodos.append(periodo_key)
        res_mes = conciliar_periodo(
            arca_list,
            erp_list,
            tipo_libro=tipo_libro,
            tolerancia=tol,
            erp_nombre=erp_nombre,
        )
        resultados_por_mes[periodo_key] = res_mes

        for a in res_mes["solo_arca"]:
            a_copy = deepcopy(a)
            a_copy["matched"] = False
            a_copy["periodo_origen"] = periodo_key
            pendientes_arca_global.append(a_copy)

        for p in res_mes["solo_erp"]:
            p_copy = deepcopy(p)
            p_copy["matched"] = False
            p_copy["periodo_origen"] = periodo_key
            pendientes_erp_global.append(p_copy)

    # --- 2ª PASADA: Cruce inter-período ---
    exactos_ip, alertas_ip, dif_ip = _correr_3_niveles(
        pendientes_arca_global,
        pendientes_erp_global,
        tolerancia=tol,
        erp_nombre=erp_nombre,
        exigir_distinto_periodo=True,
    )
    # Todo cruce inter-período lleva [ALERTA MES], por lo que entra en alertas_ip,
    # pero consolidamos por seguridad si hubiera alguno en exactos_ip/dif_ip.
    alertas_interperiodo: List[Dict[str, Any]] = alertas_ip + dif_ip + exactos_ip

    # Reconstruir los pendientes remanentes por mes tras sacar los matcheados inter-período
    solo_arca_remanente_por_mes: Dict[str, List[Dict[str, Any]]] = {pk: [] for pk in orden_periodos}
    for a in pendientes_arca_global:
        if not a["matched"]:
            solo_arca_remanente_por_mes[a["periodo_origen"]].append(a)

    solo_erp_remanente_por_mes: Dict[str, List[Dict[str, Any]]] = {pk: [] for pk in orden_periodos}
    for p in pendientes_erp_global:
        if not p["matched"]:
            solo_erp_remanente_por_mes[p["periodo_origen"]].append(p)

    # Imputar cada alerta inter-período al mes de ARCA (evitando doble conteo en totales)
    ip_por_mes: Dict[str, List[Dict[str, Any]]] = {pk: [] for pk in orden_periodos}
    for item_ip in alertas_interperiodo:
        pk_arca = str(item_ip.get("periodo_arca") or "")
        if pk_arca in ip_por_mes:
            ip_por_mes[pk_arca].append(item_ip)

    resumen_meses: List[Dict[str, Any]] = []
    tot_exactos = 0
    tot_alertas = 0
    tot_dif_montos = 0
    tot_solo_arca = 0
    tot_solo_erp = 0
    tot_interperiodo = len(alertas_interperiodo)
    sum_neto_a = CERO
    sum_neto_e = CERO
    sum_iva_a = CERO
    sum_iva_e = CERO
    sum_otros_a = CERO
    sum_percep_e = CERO
    sum_tot_a = CERO
    sum_tot_e = CERO

    for pk in orden_periodos:
        res_m = resultados_por_mes[pk]
        alertas_mes = list(res_m["alertas"]) + ip_por_mes[pk]
        solo_a_mes = solo_arca_remanente_por_mes[pk]
        solo_e_mes = solo_erp_remanente_por_mes[pk]

        res_m["alertas"] = alertas_mes
        res_m["alertas_interperiodo"] = ip_por_mes[pk]
        res_m["solo_arca"] = solo_a_mes
        res_m["solo_erp"] = solo_e_mes
        res_m["revisar"] = _construir_lista_revisar(
            alertas_mes, res_m["dif_montos"], solo_a_mes, solo_e_mes, erp_nombre=erp_nombre
        )
        res_m["resumen"] = _calcular_resumen(
            res_m["exactos"], alertas_mes, res_m["dif_montos"], solo_a_mes, solo_e_mes
        )
        r = res_m["resumen"]

        resumen_meses.append({
            "periodo": pk,
            "cant_arca": r["cant_arca"],
            "cant_erp": r["cant_erp"],
            "exactos": r["cant_exactos"],
            "alertas": r["cant_alertas"],
            "interperiodo": len(ip_por_mes[pk]),
            "dif_montos": r["cant_dif_montos"],
            "solo_arca": r["cant_solo_arca"],
            "solo_erp": r["cant_solo_erp"],
            "neto_arca": r["neto_arca"],
            "neto_erp": r["neto_erp"],
            "iva_arca": r["iva_arca"],
            "iva_erp": r["iva_erp"],
            "otros_arca": r["otros_arca"],
            "percep_erp": r["percep_erp"],
            "total_arca": r["total_arca"],
            "total_erp": r["total_erp"],
            "diferencia": r["diferencia_total"],
        })

        tot_exactos += r["cant_exactos"]
        tot_alertas += r["cant_alertas"]
        tot_dif_montos += r["cant_dif_montos"]
        tot_solo_arca += r["cant_solo_arca"]
        tot_solo_erp += r["cant_solo_erp"]
        sum_neto_a += r["neto_arca"]
        sum_neto_e += r["neto_erp"]
        sum_iva_a += r["iva_arca"]
        sum_iva_e += r["iva_erp"]
        sum_otros_a += r["otros_arca"]
        sum_percep_e += r["percep_erp"]
        sum_tot_a += r["total_arca"]
        sum_tot_e += r["total_erp"]

    return {
        "tipo_libro": tipo_libro,
        "erp_nombre": erp_nombre,
        "tolerancia": tol,
        "periodos": orden_periodos,
        "resultados_por_mes": resultados_por_mes,
        "alertas_interperiodo": alertas_interperiodo,
        "solo_arca_global": [a for a in pendientes_arca_global if not a["matched"]],
        "solo_erp_global": [p for p in pendientes_erp_global if not p["matched"]],
        "resumen_meses": resumen_meses,
        "resumen_consolidado": {
            "cant_exactos": tot_exactos,
            "cant_alertas": tot_alertas,
            "cant_interperiodo": tot_interperiodo,
            "cant_dif_montos": tot_dif_montos,
            "cant_solo_arca": tot_solo_arca,
            "cant_solo_erp": tot_solo_erp,
            "neto_arca": sum_neto_a,
            "neto_erp": sum_neto_e,
            "iva_arca": sum_iva_a,
            "iva_erp": sum_iva_e,
            "otros_arca": sum_otros_a,
            "percep_erp": sum_percep_e,
            "total_arca": sum_tot_a,
            "total_erp": sum_tot_e,
            "diferencia": redondear_moneda(sum_tot_a - sum_tot_e),
        },
    }
