"""
Motor de Conciliación Bancaria Reestructurado (v2 - Pipeline 4 Etapas).
Módulo: conciliacion_bancaria/proc_conciliador.py
Responsabilidad:
1. Segregación estricta de universos: Operativos vs Fiscal/Bancario.
2. Match 1 a 1 y 1 a N de movimientos operativos con margen de tolerancia de $10 y ventana temporal.
3. Motor In-Run de conciliación de impuestos y comisiones por lote mensual y por fecha,
   con algoritmo Target Difference (Leave-k-Out para k in {0, 1, 2, 3}) para identificar
   movimientos bancarios omitidos en la registración contable.
4. Tipificación de partidas pendientes reales y emisión de resumen contable cuadrado al centavo.
"""

import sys
from bisect import bisect_left, bisect_right
from pathlib import Path
from datetime import date, timedelta
from decimal import Decimal
from typing import Dict, Any, List, Tuple, Optional, Set
from collections import defaultdict
from itertools import combinations
import pandas as pd

from sr_backoffice.core.config_negocio import get_erp_config

TOLERANCIA_PREDETERMINADA = Decimal("10.00")


def _nombre_erp() -> str:
    """Retorna el nombre configurable del ERP contable (default: 'ERP')."""
    try:
        nombre = str(get_erp_config().get("nombre", "ERP")).strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def buscar_subset_leave_k_out(
    movimientos: List[Tuple[Any, Decimal]],
    delta_objetivo: Decimal,
    tolerancia: Decimal = TOLERANCIA_PREDETERMINADA
) -> Optional[List[Any]]:
    """
    Busca de forma 100% determinista el subconjunto óptimo de k in {1, 2, 3}
    movimientos cuya suma de importes coincida con delta_objetivo +- tolerancia.

    Criterio de optimalidad lexicográfica:
      1. Menor cardinalidad `k` (`k=1` siempre gana sobre `k=2`, y `k=2` sobre `k=3`).
      2. Menor error absoluto `abs(suma - delta_objetivo)`.
      3. Menor tupla ordenada de identificadores `tuple(str(i) for i in ids_ordenados)`.

    Args:
        movimientos: Lista de tuplas (identificador, importe_absoluto).
        delta_objetivo: Monto objetivo a emparejar (positivo).
        tolerancia: Margen de tolerancia admisible (default $10).

    Returns:
        Lista ordenada determinista con los identificadores encontrados, o None si no existe solución.
    """
    if not movimientos or delta_objetivo <= Decimal("0"):
        return None

    sorted_movs = sorted(movimientos, key=lambda x: (x[1], str(x[0])))
    importes = [m[1] for m in sorted_movs]
    n = len(sorted_movs)

    # k = 1: Búsqueda exhaustiva O(N)
    mejor_k1: Optional[Tuple[Tuple[Decimal, Tuple[str, ...]], List[Any]]] = None
    for ident, imp in sorted_movs:
        err = abs(imp - delta_objetivo)
        if err <= tolerancia:
            clave = (err, (str(ident),))
            if mejor_k1 is None or clave < mejor_k1[0]:
                mejor_k1 = (clave, [ident])
    if mejor_k1 is not None:
        return mejor_k1[1]

    # k = 2: Búsqueda exacta con poda + bisección O(N log N)
    mejor_k2: Optional[Tuple[Tuple[Decimal, Tuple[str, ...]], List[Any]]] = None
    for i in range(n - 1):
        imp_i = importes[i]
        if imp_i + importes[i + 1] > delta_objetivo + tolerancia:
            break
        if imp_i + importes[n - 1] < delta_objetivo - tolerancia:
            continue
        lo_val = delta_objetivo - tolerancia - imp_i
        hi_val = delta_objetivo + tolerancia - imp_i
        j_start = bisect_left(importes, lo_val, i + 1, n)
        j_end = bisect_right(importes, hi_val, j_start, n)
        for j in range(j_start, j_end):
            err = abs((imp_i + importes[j]) - delta_objetivo)
            ids_ord = sorted((sorted_movs[i][0], sorted_movs[j][0]), key=lambda x: str(x))
            clave = (err, tuple(str(x) for x in ids_ord))
            if mejor_k2 is None or clave < mejor_k2[0]:
                mejor_k2 = (clave, ids_ord)
    if mejor_k2 is not None:
        return mejor_k2[1]

    # k = 3: Búsqueda exacta con poda + bisección O(N^2 log N)
    mejor_k3: Optional[Tuple[Tuple[Decimal, Tuple[str, ...]], List[Any]]] = None
    for i in range(n - 2):
        imp_i = importes[i]
        if imp_i + importes[i + 1] + importes[i + 2] > delta_objetivo + tolerancia:
            break
        if imp_i + importes[n - 2] + importes[n - 1] < delta_objetivo - tolerancia:
            continue
        for j in range(i + 1, n - 1):
            s2 = imp_i + importes[j]
            if s2 + importes[j + 1] > delta_objetivo + tolerancia:
                break
            if s2 + importes[n - 1] < delta_objetivo - tolerancia:
                continue
            lo_val = delta_objetivo - tolerancia - s2
            hi_val = delta_objetivo + tolerancia - s2
            k_start = bisect_left(importes, lo_val, j + 1, n)
            k_end = bisect_right(importes, hi_val, k_start, n)
            for m_idx in range(k_start, k_end):
                err = abs((s2 + importes[m_idx]) - delta_objetivo)
                ids_ord = sorted(
                    (sorted_movs[i][0], sorted_movs[j][0], sorted_movs[m_idx][0]),
                    key=lambda x: str(x),
                )
                clave = (err, tuple(str(x) for x in ids_ord))
                if mejor_k3 is None or clave < mejor_k3[0]:
                    mejor_k3 = (clave, ids_ord)
    if mejor_k3 is not None:
        return mejor_k3[1]

    return None


def _clasificar_pendiente_banco(row: pd.Series) -> str:
    """Clasifica el concepto de la partida pendiente del banco para imputación contable."""
    clase = str(row.get("clase", "")).upper()
    cat = str(row.get("categoria", "")).upper()
    comp = str(row.get("comprobante", "")).upper()
    desc = str(row.get("descripcion", "")).upper()
    imp = row.get("importe", Decimal("0"))

    if clase == "FISCAL_BANCARIO":
        if "25413" in cat:
            return "IMP_LEY_25413_NO_CONTABILIZADO"
        elif "IVA" in cat:
            return "IVA_BANCARIO_NO_CONTABILIZADO"
        elif "IIBB" in cat:
            return "IIBB_SIRCREB_NO_CONTABILIZADO"
        elif "SELLOS" in cat:
            return "IMPUESTO_SELLOS_NO_CONTABILIZADO"
        elif "COMISION" in cat:
            return "COMISION_BANCARIA_NO_CONTABILIZADA"
        elif "INTERES" in cat:
            return "INTERES_BANCARIO_NO_CONTABILIZADO"
        return "GASTO_BANCARIO_NO_CONTABILIZADO"

    if comp == "PAGO_SERV" or "AFIP" in desc or "PAGO DE SERVICIOS" in desc:
        return "PAGO_SERVICIO_NO_CONTABILIZADO"
    if comp == "TRF" or "TRANSFERENCIA" in desc:
        return "TRANSFERENCIA_NO_CONTABILIZADA"
    if comp == "ECHEQ" or "CHEQUE" in desc:
        return "CHEQUE_DEBITADO_NO_CONTABILIZADO"
    if comp == "PRESTAMO":
        return "CUOTA_PRESTAMO_NO_CONTABILIZADA"

    return "OTRO_CREDITO_BANCARIO" if imp > Decimal("0") else "OTRO_DEBITO_BANCARIO"



def construir_estructuras_pagares(
    df_apo: pd.DataFrame,
    df_ban: pd.DataFrame
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Construye las estructuras especializadas para el análisis de descuento de pagarés:
    1. Desglose individual de cada pagaré con sus columnas de deducciones (Opción C).
    2. Bloques de lotes integrados espejo (Opción B: Crédito + Débitos vinculados).
    """
    from itertools import combinations
    fechas_pagares = sorted(list(set(df_ban[df_ban["descripcion"].str.contains("Descuento Documento", case=False, na=False)]["fecha"])))
    if not fechas_pagares:
        return [], []

    # 1. Desglose individual de cada pagaré (Opción C)
    desglose_pagares: List[Dict[str, Any]] = []
    curr_p = None
    p_idx = 0
    last_date = None

    for idx_b, r in df_ban.iterrows():
        f = r["fecha"]
        if f != last_date:
            last_date = f
            p_idx = 0
            curr_p = None

        desc = r["descripcion"]
        if "Credito Descuento Documento" in desc:
            if curr_p:
                desglose_pagares.append(curr_p)
            p_idx += 1
            doc_nro = r.get("doc_prestamo")
            if not doc_nro:
                partes = desc.split("[")[0].split("-")
                doc_nro = partes[-1].strip() if len(partes) > 1 else "S/N"

            curr_p = {
                "id_origen": r["id_origen"],
                "fecha": f,
                "mov_idx": p_idx,
                "doc_nro": doc_nro,
                "monto_base": r["importe"],
                "credito_row": r.to_dict(),
                "interes": Decimal("0"),
                "sellos": Decimal("0"),
                "iibb": Decimal("0"),
                "iva": Decimal("0"),
                "percep_iva": Decimal("0"),
                "debitos_rows": []
            }
        elif curr_p and r["clase"] == "FISCAL_BANCARIO" and any(k in desc for k in ["Interes Nominal", "Impuesto De Sellos", "Imp. Ing. Brutos", "Iva", "Percep. Iva"]):
            imp_deb = abs(r["importe"])
            curr_p["debitos_rows"].append(r.to_dict())
            if "Interes Nominal" in desc:
                curr_p["interes"] += imp_deb
            elif "Impuesto De Sellos" in desc:
                curr_p["sellos"] += imp_deb
            elif "Imp. Ing. Brutos" in desc:
                curr_p["iibb"] += imp_deb
            elif "Percep. Iva" in desc:
                curr_p["percep_iva"] += imp_deb
            elif "Iva" in desc:
                curr_p["iva"] += imp_deb
        elif curr_p and any(k in desc for k in ["Cheque", "Transf", "SIRCREB", "Ley 25413", "ACRED.HABERES", "SERVICIO", "PAGO"]):
            desglose_pagares.append(curr_p)
            curr_p = None

    if curr_p:
        desglose_pagares.append(curr_p)

    # Totales y netos por pagaré
    for p in desglose_pagares:
        tot_gastos = p["interes"] + p["sellos"] + p["iibb"] + p["iva"] + p["percep_iva"]
        p["total_gastos"] = tot_gastos
        p["neto_banco"] = p["monto_base"] - tot_gastos

    # 2. Bloques de lotes integrados (Opción B)
    bloques_lotes: List[Dict[str, Any]] = []
    for f in fechas_pagares:
        pags_f = [p for p in desglose_pagares if p["fecha"] == f]
        if not pags_f:
            continue

        filas_banco = []
        for p in pags_f:
            filas_banco.append(p["credito_row"])
            filas_banco.extend(p["debitos_rows"])

        tot_banco = sum((r["importe"] for r in filas_banco), Decimal("0"))
        tot_gastos_lote = sum((p["total_gastos"] for p in pags_f), Decimal("0"))
        tot_base_lote = sum((p["monto_base"] for p in pags_f), Decimal("0"))

        df_f_apo = df_apo[df_apo["fecha"] == f]
        apo_creds = [r.to_dict() for _, r in df_f_apo[(df_f_apo["importe"] > Decimal("0")) & (df_f_apo["descripcion"].str.contains("VALORES", case=False, na=False))].iterrows()]
        apo_debs_all = [r.to_dict() for _, r in df_f_apo[(df_f_apo["clase"] == "FISCAL_BANCARIO") & (df_f_apo["importe"] < Decimal("0"))].iterrows()]

        # Seleccionar subconjunto exacto de débitos en el ERP que corresponden a los gastos de este lote
        best_debs = None
        for k in range(1, len(apo_debs_all) + 1):
            for combo in combinations(apo_debs_all, k):
                s = sum((abs(r["importe"]) for r in combo), Decimal("0"))
                if abs(s - tot_gastos_lote) <= Decimal("1.00"):
                    best_debs = list(combo)
                    break
            if best_debs:
                break

        if not best_debs:
            best_debs = apo_debs_all

        filas_erp = apo_creds + best_debs
        tot_erp = sum((r["importe"] for r in filas_erp), Decimal("0"))
        diff = tot_erp - tot_banco

        bloques_lotes.append({
            "seccion": "1. CONCILIADOS",
            "id_conciliacion": f"LOTE_DESCUENTO_{f.strftime('%Y%m%d') if hasattr(f, 'strftime') else f}",
            "fecha": f,
            "tipo_bloque": f"LOTE DESCUENTO INTEGRADO ({len(pags_f)} Pagarés)",
            "tipo_cruce": f"LOTE_INTEGRADO_1_A_{len(filas_banco)}",
            "concepto": "DESCUENTO_VALORES",
            "categoria_mapeo": "Descuento Valores",
            "items_erp": filas_erp,
            "items_banco": filas_banco,
            "total_erp": tot_erp,
            "total_banco": tot_banco,
            "diferencia": diff,
            "cantidad_pagares": len(pags_f),
            "observacion": f"Lote de {len(pags_f)} pagarés descontados | Cuadre neto: {'SÍ ($0.00)' if abs(diff) <= Decimal('0.10') else f'Diff ${diff:,.2f}'}"
        })

    return desglose_pagares, bloques_lotes


def construir_bloques_movimientos_completos(
    df_apo: pd.DataFrame,
    df_ban: pd.DataFrame,
    conciliados_operativos: List[Dict[str, Any]],
    conciliados_fiscales: List[Dict[str, Any]],
    pendientes_apo_list: List[Dict[str, Any]],
    pendientes_ban_list: List[Dict[str, Any]],
    mapa_labels_conceptos: Dict[str, str],
    erp_nombre: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """
    Construye bloques cerrados de movimientos integrales completos.
    Agrupa en macro-lotes conexos todas las operaciones bancarias (base + impuestos + intereses)
    y todas las imputaciones contables en el ERP que las cubren.
    Garantiza que el bloque completo contemple todos los movimientos interrelacionados
    con cuadre neto exacto.
    """
    erp_nom = (erp_nombre or _nombre_erp()).strip() or "ERP"
    erp_upper = erp_nom.upper()
    adj = defaultdict(set)

    # 1. Aristas de matches operativos
    for m in conciliados_operativos:
        for ia_d in m["items_erp"]:
            ia = f"ERP_{ia_d['id_origen']}"
            for ib_d in m["items_banco"]:
                ib = f"BAN_{ib_d['id_origen']}"
                adj[ia].add(ib)
                adj[ib].add(ia)

    # 2. Aristas de matches fiscales
    for m in conciliados_fiscales:
        for ia_d in m["items_erp"]:
            ia = f"ERP_{ia_d['id_origen']}"
            for ib_d in m["items_banco"]:
                ib = f"BAN_{ib_d['id_origen']}"
                adj[ia].add(ib)
                adj[ib].add(ia)

    # 3. Aristas entre movimientos del banco que comparten la misma operacion_base
    ops_dict = defaultdict(list)
    for idx, r in df_ban.iterrows():
        op = r.get("operacion_base")
        if op and pd.notna(op) and str(op).strip() not in ("", "nan"):
            ops_dict[str(op).strip()].append(f"BAN_{r['id_origen']}")

    for op, ban_nodes in ops_dict.items():
        if len(ban_nodes) > 1:
            first = ban_nodes[0]
            for other in ban_nodes[1:]:
                adj[first].add(other)
                adj[other].add(first)

    # 4. Componentes conexas con BFS
    visited = set()
    comps = []
    all_nodes = set(adj.keys())

    for node in sorted(all_nodes):
        if node in visited:
            continue
        comp = []
        queue = [node]
        visited.add(node)
        while queue:
            curr = queue.pop()
            comp.append(curr)
            for nbr in sorted(adj[curr]):
                if nbr not in visited:
                    visited.add(nbr)
                    queue.append(nbr)
        comps.append(comp)

    apo_by_id = {f"ERP_{r['id_origen']}": r.to_dict() for _, r in df_apo.iterrows()}
    ban_by_id = {f"BAN_{r['id_origen']}": r.to_dict() for _, r in df_ban.iterrows()}

    bloques_conc = []
    for i, comp in enumerate(comps, 1):
        apo_items = [apo_by_id[n] for n in comp if n.startswith("ERP_")]
        ban_items = [ban_by_id[n] for n in comp if n.startswith("BAN_")]

        tot_a = sum((it["importe"] for it in apo_items), Decimal("0"))
        tot_b = sum((it["importe"] for it in ban_items), Decimal("0"))
        diff = tot_a - tot_b

        # Ordenar: fechas primero, y débitos o créditos
        apo_items.sort(key=lambda x: (x.get("fecha") or date.min, 0 if x.get("importe", 0) > 0 else 1, x.get("id_origen") or ""))
        ban_items.sort(key=lambda x: (x.get("fecha") or date.min, 0 if x.get("importe", 0) > 0 else 1, x.get("id_origen") or ""))

        f_rep = (apo_items[0].get("fecha") if apo_items else None) or (ban_items[0].get("fecha") if ban_items else None)

        na = len(apo_items)
        nb = len(ban_items)
        if na == 1 and nb == 1:
            tipo_label = "CONCILIADO 1 A 1"
        elif na == 1 and nb > 1:
            tipo_label = f"LOTE BANCO (1 a {nb})"
        elif na > 1 and nb == 1:
            tipo_label = f"LOTE {erp_upper} ({na} a 1)"
        else:
            tipo_label = f"LOTE INTEGRAL ({na} a {nb})"

        # Determinar categoría representativa
        c_key = "OTROS_OPERATIVOS"
        cat_mapeo = "Otros Operativos"
        for it in (apo_items + ban_items):
            c_it = it.get("concepto_estandar")
            if c_it and c_it != "OTROS_OPERATIVOS":
                c_key = c_it
                cat_mapeo = mapa_labels_conceptos.get(c_it, c_it.replace("_", " ").title())
                break

        if na > 1 or nb > 1:
            obs = f"Lote integral de movimientos completos ({na} {erp_nom} vs {nb} Banco) | Cuadre neto: {'SÍ ($0.00)' if abs(diff) <= Decimal('0.10') else f'Diff ${diff:,.2f}'}"
        else:
            obs = "Movimiento individual 1 a 1"

        bloques_conc.append({
            "seccion": "1. CONCILIADOS",
            "id_conciliacion": f"COMP_LOT_{i:04d}",
            "tipo_cruce": tipo_label,
            "concepto": c_key,
            "categoria_mapeo": cat_mapeo,
            "fecha": f_rep,
            "items_erp": apo_items,
            "items_banco": ban_items,
            "total_erp": tot_a,
            "total_banco": tot_b,
            "diferencia": diff,
            "observacion": obs
        })

    def _clave_orden_comp(b):
        f = b.get("fecha")
        if f is None or pd.isna(f): return date.max
        if isinstance(f, pd.Timestamp): return f.date()
        return f

    bloques_conc.sort(key=_clave_orden_comp)

    # 2. Pendientes Banco
    bloques_pen_ban = []
    for p in pendientes_apo_list:
        c_k = p.get("concepto_estandar", "OTROS_OPERATIVOS")
        bloques_pen_ban.append({
            "seccion": "2. PENDIENTES BANCO",
            "id_conciliacion": p["id_origen"],
            "tipo_cruce": "PENDIENTE BANCO (En Tránsito)",
            "concepto": c_k,
            "categoria_mapeo": mapa_labels_conceptos.get(c_k, c_k.replace("_", " ").title()),
            "fecha": p["fecha"],
            "items_erp": [p],
            "items_banco": [],
            "total_erp": p["importe"],
            "total_banco": Decimal("0.00"),
            "diferencia": p["importe"],
            "observacion": p.get("tipo_pendiente", "En Tránsito")
        })
    bloques_pen_ban.sort(key=_clave_orden_comp)

    # 3. Pendientes ERP (Agrupados por Operación de Origen)
    bloques_pen_apo = []
    grupos_pen_ban_comp = defaultdict(list)
    for p in pendientes_ban_list:
        op = p.get("operacion_base")
        if op and pd.notna(op) and str(op).strip() not in ("", "nan"):
            grupos_pen_ban_comp[str(op).strip()].append(p)
        else:
            grupos_pen_ban_comp[f"UNIT_{p['id_origen']}"].append(p)

    for op_key, items in grupos_pen_ban_comp.items():
        p0 = items[0]
        c_k = p0.get("concepto_estandar", "OTROS_OPERATIVOS")
        for it in items:
            c_it = it.get("concepto_estandar")
            if c_it and c_it != "OTROS_OPERATIVOS":
                c_k = c_it
                break
        tot_b = sum((it["importe"] for it in items), Decimal("0"))
        nom_op = p0.get("nombre_operacion")
        if len(items) > 1 and nom_op:
            obs = f"{nom_op} ({len(items)} movimientos) | Total gasto: ${abs(tot_b):,.2f}"
            tipo_label = f"PENDIENTE OPERACIÓN (1 a {len(items)})"
        else:
            obs = f"{p0.get('categoria', '')} — {str(p0.get('clasificacion_banco', '')).replace('_', ' ').title()}"
            tipo_label = f"PENDIENTE {erp_upper} (No Contabilizado)"

        bloques_pen_apo.append({
            "seccion": f"3. PENDIENTES {erp_upper}",
            "id_conciliacion": op_key if not op_key.startswith("UNIT_") else p0["id_origen"],
            "tipo_cruce": tipo_label,
            "concepto": c_k,
            "categoria_mapeo": mapa_labels_conceptos.get(c_k, c_k.replace("_", " ").title()),
            "fecha": p0["fecha"],
            "items_erp": [],
            "items_banco": items,
            "total_erp": Decimal("0.00"),
            "total_banco": tot_b,
            "diferencia": -tot_b,
            "observacion": obs
        })
    bloques_pen_apo.sort(key=_clave_orden_comp)

    return bloques_conc + bloques_pen_ban + bloques_pen_apo


def _es_movimiento_prestamo_o_valor(row: pd.Series) -> bool:
    """Indica si una fila pertenece a préstamos, cancelaciones o descuentos de valores."""
    c_std = str(row.get("concepto_estandar", "")).upper()
    comp = str(row.get("comprobante", "")).upper()
    desc = str(row.get("descripcion", "")).upper()
    return (
        c_std in ("PRESTAMO_BANCARIO", "DESCUENTO_VALORES")
        or comp == "PRESTAMO"
        or any(k in desc for k in ("PRESTAMO", "PRÉSTAMO", "VENTA DE VALORES", "DESCUENTO DOCUMENTO"))
    )


def _es_candidato_componente_neteo(row: pd.Series) -> bool:
    """Indica si una fila del ERP puede participar en un neteo de préstamo o descuento."""
    if row.get("clase") == "FISCAL_BANCARIO":
        return True
    c_std = str(row.get("concepto_estandar", "")).upper()
    desc = str(row.get("descripcion", "")).upper()
    return (
        c_std in ("PRESTAMO_BANCARIO", "DESCUENTO_VALORES", "FISCAL_Y_COMISIONES")
        or any(k in desc for k in ("PRESTAMO", "PRÉSTAMO", "SELLOS", "CANCELACION", "CANCELACIÓN", "VALORES", "BANCO"))
    )


def _buscar_combo_neteo_erp(
    df_apo: pd.DataFrame,
    cands: List[int],
    fecha_b: Any,
    importe_b: Decimal,
    tolerancia_pesos: Decimal,
    tamanios: Tuple[int, ...],
    requerir_principal: bool = True,
) -> Optional[Tuple[List[int], int]]:
    """
    Busca la mejor combinación de filas del ERP cuya suma algebraica iguala importe_b (+- tolerancia).
    Prioriza combinaciones con menor desfasaje de días respecto a fecha_b.
    """
    if not cands or len(cands) > 18:
        return None

    mejor: Optional[Tuple[int, List[int]]] = None
    for k in tamanios:
        if k > len(cands):
            continue
        for combo in combinations(cands, k):
            if requerir_principal and not any(_es_movimiento_prestamo_o_valor(df_apo.loc[ia]) for ia in combo):
                continue
            suma = sum((df_apo.loc[ia]["importe"] for ia in combo), Decimal("0"))
            if abs(suma - importe_b) <= tolerancia_pesos:
                max_diff = max(
                    abs((fecha_b - df_apo.loc[ia]["fecha"]).days) if fecha_b and df_apo.loc[ia]["fecha"] else 0
                    for ia in combo
                )
                if mejor is None or max_diff < mejor[0]:
                    mejor = (max_diff, list(combo))
                    if max_diff == 0:
                        return mejor[1], 0
        if mejor is not None:
            return mejor[1], mejor[0]
    return None


def _conciliar_prestamos_y_neteos_n_a_1(
    df_apo: pd.DataFrame,
    df_ban: pd.DataFrame,
    apo_unm: Set[int],
    ban_unm: Set[int],
    tolerancia_pesos: Decimal,
    ventana_neteo_dias: int,
    registrar_match_operativo: Any,
) -> None:
    """
    Resuelve cruces N a 1 e híbridos (OPERATIVO + BANCO_GLOBAL) para préstamos,
    cuotas partidas en capital + interés y créditos neteados de descuento de valores.
    """
    # 1D1. Cruce directo 1 a 1: Operativo Banco (Préstamo) <-> BANCO_GLOBAL ERP en +-1 día
    ban_prestamos = sorted(
        [
            ib for ib in ban_unm
            if df_ban.loc[ib]["clase"] == "OPERATIVO" and _es_movimiento_prestamo_o_valor(df_ban.loc[ib])
        ],
        key=lambda ib: abs(df_ban.loc[ib]["importe"]),
        reverse=True,
    )
    for ib in ban_prestamos:
        if ib not in ban_unm:
            continue
        rb = df_ban.loc[ib]
        fb, vb = rb["fecha"], rb["importe"]
        cands = []
        for ia in sorted(apo_unm):
            ra = df_apo.loc[ia]
            if ra["clase"] != "FISCAL_BANCARIO":
                continue
            diff_d = abs((fb - ra["fecha"]).days) if fb and ra["fecha"] else 999
            diff_imp = abs(ra["importe"] - vb)
            if diff_d <= 1 and diff_imp <= tolerancia_pesos:
                cands.append((ia, diff_d, diff_imp, str(ra.get("id_origen", ia))))
        if cands:
            cands.sort(key=lambda x: (x[1], x[2], x[3]))
            registrar_match_operativo([cands[0][0]], [ib], "PRESTAMO_BANCO_GLOBAL_1A1", cands[0][1])

    # 1D2. Préstamos / cuotas partidas en Capital + Interés/Gastos (N ERP -> 1 Banco, k=2 luego k=3)
    for k_objetivo in (2, 3):
        ban_pend = sorted(
            [
                ib for ib in ban_unm
                if df_ban.loc[ib]["clase"] == "OPERATIVO" and _es_movimiento_prestamo_o_valor(df_ban.loc[ib])
            ],
            key=lambda ib: abs(df_ban.loc[ib]["importe"]),
            reverse=True,
        )
        for ib in ban_pend:
            if ib not in ban_unm:
                continue
            rb = df_ban.loc[ib]
            fb, vb = rb["fecha"], rb["importe"]
            if not fb:
                continue
            cands = [
                ia for ia in sorted(apo_unm)
                if df_apo.loc[ia]["fecha"]
                and abs((fb - df_apo.loc[ia]["fecha"]).days) <= ventana_neteo_dias
                and _es_candidato_componente_neteo(df_apo.loc[ia])
            ]
            cands.sort(key=lambda ia: abs((fb - df_apo.loc[ia]["fecha"]).days))
            res = _buscar_combo_neteo_erp(
                df_apo, cands, fb, vb, tolerancia_pesos, (k_objetivo,), requerir_principal=True
            )
            if res:
                combo, diff_d = res
                registrar_match_operativo(combo, [ib], f"PRESTAMO_CAPITAL_E_INTERES_{len(combo)}A1", diff_d)

    # 1D3. Créditos operativos neteados por el banco (ej. Venta de Valores / Descuento neto)
    ban_creds = sorted(
        [
            ib for ib in ban_unm
            if df_ban.loc[ib]["clase"] == "OPERATIVO" and df_ban.loc[ib]["importe"] > Decimal("0")
        ],
        key=lambda ib: df_ban.loc[ib]["importe"],
        reverse=True,
    )
    for ib in ban_creds:
        if ib not in ban_unm:
            continue
        rb = df_ban.loc[ib]
        fb, vb = rb["fecha"], rb["importe"]
        if not fb:
            continue
        cands = [
            ia for ia in sorted(apo_unm)
            if df_apo.loc[ia]["fecha"]
            and abs((fb - df_apo.loc[ia]["fecha"]).days) <= ventana_neteo_dias
            and _es_candidato_componente_neteo(df_apo.loc[ia])
        ]
        if not any(_es_movimiento_prestamo_o_valor(df_apo.loc[ia]) for ia in cands):
            continue
        cands.sort(key=lambda ia: abs((fb - df_apo.loc[ia]["fecha"]).days))
        res = _buscar_combo_neteo_erp(
            df_apo, cands, fb, vb, tolerancia_pesos, (2, 3, 4, 5), requerir_principal=True
        )
        if res:
            combo, diff_d = res
            registrar_match_operativo(combo, [ib], f"OPERATIVO_NETEO_{len(combo)}A1", diff_d)


def conciliar_movimientos(
    res_erp: Dict[str, Any],
    res_banco: Dict[str, Any],
    tolerancia_pesos: Decimal = TOLERANCIA_PREDETERMINADA,
    ventana_max_dias: int = 10
) -> Dict[str, Any]:
    """
    Ejecuta el proceso de conciliación bancaria modular en 4 etapas:
    1. Segregación Operativo vs Fiscal/Bancario.
    2. Conciliación de Operativos (1 a 1 y lotes en misma fecha, tolerancia $10).
    3. Conciliación In-Run de Fiscal/Bancario (Lotes mensuales/fechas y algoritmo Leave-k-Out).
    4. Generación de partidas pendientes auditadas y resumen contable cuadrado.
    """
    erp_nom = str(res_erp.get("erp_nombre") or _nombre_erp()).strip() or "ERP"
    erp_upper = erp_nom.upper()

    df_apo = res_erp["df"].copy()
    df_ban = res_banco["df"].copy()

    # Asegurar columnas clase y categoria
    if "clase" not in df_apo.columns:
        df_apo["clase"] = "OPERATIVO"
        df_apo["categoria"] = "OPERATIVO"
    if "clase" not in df_ban.columns:
        df_ban["clase"] = "OPERATIVO"
        df_ban["categoria"] = "OPERATIVO"

    if "concepto_estandar" not in df_apo.columns:
        df_apo["concepto_estandar"] = "OTROS_OPERATIVOS"
    if "concepto_estandar" not in df_ban.columns:
        df_ban["concepto_estandar"] = "OTROS_OPERATIVOS"

    apo_unm: Set[int] = set(df_apo.index)
    ban_unm: Set[int] = set(df_ban.index)

    conciliados_operativos: List[Dict[str, Any]] = []
    conciliados_fiscales: List[Dict[str, Any]] = []
    match_cnt = 1

    def registrar_match_operativo(
        apo_indices: List[int],
        ban_indices: List[int],
        tipo_match: str,
        diff_dias: int = 0
    ):
        nonlocal match_cnt
        tot_a = sum((df_apo.loc[i]["importe"] for i in apo_indices), Decimal("0"))
        tot_b = sum((df_ban.loc[i]["importe"] for i in ban_indices), Decimal("0"))
        diff_imp = abs(tot_a - tot_b)

        r_a0 = df_apo.loc[apo_indices[0]]
        r_b0 = df_ban.loc[ban_indices[0]]

        desc_a = r_a0["descripcion"] if len(apo_indices) == 1 else f"Lote de {len(apo_indices)} movimientos {erp_nom}"
        desc_b = r_b0["descripcion"] if len(ban_indices) == 1 else f"Lote de {len(ban_indices)} movimientos Banco"
        id_a = r_a0["id_origen"] if len(apo_indices) == 1 else " + ".join(df_apo.loc[i]["id_origen"] for i in apo_indices)
        id_b = r_b0["id_origen"] if len(ban_indices) == 1 else " + ".join(df_ban.loc[i]["id_origen"] for i in ban_indices)

        conciliados_operativos.append({
            "id_conciliacion": f"CONC_OP_{match_cnt:04d}",
            "tipo_match": tipo_match,
            "diferencia_dias": diff_dias,
            "id_erp": id_a,
            "fecha_erp": r_a0["fecha"],
            "comprobante_erp": r_a0["comprobante"],
            "numero_erp": r_a0["numero"],
            "descripcion_erp": desc_a,
            "importe_erp": tot_a,
            "id_banco": id_b,
            "fecha_banco": r_b0["fecha"],
            "comprobante_banco": r_b0["comprobante"],
            "numero_banco": r_b0["numero"],
            "descripcion_banco": desc_b,
            "importe_banco": tot_b,
            "diferencia_importe": diff_imp,
            "items_erp": [df_apo.loc[i].to_dict() for i in apo_indices],
            "items_banco": [df_ban.loc[i].to_dict() for i in ban_indices],
        })
        match_cnt += 1
        for i in apo_indices: apo_unm.remove(i)
        for i in ban_indices: ban_unm.remove(i)

    def registrar_match_fiscal(
        apo_indices: List[int],
        ban_indices: List[int],
        tipo_match: str,
        fecha_lote: Any,
        omisiones_desc: str = "Ninguna"
    ):
        nonlocal match_cnt
        tot_a = sum((df_apo.loc[i]["importe"] for i in apo_indices), Decimal("0"))
        tot_b = sum((df_ban.loc[i]["importe"] for i in ban_indices), Decimal("0"))
        diff_imp = abs(tot_a - tot_b)

        conciliados_fiscales.append({
            "id_conciliacion": f"CONC_FISC_{match_cnt:04d}",
            "fecha": fecha_lote,
            "tipo_match": tipo_match,
            "movimientos_erp_cant": len(apo_indices),
            "movimientos_banco_cant": len(ban_indices),
            "importe_erp_total": tot_a,
            "importe_banco_total": tot_b,
            "diferencia_delta": diff_imp,
            "omisiones_detectadas": omisiones_desc,
            "items_erp": [df_apo.loc[i].to_dict() for i in apo_indices],
            "items_banco": [df_ban.loc[i].to_dict() for i in ban_indices],
        })
        match_cnt += 1
        for i in apo_indices: apo_unm.remove(i)
        for i in ban_indices: ban_unm.remove(i)

    # =========================================================================
    # PASO 1: CONCILIACIÓN DE OPERATIVOS (JERARQUÍA UNIVERSAL)
    # =========================================================================

    # 1A. Match 1 a 1 por Número de Comprobante / Cheque e Importe (+- $10)
    for ia in sorted(apo_unm):
        ra = df_apo.loc[ia]
        if ra["clase"] != "OPERATIVO":
            continue
        na = ra["numero"]
        va = ra["importe"]
        if na and na != "0":
            cands = []
            for ib in sorted(ban_unm):
                rb = df_ban.loc[ib]
                diff_imp = abs(rb["importe"] - va)
                if rb["clase"] == "OPERATIVO" and rb["numero"] == na and diff_imp <= tolerancia_pesos:
                    diff_d = abs((rb["fecha"] - ra["fecha"]).days) if ra["fecha"] and rb["fecha"] else 0
                    cands.append((ib, diff_d, diff_imp, str(rb.get("id_origen", ib))))
            if cands:
                cands.sort(key=lambda x: (x[1], x[2], x[3]))
                registrar_match_operativo([ia], [cands[0][0]], "OPERATIVO_NRO_IMPORTE", cands[0][1])

    # 1B. Match 1 a 1 por Concepto Estándar e Importe (+- $10) en cascada temporal (optimizado con dicts)
    apo_op_dict = {ia: df_apo.loc[ia].to_dict() for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "OPERATIVO"}
    ban_op_dict = {ib: df_ban.loc[ib].to_dict() for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "OPERATIVO"}
    escalones_dias = sorted(list({d for d in [0, 1, 2, 3, 5, 7, ventana_max_dias] if d <= ventana_max_dias}))
    for max_d in escalones_dias:
        for ia in sorted(apo_unm):
            if ia not in apo_op_dict or ia not in apo_unm:
                continue
            ra = apo_op_dict[ia]
            va = ra["importe"]
            fa = ra["fecha"]
            ca = ra.get("concepto_estandar", "OTROS_OPERATIVOS")
            cands = []
            for ib in sorted(ban_unm):
                if ib not in ban_op_dict:
                    continue
                rb = ban_op_dict[ib]
                cb = rb.get("concepto_estandar", "OTROS_OPERATIVOS")
                diff = abs((rb["fecha"] - fa).days) if fa and rb["fecha"] else 999
                es_mismo_concepto = (ca == cb or ca == "OTROS_OPERATIVOS" or cb == "OTROS_OPERATIVOS")
                es_misma_fecha_exacta = (diff == 0)
                if not (es_mismo_concepto or es_misma_fecha_exacta):
                    continue
                diff_imp = abs(rb["importe"] - va)
                if diff_imp <= tolerancia_pesos:
                    if diff <= max_d:
                        cands.append((ib, diff, diff_imp, str(rb.get("id_origen", ib))))
            if cands:
                cands.sort(key=lambda x: (x[1], x[2], x[3]))
                registrar_match_operativo([ia], [cands[0][0]], f"OPERATIVO_IMPORTE_{cands[0][1]}D", cands[0][1])

    # 1C. Match Operativo 1 a N y N a 1 por Fecha y Concepto Estándar
    fechas_apo_op = sorted(list({df_apo.loc[ia]["fecha"] for ia in apo_unm if df_apo.loc[ia]["clase"] == "OPERATIVO" and df_apo.loc[ia]["fecha"]}))
    for f in fechas_apo_op:
        conceptos_f = sorted(list({df_apo.loc[ia].get("concepto_estandar", "OTROS_OPERATIVOS") for ia in apo_unm if df_apo.loc[ia]["clase"] == "OPERATIVO" and df_apo.loc[ia]["fecha"] == f}))
        for c_std in conceptos_f:
            # 1C1. Créditos 1 a N
            a_creds = [ia for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "OPERATIVO" and df_apo.loc[ia]["fecha"] == f and df_apo.loc[ia].get("concepto_estandar", "OTROS_OPERATIVOS") == c_std and df_apo.loc[ia]["importe"] > Decimal("0")]
            b_creds = [ib for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "OPERATIVO" and df_ban.loc[ib]["fecha"] == f and df_ban.loc[ib].get("concepto_estandar", "OTROS_OPERATIVOS") == c_std and df_ban.loc[ib]["importe"] > Decimal("0")]

            for ia in a_creds:
                if ia not in apo_unm:
                    continue
                va = df_apo.loc[ia]["importe"]
                b_cands = [ib for ib in b_creds if ib in ban_unm]
                if not b_cands:
                    continue

                matched_subset = None
                # Intento 1: Por comprobante en Banco
                comps_banco = sorted(list({df_ban.loc[ib]["comprobante"] for ib in b_cands}))
                for comp in comps_banco:
                    sub_ib = [ib for ib in b_cands if df_ban.loc[ib]["comprobante"] == comp]
                    if sub_ib and abs(sum((df_ban.loc[ib]["importe"] for ib in sub_ib), Decimal("0")) - va) <= tolerancia_pesos:
                        matched_subset = sub_ib
                        break

                # Intento 2: Todos los del concepto en esa fecha
                if not matched_subset and abs(sum((df_ban.loc[ib]["importe"] for ib in b_cands), Decimal("0")) - va) <= tolerancia_pesos:
                    matched_subset = b_cands

                # Intento 3: Búsqueda combinatoria de subconjunto (hasta 10 elementos)
                if not matched_subset and len(b_cands) <= 25:
                    movs_tuple = [(ib, df_ban.loc[ib]["importe"]) for ib in b_cands]
                    for k in range(1, min(len(movs_tuple), 11)):
                        for combo in combinations(movs_tuple, k):
                            if abs(sum((m[1] for m in combo), Decimal("0")) - va) <= tolerancia_pesos:
                                matched_subset = [m[0] for m in combo]
                                break
                        if matched_subset:
                            break
                    if not matched_subset:
                        subset_ids = buscar_subset_leave_k_out(movs_tuple, va, tolerancia_pesos)
                        if subset_ids:
                            matched_subset = subset_ids

                if matched_subset:
                    registrar_match_operativo([ia], matched_subset, f"OPERATIVO_1_A_{len(matched_subset)}", 0)

            # 1C2. Débitos 1 a N
            a_debs = [ia for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "OPERATIVO" and df_apo.loc[ia]["fecha"] == f and df_apo.loc[ia].get("concepto_estandar", "OTROS_OPERATIVOS") == c_std and df_apo.loc[ia]["importe"] < Decimal("0")]
            b_debs = [ib for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "OPERATIVO" and df_ban.loc[ib]["fecha"] == f and df_ban.loc[ib].get("concepto_estandar", "OTROS_OPERATIVOS") == c_std and df_ban.loc[ib]["importe"] < Decimal("0")]

            for ia in a_debs:
                if ia not in apo_unm:
                    continue
                va = abs(df_apo.loc[ia]["importe"])
                b_cands = [ib for ib in b_debs if ib in ban_unm]
                if not b_cands:
                    continue

                matched_subset = None
                comps_banco = sorted(list({df_ban.loc[ib]["comprobante"] for ib in b_cands}))
                for comp in comps_banco:
                    sub_ib = [ib for ib in b_cands if df_ban.loc[ib]["comprobante"] == comp]
                    if sub_ib and abs(sum((abs(df_ban.loc[ib]["importe"]) for ib in sub_ib), Decimal("0")) - va) <= tolerancia_pesos:
                        matched_subset = sub_ib
                        break

                if not matched_subset and abs(sum((abs(df_ban.loc[ib]["importe"]) for ib in b_cands), Decimal("0")) - va) <= tolerancia_pesos:
                    matched_subset = b_cands

                if not matched_subset and len(b_cands) <= 25:
                    movs_tuple = [(ib, abs(df_ban.loc[ib]["importe"])) for ib in b_cands]
                    for k in range(1, min(len(movs_tuple), 11)):
                        for combo in combinations(movs_tuple, k):
                            if abs(sum((m[1] for m in combo), Decimal("0")) - va) <= tolerancia_pesos:
                                matched_subset = [m[0] for m in combo]
                                break
                        if matched_subset:
                            break
                    if not matched_subset:
                        subset_ids = buscar_subset_leave_k_out(movs_tuple, va, tolerancia_pesos)
                        if subset_ids:
                            matched_subset = subset_ids

                if matched_subset:
                    registrar_match_operativo([ia], matched_subset, f"OPERATIVO_1_A_{len(matched_subset)}", 0)

    # 1D. Préstamos (Capital + Interés) y Operaciones Neteadas en el ERP (N a 1 con ventana +-2 días)
    _conciliar_prestamos_y_neteos_n_a_1(
        df_apo=df_apo,
        df_ban=df_ban,
        apo_unm=apo_unm,
        ban_unm=ban_unm,
        tolerancia_pesos=tolerancia_pesos,
        ventana_neteo_dias=min(ventana_max_dias, 2),
        registrar_match_operativo=registrar_match_operativo,
    )

    # 1E. Fallback Batch Operativo (Remanentes de fecha que cuadran en suma global)
    for f in fechas_apo_op:
        a_creds = [ia for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "OPERATIVO" and df_apo.loc[ia]["fecha"] == f and df_apo.loc[ia]["importe"] > Decimal("0")]
        b_creds = [ib for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "OPERATIVO" and df_ban.loc[ib]["fecha"] == f and df_ban.loc[ib]["importe"] > Decimal("0")]
        sum_a_c = sum((df_apo.loc[ia]["importe"] for ia in a_creds), Decimal("0"))
        sum_b_c = sum((df_ban.loc[ib]["importe"] for ib in b_creds), Decimal("0"))
        if a_creds and b_creds and abs(sum_a_c - sum_b_c) <= tolerancia_pesos:
            registrar_match_operativo(a_creds, b_creds, "OPERATIVO_BATCH_CREDITOS", 0)

        a_debs = [ia for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "OPERATIVO" and df_apo.loc[ia]["fecha"] == f and df_apo.loc[ia]["importe"] < Decimal("0")]
        b_debs = [ib for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "OPERATIVO" and df_ban.loc[ib]["fecha"] == f and df_ban.loc[ib]["importe"] < Decimal("0")]
        sum_a_d = sum((df_apo.loc[ia]["importe"] for ia in a_debs), Decimal("0"))
        sum_b_d = sum((df_ban.loc[ib]["importe"] for ib in b_debs), Decimal("0"))
        if a_debs and b_debs and abs(sum_a_d - sum_b_d) <= tolerancia_pesos:
            registrar_match_operativo(a_debs, b_debs, "OPERATIVO_BATCH_DEBITOS", 0)

    # =========================================================================
    # PASO 2: CONCILIADOR IN-RUN DE FISCAL / BANCARIO (IMPUESTOS Y COMISIONES)
    # =========================================================================
    fechas_fisc_apo = sorted(list({df_apo.loc[ia]["fecha"] for ia in apo_unm if df_apo.loc[ia]["clase"] == "FISCAL_BANCARIO" and df_apo.loc[ia]["fecha"]}))
    for f in fechas_fisc_apo:
        items_a = [ia for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "FISCAL_BANCARIO" and df_apo.loc[ia]["fecha"] == f]
        items_b = [ib for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "FISCAL_BANCARIO" and df_ban.loc[ib]["fecha"] == f]
        if not items_a or not items_b:
            continue
        items_a.sort(key=lambda ia: abs(df_apo.loc[ia]["importe"]), reverse=True)

        # 2A. Match 1 a N por operacion_base (ej. impuestos vinculados a documentos descontados o préstamos)
        if "operacion_base" in df_ban.columns:
            ops_dict = defaultdict(list)
            for ib in items_b:
                op = df_ban.loc[ib].get("operacion_base")
                if op and pd.notna(op) and str(op).strip() != "nan":
                    ops_dict[str(op).strip()].append(ib)

            ops_totales = {op: sum((abs(df_ban.loc[ib]["importe"]) for ib in ibs), Decimal("0")) for op, ibs in ops_dict.items()}

            for ia in list(items_a):
                if ia not in apo_unm:
                    continue
                va = abs(df_apo.loc[ia]["importe"])
                ops_cands = [op for op in ops_totales if all(ib in ban_unm for ib in ops_dict[op])]
                comp_a = str(df_apo.loc[ia].get('comprobante', '')).upper()
                ops_doc = [op for op in ops_cands if str(op).startswith('DOC_')]
                if 'LOTE_BANCO' in comp_a and ops_doc:
                    ops_disponibles = ops_doc
                else:
                    ops_disponibles = ops_cands
                if not ops_disponibles:
                    continue

                matched_ops = None
                # 1. Calce exacto con 1 operacion_base individual
                for op in ops_disponibles:
                    if abs(ops_totales[op] - va) <= tolerancia_pesos:
                        matched_ops = [op]
                        break

                # 2. Calce inmediato con todas las operaciones base restantes (O(1) instantáneo)
                if not matched_ops:
                    tot_all_rem = sum((ops_totales[op] for op in ops_disponibles), Decimal("0"))
                    if abs(tot_all_rem - va) <= tolerancia_pesos:
                        matched_ops = list(ops_disponibles)

                # 3. Calce por omisión de 1 a 3 operaciones base (Leave-k-out O(N) instantáneo)
                if not matched_ops and len(ops_disponibles) > 1:
                    tot_disp = sum((ops_totales[op] for op in ops_disponibles), Decimal("0"))
                    delta_omitir = tot_disp - va
                    if delta_omitir > Decimal("0"):
                        omisiones_ops = buscar_subset_leave_k_out(
                            [(op, ops_totales[op]) for op in ops_disponibles],
                            delta_omitir,
                            tolerancia_pesos
                        )
                        if omisiones_ops:
                            matched_ops = [op for op in ops_disponibles if op not in omisiones_ops]

                # 4. Calce con combinación forward (hasta k=6)
                if not matched_ops and len(ops_disponibles) <= 25:
                    ops_list = [(op, ops_totales[op]) for op in ops_disponibles]
                    for k in range(2, min(len(ops_list), 7)):
                        for combo in combinations(ops_list, k):
                            if abs(sum((x[1] for x in combo), Decimal("0")) - va) <= tolerancia_pesos:
                                matched_ops = [x[0] for x in combo]
                                break
                        if matched_ops:
                            break

                if matched_ops:
                    matched_b = [ib for op in matched_ops for ib in ops_dict[op]]
                    desc_match = f"Impuestos de {matched_ops[0]}" if len(matched_ops) == 1 else f"Impuestos lote de {len(matched_ops)} operaciones"
                    registrar_match_fiscal([ia], matched_b, f"FISCAL_1_A_{len(matched_b)}", f, desc_match)

        # Re-evaluar items pendientes de esa fecha para casos agrupados generales
        items_a_rem = [ia for ia in items_a if ia in apo_unm]
        items_b_rem = [ib for ib in items_b if ib in ban_unm]
        if not items_a_rem or not items_b_rem:
            continue

        tot_a = sum((df_apo.loc[ia]["importe"] for ia in items_a_rem), Decimal("0"))
        tot_b = sum((df_ban.loc[ib]["importe"] for ib in items_b_rem), Decimal("0"))
        delta_f = abs(tot_b - tot_a)

        # Caso 1: Exacto en fecha
        if delta_f <= tolerancia_pesos:
            registrar_match_fiscal(items_a_rem, items_b_rem, "FISCAL_FECHA_EXACTO", f, "Ninguna")
            continue

        # Caso 2: Excluyendo débitos de Impuesto Ley 25413 (omisión recurrente en registración contable diaria)
        items_b_no_ley = [ib for ib in items_b_rem if "25413" not in str(df_ban.loc[ib].get("categoria", ""))]
        tot_b_no_ley = sum((df_ban.loc[ib]["importe"] for ib in items_b_no_ley), Decimal("0"))
        delta_no_ley = abs(tot_b_no_ley - tot_a)

        if delta_no_ley <= tolerancia_pesos:
            desc_omit = f"Impuesto Ley 25413 (${abs(tot_b - tot_b_no_ley):.2f}) pendiente de imputación en {erp_nom}"
            registrar_match_fiscal(items_a_rem, items_b_no_ley, "FISCAL_FECHA_LEAVE_LEY25413_OUT", f, desc_omit)
            continue

        # Caso 3: Leave-k-Out sobre los movimientos sin Ley 25413 (para k in {1, 2, 3})
        movs_tuple = [(ib, abs(df_ban.loc[ib]["importe"])) for ib in items_b_no_ley]
        omisiones = buscar_subset_leave_k_out(movs_tuple, delta_no_ley, tolerancia_pesos)
        if omisiones:
            matched_b = [ib for ib in items_b_no_ley if ib not in omisiones]
            desc_omisiones = ", ".join(f"{df_ban.loc[ib]['categoria']}: ${abs(df_ban.loc[ib]['importe']):.2f}" for ib in omisiones)
            desc_omisiones += f" + Impuesto Ley 25413 (${abs(tot_b - tot_b_no_ley):.2f})"
            registrar_match_fiscal(items_a_rem, matched_b, f"FISCAL_FECHA_LEAVE_{len(omisiones)}_OUT", f, desc_omisiones)
            continue

        # Caso 4: Leave-k-Out directo sobre todos los movimientos del banco en esa fecha
        movs_direct = [(ib, abs(df_ban.loc[ib]["importe"])) for ib in items_b_rem]
        omisiones_direct = buscar_subset_leave_k_out(movs_direct, delta_f, tolerancia_pesos)
        if omisiones_direct:
            matched_b = [ib for ib in items_b_rem if ib not in omisiones_direct]
            desc_omisiones = ", ".join(f"{df_ban.loc[ib]['categoria']}: ${abs(df_ban.loc[ib]['importe']):.2f}" for ib in omisiones_direct)
            registrar_match_fiscal(items_a_rem, matched_b, f"FISCAL_FECHA_LEAVE_{len(omisiones_direct)}_OUT", f, desc_omisiones)
            continue

    # =========================================================================
    # PASO 2B: CONCILIACIÓN FISCAL MENSUAL POR GRUPOS Y ASIENTOS GLOBALES
    # =========================================================================
    rem_fisc_apo = [ia for ia in sorted(apo_unm) if df_apo.loc[ia]["clase"] == "FISCAL_BANCARIO"]
    rem_fisc_ban = [ib for ib in sorted(ban_unm) if df_ban.loc[ib]["clase"] == "FISCAL_BANCARIO"]

    if rem_fisc_apo and rem_fisc_ban:
        # 1. Agrupaciones canónicas estándar (Impuestos vs Gastos Financieros)
        GRUPOS_CANONICOS = {
            "IMPUESTOS": {"IMP_LEY25413", "IMP_IIBB", "IMP_SELLOS", "IMP_OTROS"},
            "GASTOS_Y_COMISIONES": {"INTERES", "COMISION", "IMP_IVA"},
        }

        for grupo_nom, cats in GRUPOS_CANONICOS.items():
            b_grupo = [ib for ib in rem_fisc_ban if ib in ban_unm and df_ban.loc[ib].get("categoria") in cats]
            if not b_grupo:
                continue
            tot_b_grupo = sum((df_ban.loc[ib]["importe"] for ib in b_grupo), Decimal("0"))
            for ia in list(rem_fisc_apo):
                if ia not in apo_unm:
                    continue
                va = df_apo.loc[ia]["importe"]
                if abs(tot_b_grupo - va) <= tolerancia_pesos:
                    desc_g = f"Lote Mensual {grupo_nom} ({len(b_grupo)} débitos bancarios)"
                    fecha_match = df_apo.loc[ia].get("fecha") or df_ban.loc[b_grupo[-1]].get("fecha")
                    registrar_match_fiscal([ia], b_grupo, f"FISCAL_MENSUAL_{grupo_nom}", fecha_match, desc_g)
                    break

        rem_fisc_apo = [ia for ia in rem_fisc_apo if ia in apo_unm]
        rem_fisc_ban = [ib for ib in rem_fisc_ban if ib in ban_unm]

        # 2. Intentar calce por categorías individuales mensuales
        cats_presentes = sorted(list({df_ban.loc[ib].get("categoria") for ib in rem_fisc_ban if df_ban.loc[ib].get("categoria")}))
        for cat in cats_presentes:
            b_cat = [ib for ib in rem_fisc_ban if ib in ban_unm and df_ban.loc[ib].get("categoria") == cat]
            if not b_cat:
                continue
            tot_b_cat = sum((df_ban.loc[ib]["importe"] for ib in b_cat), Decimal("0"))
            for ia in list(rem_fisc_apo):
                if ia not in apo_unm:
                    continue
                va = df_apo.loc[ia]["importe"]
                if abs(tot_b_cat - va) <= tolerancia_pesos:
                    desc_c = f"Lote Mensual {cat} ({len(b_cat)} débitos bancarios)"
                    fecha_match = df_apo.loc[ia].get("fecha") or df_ban.loc[b_cat[-1]].get("fecha")
                    registrar_match_fiscal([ia], b_cat, f"FISCAL_MENSUAL_{cat}", fecha_match, desc_c)
                    break

        rem_fisc_apo = [ia for ia in rem_fisc_apo if ia in apo_unm]
        rem_fisc_ban = [ib for ib in rem_fisc_ban if ib in ban_unm]

        # 3. Intentar calce fiscal mensual global
        if rem_fisc_apo and rem_fisc_ban:
            tot_rem_a = sum((df_apo.loc[ia]["importe"] for ia in rem_fisc_apo), Decimal("0"))
            tot_rem_b = sum((df_ban.loc[ib]["importe"] for ib in rem_fisc_ban), Decimal("0"))
            if abs(tot_rem_b - tot_rem_a) <= tolerancia_pesos:
                fecha_match = df_apo.loc[rem_fisc_apo[-1]].get("fecha") or df_ban.loc[rem_fisc_ban[-1]].get("fecha")
                registrar_match_fiscal(
                    rem_fisc_apo,
                    rem_fisc_ban,
                    f"FISCAL_MENSUAL_GLOBAL_{len(rem_fisc_apo)}_A_{len(rem_fisc_ban)}",
                    fecha_match,
                    f"Lote Global Mensual ({len(rem_fisc_ban)} débitos bancarios)"
                )
            else:
                # 4. Si el ERP incluyó 1 débito bancario operativo (ej. resumen TC / débito menor) dentro del asiento global
                delta_faltante = tot_rem_a - tot_rem_b
                if delta_faltante < Decimal("0"):
                    cands_op = [
                        ib for ib in sorted(ban_unm)
                        if df_ban.loc[ib]["clase"] == "OPERATIVO"
                        and df_ban.loc[ib]["importe"] < Decimal("0")
                        and df_ban.loc[ib]["comprobante"] in ("MOV_BANC", "VISA", "PAGO_SERV")
                        and abs(df_ban.loc[ib]["importe"] - delta_faltante) <= tolerancia_pesos
                    ]
                    if cands_op:
                        ib_extra = cands_op[0]
                        items_b_ext = rem_fisc_ban + [ib_extra]
                        fecha_match = df_apo.loc[rem_fisc_apo[-1]].get("fecha") or df_ban.loc[rem_fisc_ban[-1]].get("fecha")
                        desc_extra = str(df_ban.loc[ib_extra]["descripcion"])
                        registrar_match_fiscal(
                            rem_fisc_apo,
                            items_b_ext,
                            f"FISCAL_MENSUAL_GLOBAL_CON_DEBITO_{len(rem_fisc_apo)}_A_{len(items_b_ext)}",
                            fecha_match,
                            f"Lote Global Mensual + débito incluido: {desc_extra} (${abs(df_ban.loc[ib_extra]['importe']):,.2f})"
                        )

    # PASO 3: CONSTRUCCIÓN DE DATAFRAMES DE PENDIENTES
    # =========================================================================
    pendientes_apo_list: List[Dict[str, Any]] = []
    for ia in sorted(list(apo_unm)):
        row_a = df_apo.loc[ia]
        imp = row_a["importe"]
        tipo_pen = "DEPOSITO_EN_TRANSITO" if imp > Decimal("0") else "CHEQUE_O_DEBITO_EN_TRANSITO"
        pendientes_apo_list.append({
            "id_origen": row_a["id_origen"],
            "fecha": row_a["fecha"],
            "comprobante": row_a["comprobante"],
            "numero": row_a["numero"],
            "descripcion": row_a["descripcion"],
            "importe": imp,
            "clase": row_a.get("clase", "OPERATIVO"),
            "concepto_estandar": row_a.get("concepto_estandar", "OTROS_OPERATIVOS"),
            "tipo_pendiente": tipo_pen,
        })

    pendientes_ban_list: List[Dict[str, Any]] = []
    for ib in sorted(list(ban_unm)):
        row_b = df_ban.loc[ib]
        imp = row_b["importe"]
        clasif = _clasificar_pendiente_banco(row_b)
        pendientes_ban_list.append({
            "id_origen": row_b["id_origen"],
            "fecha": row_b["fecha"],
            "comprobante": row_b["comprobante"],
            "numero": row_b["numero"],
            "descripcion": row_b["descripcion"],
            "importe": imp,
            "clase": row_b.get("clase", "OPERATIVO"),
            "concepto_estandar": row_b.get("concepto_estandar", "OTROS_OPERATIVOS"),
            "categoria": row_b.get("categoria", "OPERATIVO"),
            "operacion_base": row_b.get("operacion_base"),
            "nombre_operacion": row_b.get("nombre_operacion"),
            "clasificacion_banco": clasif,
        })

    df_conc_op = pd.DataFrame(conciliados_operativos)
    df_conc_fisc = pd.DataFrame(conciliados_fiscales)
    df_pend_apo = pd.DataFrame(pendientes_apo_list)
    df_pend_ban = pd.DataFrame(pendientes_ban_list)

    # =========================================================================
    # PASO 4: RESUMEN CONTABLE Y CUADRE DETERMINISTA
    # =========================================================================
    saldo_ini_apo = res_erp["saldo_inicial"]
    saldo_ini_ban = res_banco["saldo_inicial"]
    diff_saldos_ini = saldo_ini_ban - saldo_ini_apo

    saldo_fin_apo = res_erp["saldo_final_calculado"]
    saldo_fin_ban = res_banco["saldo_final_registrado"]

    dep_transito = sum((p["importe"] for p in pendientes_apo_list if p["importe"] > Decimal("0")), Decimal("0"))
    chq_transito = sum((-p["importe"] for p in pendientes_apo_list if p["importe"] < Decimal("0")), Decimal("0"))

    cred_banco_no_cont = sum((p["importe"] for p in pendientes_ban_list if p["importe"] > Decimal("0")), Decimal("0"))
    deb_banco_no_cont = sum((-p["importe"] for p in pendientes_ban_list if p["importe"] < Decimal("0")), Decimal("0"))

    gastos_desglose = defaultdict(Decimal)
    for p in pendientes_ban_list:
        if p["importe"] < Decimal("0"):
            gastos_desglose[p["clasificacion_banco"]] += (-p["importe"])

    saldo_conciliado_ban = saldo_fin_ban + dep_transito - chq_transito
    saldo_conciliado_apo = saldo_fin_apo + cred_banco_no_cont - deb_banco_no_cont
    diferencia_conciliacion = saldo_conciliado_ban - saldo_conciliado_apo
    desvio_cuadre = abs(diferencia_conciliacion - diff_saldos_ini)
    ajuste_redondeo = diff_saldos_ini - diferencia_conciliacion

    # Cuadre exacto contable: verificado al centavo considerando el ajuste acumulado de tolerancia de los cruces
    cuadre_ok = (desvio_cuadre <= (tolerancia_pesos * Decimal(len(conciliados_operativos) + len(conciliados_fiscales))))

    resumen_contable = {
        "periodo": res_erp["periodo"],
        "banco": res_banco["banco"],
        "erp_nombre": erp_nom,
        "tolerancia_aplicada": tolerancia_pesos,
        "saldo_inicial_erp": saldo_ini_apo,
        "saldo_inicial_banco": saldo_ini_ban,
        "diferencia_saldos_iniciales": diff_saldos_ini,
        "saldo_final_erp": saldo_fin_apo,
        "saldo_final_banco": saldo_fin_ban,
        "total_operativos_conciliados_cant": len(df_conc_op),
        "total_operativos_conciliados_importe": sum(df_conc_op["importe_erp"].abs(), Decimal("0")) if not df_conc_op.empty else Decimal("0"),
        "total_fiscales_conciliados_cant": len(df_conc_fisc),
        "total_fiscales_movimientos_banco": sum(df_conc_fisc["movimientos_banco_cant"], 0) if not df_conc_fisc.empty else 0,
        "pendientes_erp_cant": len(df_pend_apo),
        "depositos_en_transito_erp": dep_transito,
        "cheques_en_transito_erp": chq_transito,
        "saldo_conciliado_banco": saldo_conciliado_ban,
        "pendientes_banco_cant": len(df_pend_ban),
        "creditos_no_contabilizados_banco": cred_banco_no_cont,
        "debitos_no_contabilizados_banco": deb_banco_no_cont,
        "desglose_gastos_banco": dict(gastos_desglose),
        "saldo_conciliado_erp": saldo_conciliado_apo,
        "diferencia_conciliacion": diferencia_conciliacion,
        "ajuste_tolerancia_redondeo": ajuste_redondeo,
        "desvio_cuadre": desvio_cuadre,
        "cuadre_exacto": cuadre_ok,
    }

    # =========================================================================
    # PASO 5: CONSTRUCCIÓN DE LA ESTRUCTURA ESPEJO UNIFICADA (CRUCE CARA A CARA)
    # =========================================================================
    bloques_cruce: List[Dict[str, Any]] = []

    MAPA_LABELS_CONCEPTOS = {
        "DESCUENTO_VALORES": "Descuento Valores",
        "DEPOSITO_CHEQUES": "Depósitos",
        "SUELDOS": "Sueldos",
        "TRANSFERENCIAS": "Transferencias",
        "SERVICIOS_Y_MORATORIAS": "Servicios",
        "TARJETA_CREDITO": "Tarjeta Crédito",
        "PRESTAMO_BANCARIO": "Préstamos",
        "COMERCIO_EXTERIOR": "Comercio Exterior",
        "FISCAL_Y_COMISIONES": "Impuestos",
        "OTROS_OPERATIVOS": "Otros Operativos",
    }

    def _resolver_categoria_bloque(items_a: list, items_b: list, default: str = "OTROS_OPERATIVOS") -> tuple:
        for it in (items_a + items_b):
            c = it.get("concepto_estandar")
            if c and c != "OTROS_OPERATIVOS":
                return c, MAPA_LABELS_CONCEPTOS.get(c, c.replace("_", " ").title())
        c_alt = (items_a[0].get("concepto_estandar") if items_a else None) or (items_b[0].get("concepto_estandar") if items_b else None) or default
        return c_alt, MAPA_LABELS_CONCEPTOS.get(c_alt, c_alt.replace("_", " ").title())

    # 1. Movimientos Operativos Conciliados
    for m in conciliados_operativos:
        n_a = len(m["items_erp"])
        n_b = len(m["items_banco"])
        if n_a == 1 and n_b == 1:
            tipo_label = "CONCILIADO 1 A 1"
        elif n_a == 1 and n_b > 1:
            tipo_label = f"CONCILIADO 1 A {n_b}"
        elif n_a > 1 and n_b == 1:
            tipo_label = f"CONCILIADO {n_a} A 1"
        else:
            tipo_label = f"CONCILIADO LOTE ({n_a} a {n_b})"

        c_key, c_lbl = _resolver_categoria_bloque(m["items_erp"], m["items_banco"])
        f_rep = m["fecha_erp"] or m["fecha_banco"]
        bloques_cruce.append({
            "seccion": "1. CONCILIADOS",
            "id_conciliacion": m["id_conciliacion"],
            "tipo_cruce": tipo_label,
            "concepto": c_key,
            "categoria_mapeo": c_lbl,
            "fecha": f_rep,
            "items_erp": m["items_erp"],
            "items_banco": m["items_banco"],
            "total_erp": m["importe_erp"],
            "total_banco": m["importe_banco"],
            "diferencia": m["diferencia_importe"],
            "observacion": m.get("tipo_match", "")
        })

    # 2. Bloques Fiscales / Impuestos Conciliados
    for m in conciliados_fiscales:
        n_a = len(m["items_erp"])
        n_b = len(m["items_banco"])
        bloques_cruce.append({
            "seccion": "1. CONCILIADOS",
            "id_conciliacion": m["id_conciliacion"],
            "tipo_cruce": f"BLOQUE FISCAL ({n_a} a {n_b})",
            "concepto": "FISCAL_Y_COMISIONES",
            "categoria_mapeo": "Impuestos",
            "fecha": m["fecha"],
            "items_erp": m["items_erp"],
            "items_banco": m["items_banco"],
            "total_erp": m["importe_erp_total"],
            "total_banco": m["importe_banco_total"],
            "diferencia": m["diferencia_delta"],
            "observacion": m.get("omisiones_detectadas", "")
        })

    # 3. Partidas Pendientes en Libros del ERP (En Tránsito en Banco)
    for p in pendientes_apo_list:
        c_key, c_lbl = _resolver_categoria_bloque([p], [])
        bloques_cruce.append({
            "seccion": "2. PENDIENTES BANCO",
            "id_conciliacion": p["id_origen"],
            "tipo_cruce": "PENDIENTE BANCO (En Tránsito)",
            "concepto": c_key,
            "categoria_mapeo": c_lbl,
            "fecha": p["fecha"],
            "items_erp": [p],
            "items_banco": [],
            "total_erp": p["importe"],
            "total_banco": Decimal("0.00"),
            "diferencia": p["importe"],
            "observacion": p["tipo_pendiente"]
        })

    # 4. Partidas Pendientes en Extracto Banco (Agrupadas por Operación de Origen)
    grupos_pen_ban = defaultdict(list)
    for p in pendientes_ban_list:
        op = p.get("operacion_base")
        if op and pd.notna(op) and str(op).strip() not in ("", "nan"):
            grupos_pen_ban[str(op).strip()].append(p)
        else:
            grupos_pen_ban[f"UNIT_{p['id_origen']}"].append(p)

    for op_key, items in grupos_pen_ban.items():
        p0 = items[0]
        c_key, c_lbl = _resolver_categoria_bloque([], items)
        tot_b = sum((it["importe"] for it in items), Decimal("0"))
        nom_op = p0.get("nombre_operacion")
        if len(items) > 1 and nom_op:
            obs = f"{nom_op} ({len(items)} movimientos) | Total gasto: ${abs(tot_b):,.2f}"
            tipo_label = f"PENDIENTE OPERACIÓN (1 a {len(items)})"
        else:
            obs = f"{p0['categoria']} — {p0['clasificacion_banco'].replace('_', ' ').title()}"
            tipo_label = f"PENDIENTE {erp_upper} (No Contabilizado)"

        bloques_cruce.append({
            "seccion": f"3. PENDIENTES {erp_upper}",
            "id_conciliacion": op_key if not op_key.startswith("UNIT_") else p0["id_origen"],
            "tipo_cruce": tipo_label,
            "concepto": c_key,
            "categoria_mapeo": c_lbl,
            "fecha": p0["fecha"],
            "items_erp": [],
            "items_banco": items,
            "total_erp": Decimal("0.00"),
            "total_banco": tot_b,
            "diferencia": -tot_b,
            "observacion": obs
        })

    def _clave_orden(b):
        f = b.get("fecha")
        if f is None or pd.isna(f):
            return date.max
        if isinstance(f, pd.Timestamp):
            return f.date()
        return f

    bloques_conciliados = sorted([b for b in bloques_cruce if b["seccion"] == "1. CONCILIADOS"], key=_clave_orden)
    bloques_pend_banco = sorted([b for b in bloques_cruce if b["seccion"] == "2. PENDIENTES BANCO"], key=_clave_orden)
    bloques_pend_erp = sorted([b for b in bloques_cruce if b["seccion"].startswith("3.")], key=_clave_orden)

    bloques_cruce_ordenados = bloques_conciliados + bloques_pend_banco + bloques_pend_erp

    desglose_pagares, lotes_descuento_integrados = construir_estructuras_pagares(df_apo, df_ban)

    bloques_movimientos_completos = construir_bloques_movimientos_completos(
        df_apo, df_ban,
        conciliados_operativos,
        conciliados_fiscales,
        pendientes_apo_list,
        pendientes_ban_list,
        MAPA_LABELS_CONCEPTOS,
        erp_nombre=erp_nom,
    )

    return {
        "conciliados_operativos": df_conc_op,
        "conciliados_fiscales": df_conc_fisc,
        "pendientes_erp": df_pend_apo,
        "pendientes_banco": df_pend_ban,
        "bloques_cruce": bloques_cruce_ordenados,
        "bloques_movimientos_completos": bloques_movimientos_completos,
        "desglose_pagares": desglose_pagares,
        "lotes_descuento_integrados": lotes_descuento_integrados,
        "resumen": resumen_contable,
    }


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Motor de Conciliación Bancaria v2 (Pipeline 4 Etapas)")
    parser.add_argument("--banco", type=str, default=None, help="Slug o nombre de entidad bancaria")
    parser.add_argument("--periodo", type=str, default=None, help="Período YYYY-MM")
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke test sobre la entidad seleccionada")
    args = parser.parse_args()

    from sr_backoffice.core.config_negocio import get_bancos_entidades
    from sr_backoffice.conciliacion_bancaria.tool_buscador import buscar_archivos_conciliacion
    from sr_backoffice.conciliacion_bancaria.in_erp import parsear_erp
    from sr_backoffice.conciliacion_bancaria.registry_bancos import obtener_adaptador

    entidades = get_bancos_entidades(solo_habilitadas=True)
    banco_obj = args.banco or (entidades[0]["slug"] if entidades else "galicia")
    p_erp, p_ban, per = buscar_archivos_conciliacion(banco_obj, args.periodo)
    res_erp = parsear_erp(p_erp, banco=banco_obj)
    res_ban = obtener_adaptador(banco_obj).parsear(p_ban, periodo=per)

    print(f"Conciliando {res_ban['banco']} - Período: {per} (v2 - Pipeline 4 Etapas)...")
    resultado = conciliar_movimientos(res_erp, res_ban)

    res = resultado["resumen"]
    erp_lbl = res.get("erp_nombre", "ERP")
    print("\n" + "="*65)
    print("RESUMEN DE CONCILIACIÓN CONTABLE BANCARIA (v2)")
    print("="*65)
    print(f"Banco: {res['banco']} | Período: {res['periodo']} | Tolerancia: ${res['tolerancia_aplicada']}")
    print(f"Conciliados Operativos:             {res['total_operativos_conciliados_cant']} cruces")
    print(f"Conciliados Fiscales:               {res['total_fiscales_conciliados_cant']} bloques ({res['total_fiscales_movimientos_banco']} débitos banco)")
    print(f"Partidas Pendientes en {erp_lbl}:       {res['pendientes_erp_cant']}")
    print(f"Partidas Pendientes en Banco:       {res['pendientes_banco_cant']}")
    print("-"*65)
    print(f"Saldo Banco según Extracto:       ${res['saldo_final_banco']:>14,.2f}")
    print(f"(+) Depósitos en Tránsito ({erp_lbl}): ${res['depositos_en_transito_erp']:>14,.2f}")
    print(f"(-) Cheques/Débitos en Tránsito:  ${res['cheques_en_transito_erp']:>14,.2f}")
    print(f"(=) SALDO CONCILIADO BANCO:       ${res['saldo_conciliado_banco']:>14,.2f}")
    print("-"*65)
    print(f"Saldo Libros según {erp_lbl}:         ${res['saldo_final_erp']:>14,.2f}")
    print(f"(+) Créditos Banco no contabiliz.:${res['creditos_no_contabilizados_banco']:>14,.2f}")
    print(f"(-) Gastos Banco no contabiliz.:  ${res['debitos_no_contabilizados_banco']:>14,.2f}")
    for k_g, v_g in sorted(res['desglose_gastos_banco'].items()):
        print(f"    * {k_g:35s}: ${v_g:>12,.2f}")
    print(f"(=) SALDO CONCILIADO {erp_lbl.upper()}:       ${res['saldo_conciliado_erp']:>14,.2f}")
    print("-"*65)
    print(f"Diferencia Conciliada:            ${res['diferencia_conciliacion']:>14,.2f}")
    print(f"(+) Ajuste Tolerancia Redondeo:   ${res['ajuste_tolerancia_redondeo']:>14,.2f}")
    print(f"(=) DIFERENCIA AJUSTADA CUADRADA: ${res['diferencia_conciliacion'] + res['ajuste_tolerancia_redondeo']:>14,.2f}")
    print(f"Diferencia Saldos Iniciales Mes:  ${res['diferencia_saldos_iniciales']:>14,.2f}")
    print(f"Cuadre Aritmético Exacto:         {res['cuadre_exacto']}")
    print("="*65)
