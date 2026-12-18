"""
subdiarios_iva/proc_ventas_arca.py
Fachada pública para Conciliación de Subdiario IVA Ventas (ARCA vs ERP).
Delega el descubrimiento/lectura a `in_insumos.py`, el cruce en 3 niveles a
`proc_motor_iva.py` y la generación Excel Opción A a `out_reporte_iva.py`.
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from sr_backoffice.core.paths import get_path
from sr_backoffice.subdiarios_iva.in_insumos import (
    buscar_insumos_subdiario,
    erp_nombre_y_prefijos,
    extraer_periodo_de_nombre,
    leer_arca_unificado,
    leer_erp_unificado,
    listar_periodos_en_rango,
)
from sr_backoffice.subdiarios_iva.out_reporte_iva import (
    generar_excel_mensual,
    generar_excel_rango,
)
from sr_backoffice.subdiarios_iva.proc_motor_iva import (
    TOLERANCIA_DEFAULT,
    conciliar_periodo,
    conciliar_rango,
)


# ==============================================================================
# ALIASES RETROCOMPATIBLES
# ==============================================================================


def buscar_archivos_entrada_ventas(
    dir_erp: Union[str, Path],
    dir_arca: Union[str, Path],
    mes: Optional[str] = None,
    anio: Optional[str] = None,
) -> Tuple[Optional[Path], Optional[Path], Optional[str], Optional[str]]:
    """Busca recursivamente los insumos de Ventas (ERP y ARCA)."""
    return buscar_insumos_subdiario("ventas", dir_erp, dir_arca, mes=mes, anio=anio)


def leer_arca_ventas(file_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """Lee Mis Comprobantes Emitidos de ARCA en precisión `Decimal` exacta."""
    return leer_arca_unificado(file_path, tipo_libro="ventas")


def leer_erp_ventas(file_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """Lee Libro IVA Ventas del ERP en precisión `Decimal` exacta."""
    return leer_erp_unificado(file_path, tipo_libro="ventas")


def ejecutar_matcheo_ventas(
    arca_list: List[Dict[str, Any]],
    erp_list: List[Dict[str, Any]],
    tolerancia: Decimal = TOLERANCIA_DEFAULT,
) -> Dict[str, Any]:
    """Ejecuta el cruce jerárquico unificado de 3 niveles para Ventas."""
    erp_nombre, _ = erp_nombre_y_prefijos()
    return conciliar_periodo(
        arca_list,
        erp_list,
        tipo_libro="ventas",
        tolerancia=tolerancia,
        erp_nombre=erp_nombre,
    )


def generar_excel_resultado_ventas(
    resultados: Dict[str, Any],
    dir_salida: Union[str, Path],
    mes_det: Optional[str],
    anio_det: Optional[str],
    total_arca_count: int = 0,
    total_erp_count: int = 0,
) -> Path:
    """Genera el reporte Excel mensual de 3 solapas (Opción A) para Ventas."""
    del total_arca_count, total_erp_count
    erp_nombre, _ = erp_nombre_y_prefijos()
    return generar_excel_mensual(
        resultados,
        dir_salida=dir_salida,
        tipo_libro="ventas",
        mes=mes_det,
        anio=anio_det,
        erp_nombre=erp_nombre,
    )


def generar_excel_rango_ventas(
    resultado_rango: Dict[str, Any],
    dir_salida: Union[str, Path],
    periodo_desde: str,
    periodo_hasta: str,
) -> Path:
    """Genera el reporte Excel consolidado Multi-Período para Ventas."""
    erp_nombre, _ = erp_nombre_y_prefijos()
    return generar_excel_rango(
        resultado_rango,
        dir_salida=dir_salida,
        tipo_libro="ventas",
        periodo_desde=periodo_desde,
        periodo_hasta=periodo_hasta,
        erp_nombre=erp_nombre,
    )


# ==============================================================================
# ORQUESTADORES PÚBLICOS (MES INDIVIDUAL + RANGO MULTI-PERÍODO)
# ==============================================================================


def conciliar_subdiario_ventas(
    mes: Optional[str] = None,
    anio: Optional[str] = None,
    tolerancia: Decimal = TOLERANCIA_DEFAULT,
) -> bool:
    """Ejecuta la conciliación mensual de Subdiario IVA Ventas (ARCA vs ERP)."""
    erp_nombre, _ = erp_nombre_y_prefijos()
    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
    dir_salida = get_path("subdiarios_iva", "2_Resultados/ventas")

    print("=" * 68)
    print(f"  CONCILIACIÓN SUBDIARIO IVA VENTAS — ARCA vs {erp_nombre}")
    print("=" * 68)

    file_erp, file_arca, mes_det, anio_det = buscar_archivos_entrada_ventas(
        dir_erp, dir_arca, mes=mes, anio=anio
    )
    if not file_erp or not file_arca:
        return False

    print(f"  Período: {mes_det}/{anio_det}")
    print(f"  ARCA:    {file_arca.name}")
    print(f"  {erp_nombre}: {file_erp.name}")

    arca_list = leer_arca_unificado(file_arca, tipo_libro="ventas")
    erp_list = leer_erp_unificado(file_erp, tipo_libro="ventas")

    resultado = conciliar_periodo(
        arca_list,
        erp_list,
        tipo_libro="ventas",
        tolerancia=tolerancia,
        erp_nombre=erp_nombre,
    )
    res = resultado["resumen"]
    print(
        f"  [OK] Exactos: {res['cant_exactos']} | Alertas: {res['cant_alertas']} | "
        f"Dif. Montos: {res['cant_dif_montos']} | Solo ARCA: {res['cant_solo_arca']} | "
        f"Solo {erp_nombre}: {res['cant_solo_erp']}"
    )

    ruta_out = generar_excel_mensual(
        resultado,
        dir_salida=dir_salida,
        tipo_libro="ventas",
        mes=mes_det,
        anio=anio_det,
        erp_nombre=erp_nombre,
    )
    print(f"  [OK] Reporte generado: {ruta_out}")
    return True


def conciliar_rango_ventas(
    mes_desde: Union[str, int],
    anio_desde: Union[str, int],
    mes_hasta: Union[str, int],
    anio_hasta: Union[str, int],
    tolerancia: Decimal = TOLERANCIA_DEFAULT,
) -> bool:
    """
    Ejecuta la conciliación consolidada de Subdiario IVA Ventas para un rango
    de meses con cruce inter-período automático (`[ALERTA MES]`).
    """
    erp_nombre, _ = erp_nombre_y_prefijos()
    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
    dir_salida = get_path("subdiarios_iva", "2_Resultados/ventas")

    periodos = listar_periodos_en_rango(mes_desde, anio_desde, mes_hasta, anio_hasta)
    if not periodos:
        print(
            f"[ERROR] Rango de períodos inválido: {mes_desde}/{anio_desde} a {mes_hasta}/{anio_hasta}."
        )
        return False

    print("=" * 68)
    print(f"  CONCILIACIÓN RANGO SUBDIARIO IVA VENTAS — ARCA vs {erp_nombre}")
    print("=" * 68)

    periodos_datos: List[Tuple[str, List[Dict[str, Any]], List[Dict[str, Any]]]] = []
    for m_str, a_str in periodos:
        f_erp, f_arca, _, _ = buscar_archivos_entrada_ventas(dir_erp, dir_arca, mes=m_str, anio=a_str)
        if not f_erp or not f_arca:
            print(f"  [AVISO] Se omite {m_str}/{a_str} por insumos incompletos.")
            continue
        arca_list = leer_arca_unificado(f_arca, tipo_libro="ventas")
        erp_list = leer_erp_unificado(f_erp, tipo_libro="ventas")
        periodos_datos.append((f"{a_str}_{m_str}", arca_list, erp_list))
        print(f"  [+] {a_str}_{m_str}: ARCA={len(arca_list)} | {erp_nombre}={len(erp_list)}")

    if not periodos_datos:
        print("[ERROR] No se encontraron pares completos ARCA + ERP en el rango solicitado.")
        return False

    resultado_rango = conciliar_rango(
        periodos_datos,
        tipo_libro="ventas",
        tolerancia=tolerancia,
        erp_nombre=erp_nombre,
    )
    rc = resultado_rango["resumen_consolidado"]
    print(
        f"  [OK] Rango ({len(periodos_datos)} meses): Exactos={rc['cant_exactos']} | "
        f"Alertas={rc['cant_alertas']} (Inter-Período={rc['cant_interperiodo']}) | "
        f"Dif.Montos={rc['cant_dif_montos']} | Solo ARCA={rc['cant_solo_arca']} | "
        f"Solo {erp_nombre}={rc['cant_solo_erp']}"
    )

    p_desde = f"{str(anio_desde).strip()}_{str(mes_desde).zfill(2)}"
    p_hasta = f"{str(anio_hasta).strip()}_{str(mes_hasta).zfill(2)}"
    ruta_out = generar_excel_rango(
        resultado_rango,
        dir_salida=dir_salida,
        tipo_libro="ventas",
        periodo_desde=p_desde,
        periodo_hasta=p_hasta,
        erp_nombre=erp_nombre,
    )
    print(f"  [OK] Reporte rango generado: {ruta_out}")
    return True


def main() -> int:
    parser = argparse.ArgumentParser(description="Conciliación Subdiario IVA Ventas (ARCA vs ERP)")
    parser.add_argument("--mes", help="Mes individual (MM)")
    parser.add_argument("--anio", help="Año individual (AAAA)")
    parser.add_argument("--mes-desde", help="Mes inicio de rango (MM)")
    parser.add_argument("--anio-desde", help="Año inicio de rango (AAAA)")
    parser.add_argument("--mes-hasta", help="Mes fin de rango (MM)")
    parser.add_argument("--anio-hasta", help="Año fin de rango (AAAA)")
    args = parser.parse_args()

    if args.mes_desde and args.anio_desde and args.mes_hasta and args.anio_hasta:
        ok = conciliar_rango_ventas(args.mes_desde, args.anio_desde, args.mes_hasta, args.anio_hasta)
    else:
        ok = conciliar_subdiario_ventas(mes=args.mes, anio=args.anio)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
