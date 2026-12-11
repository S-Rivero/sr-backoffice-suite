"""
analytics_ecommerce/run_ingresos.py
-----------------------------------
Orquestador CLI del pipeline completo de Análisis de Ingresos E-Commerce
(equivalente a `sv_pipeline_ingresos.bat`).

Ejecuta secuencialmente los 4 pasos:
  1. `prep_segmentar_ventas`: Segmentación B2B vs E-Commerce desde Subdiarios Ventas ERP + Facturas A / Externas.
  2. `prep_productos_ecommerce`: Extracción de productos E-Commerce (`estad_prod_cf` + PDFs Tiendas / Externos).
  3. `prep_unificar_comprobantes`: Unificación de comprobantes E-Commerce por tienda en `_cache/ecommerce/`.
  4. `out_reporte_ingresos`: Reporte consolidado final `Ventas_Consolidadas_Subdiario_Ecommerce.xlsx`.
"""

import argparse
import sys
from pathlib import Path

from sr_backoffice.analytics_ecommerce import (
    out_reporte_ingresos,
    prep_productos_ecommerce,
    prep_segmentar_ventas,
    prep_unificar_comprobantes,
)


def ejecutar_pipeline_ingresos(
    periodo_desde: str = "2025-01",
    periodo_hasta: str = None,
):
    """Ejecuta en secuencia los 4 pasos del pipeline de Análisis de Ingresos."""
    print("\n" + "=" * 73)
    print("   [1/4] SEGMENTANDO SUBDIARIOS DE VENTAS (B2B vs ECOMMERCE)")
    print("=" * 73)
    df_gen, df_ecom = prep_segmentar_ventas.ejecutar_procesamiento_subdiarios(
        periodo_desde=periodo_desde,
        periodo_hasta=periodo_hasta,
    )
    if df_gen.empty and df_ecom.empty:
        raise RuntimeError("No se encontraron comprobantes en Subdiarios de Ventas para el rango indicado.")

    # Si periodo_hasta no fue provisto, deducirlo del máximo período segmentado
    p_hasta_eff = periodo_hasta
    if not p_hasta_eff:
        periodos_seg = list(df_gen["Periodo"].unique()) + list(df_ecom["Periodo"].unique())
        p_hasta_eff = max(periodos_seg) if periodos_seg else None

    print("\n" + "=" * 73)
    print("   [2/4] EXTRAYENDO PRODUCTOS ECOMMERCE Y FACTURAS EXTERNAS")
    print("=" * 73)
    df_prod = prep_productos_ecommerce.preparar_ingresos_ecommerce(
        periodo_desde=periodo_desde,
        periodo_hasta=p_hasta_eff,
    )
    if df_prod.empty:
        raise RuntimeError("No se generaron registros de productos E-Commerce para el rango indicado.")

    print("\n" + "=" * 73)
    print("   [3/4] UNIFICANDO COMPROBANTES ECOMMERCE POR TIENDA")
    print("=" * 73)
    df_comp, _ = prep_unificar_comprobantes.unificar_ingresos_por_comprobante(
        periodo_desde=periodo_desde,
        periodo_hasta=p_hasta_eff,
    )
    if df_comp.empty:
        raise RuntimeError("No se pudieron unificar comprobantes E-Commerce para el rango indicado.")

    print("\n" + "=" * 73)
    print("   [4/4] GENERANDO REPORTE CONSOLIDADO FINAL (GRAL vs ECOMMERCE)")
    print("=" * 73)
    out_reporte_ingresos.ejecutar_unificacion(
        periodo_desde=periodo_desde,
        periodo_hasta=p_hasta_eff,
    )

    print("\n" + "=" * 73)
    print("   PIPELINE DE ANALISIS DE INGRESOS COMPLETADO CON EXITO")
    print("=" * 73)


def main():
    parser = argparse.ArgumentParser(
        description="Ejecuta el pipeline completo de Análisis de Ingresos E-Commerce (4 etapas)."
    )
    parser.add_argument(
        "--desde",
        default="01/2025",
        help="Período inicial (ej: '07/2026', '2026-07', '26_07'). Default: '01/2025'.",
    )
    parser.add_argument(
        "--hasta",
        default=None,
        help="Período final (ej: '10/2026', '2026-10', '26_10'). Default: último disponible.",
    )
    args = parser.parse_args()

    try:
        ejecutar_pipeline_ingresos(
            periodo_desde=args.desde,
            periodo_hasta=args.hasta,
        )
    except Exception as e:
        print(f"\n[ERROR] Ocurrio un fallo en el Pipeline de Analisis de Ingresos: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
