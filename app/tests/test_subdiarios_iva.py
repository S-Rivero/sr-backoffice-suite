"""
Suite integral de pruebas para Subdiarios IVA (`sr_backoffice.subdiarios_iva`).
100% aislada en `tmp_path` (sin dependencias de `datos/` reales ni leaks).

Cobertura:
1. Búsqueda recursiva en subcarpetas por año (`arca/2026/`, `erp/2026/`) + lectura `.csv` de ARCA + fechas con espacio (`2026 07`).
2. Cruce jerárquico 3 niveles: nunca confunde Factura con Nota de Crédito (`[ALERTA TIPO]`), detecta `[NRO DISTINTO]` y `[DIF. PERCEPCIONES]` / `[DIF. IVA]` deduciendo Otros Tributos ARCA.
3. Regla de fechas (`D4`): mismo mes distinto día (`12/05` vs `18/05`) -> `EXACTO` sin alerta; distinto mes (`12/05` vs `01/06`) en modo Rango -> cruce inter-período con `[ALERTA MES]`.
4. Regla moneda extranjera USD (`D4`): conversión automática con `Tipo Cambio` de ARCA como fuente de verdad; cuadre sin alerta si ERP coincide y `[ALERTA USD]` si difiere.
5. Reporte Excel Opción A: 3 solapas exactas (`1_Resumen`, `2_Revisar`, `3_Exactos`) en mes individual (incluyendo fila verde "Sin discrepancias") y `Resumen_Consolidado` + `Alertas_Interperiodo` + solapas `AAAA_MM` en modo Rango (Compras y Ventas).
6. Registro y resolución del servicio `subdiarios.compras_rango` en `services/registry.py`.
"""

from __future__ import annotations

import os
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import List, Tuple

import openpyxl
import pytest

from sr_backoffice.core import config_negocio
from sr_backoffice.core.paths import DIR_CONFIG, get_path
from sr_backoffice.services import obtener_servicio, resolver_callable
from sr_backoffice.subdiarios_iva.in_insumos import (
    buscar_archivo_individual,
    buscar_insumos_subdiario,
    extraer_periodo_de_nombre,
    leer_arca_unificado,
    leer_erp_unificado,
    listar_periodos_en_rango,
)
from sr_backoffice.subdiarios_iva.out_reporte_iva import (
    generar_excel_mensual,
    generar_excel_rango,
)
from sr_backoffice.subdiarios_iva.proc_compras import conciliar_rango_compras
from sr_backoffice.subdiarios_iva.proc_motor_iva import conciliar_periodo, conciliar_rango
from sr_backoffice.subdiarios_iva.proc_ventas_arca import conciliar_rango_ventas


# ==============================================================================
# HELPERS SINTÉTICOS EN tmp_path (CUITs ficticios seguros)
# ==============================================================================


def _crear_arca_xlsx(path: Path, filas: List[Tuple], tipo: str = "compras") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    etiqueta = "Emisor" if tipo == "compras" else "Receptor"
    ws.append([f"Mis Comprobantes {tipo.title()} - DEMO"])
    ws.append([
        "Fecha", "Tipo", "Punto de Venta", "Número Desde", "Número Hasta",
        "Cód. Autorización", f"Tipo Doc. {etiqueta}", f"Nro. Doc. {etiqueta}",
        f"Denominación {etiqueta}", "Tipo Cambio", "Moneda",
        "Imp. Neto Gravado", "Imp. Neto No Gravado", "Imp. Op. Exentas", "IVA", "Imp. Total",
    ])
    for f in filas:
        ws.append(list(f))
    wb.save(path)
    wb.close()
    return path


def _crear_erp_compras_xlsx(path: Path, filas: List[Tuple]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Fecha", "Comprobante", "Proveedor", "CUIT",
        "Neto", "IVA", "PercIVA", "PercIIBB", "RetGcias", "NoGrav", "Total", "CtaCte",
    ])
    for f in filas:
        ws.append(list(f))
    wb.save(path)
    wb.close()
    return path


def _crear_erp_ventas_xlsx(path: Path, filas: List[Tuple]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Fecha", "Comprobante", "Cliente", "CUIT",
        "Neto", "IVA", "NoGrav", "Exento", "Percepciones", "Total",
    ])
    for f in filas:
        ws.append(list(f))
    wb.save(path)
    wb.close()
    return path


# ==============================================================================
# 1. BÚSQUEDA RECURSIVA + CSV ARCA + ESPACIO EN PERÍODO (`2026 07`)
# ==============================================================================


def test_busqueda_recursiva_csv_y_periodo_con_espacio(tmp_path: Path) -> None:
    assert extraer_periodo_de_nombre("ARCA_Compras_2026 07.csv") == ("2026", "07")
    assert extraer_periodo_de_nombre("07_2026_ERP_Compras.xlsx") == ("2026", "07")
    assert extraer_periodo_de_nombre("ERP_Compras_2026_01.xlsx") == ("2026", "01")
    assert listar_periodos_en_rango("11", "2025", "02", "2026") == [
        ("11", "2025"), ("12", "2025"), ("01", "2026"), ("02", "2026"),
    ]

    dir_arca = tmp_path / "arca"
    dir_erp = tmp_path / "erp"
    f_arca_csv = dir_arca / "2026" / "Mis Comprobantes Recibidos 2026 07.csv"
    f_arca_csv.parent.mkdir(parents=True, exist_ok=True)
    f_arca_csv.write_text(
        "Fecha;Tipo;Punto de Venta;Número Desde;Número Hasta;Cód. Autorización;"
        "Tipo Doc. Emisor;Nro. Doc. Emisor;Denominación Emisor;Tipo Cambio;Moneda;"
        "Imp. Neto Gravado;Imp. Neto No Gravado;Imp. Op. Exentas;IVA;Imp. Total\n"
        "10/07/2026;1 - Factura A;1;500;500;76070000000001;80;30111111111;PROVEEDOR ALFA S.A.;1;$;1000,00;0,00;0,00;210,00;1260,00\n",
        encoding="utf-8-sig",
    )

    f_erp_xlsx = _crear_erp_compras_xlsx(
        dir_erp / "2026" / "ERP_Compras_2026 07.xlsx",
        [("10/07/2026", "FACPA 00001-00000500", "PROVEEDOR ALFA S.A.", "30-11111111-1", 1000, 210, 50, 0, 0, 0, 1260, "CC")],
    )

    det_erp, det_arca, m_det, a_det = buscar_insumos_subdiario("compras", dir_erp, dir_arca, mes="07", anio="2026")
    assert det_erp == f_erp_xlsx
    assert det_arca == f_arca_csv
    assert (m_det, a_det) == ("07", "2026")

    # Helper usado por la GUI también encuentra recursivamente
    assert buscar_archivo_individual(dir_arca, "compras", "arca", "07", "2026") == f_arca_csv
    assert buscar_archivo_individual(dir_erp, "compras", "erp", "07", "2026") == f_erp_xlsx

    arca_rows = leer_arca_unificado(f_arca_csv, tipo_libro="compras")
    erp_rows = leer_erp_unificado(f_erp_xlsx, tipo_libro="compras")
    assert len(arca_rows) == 1
    assert arca_rows[0]["cuit"] == "30111111111"
    assert arca_rows[0]["otros_tributos"] == Decimal("50.00")
    assert erp_rows[0]["percepciones_total"] == Decimal("50.00")

    res = conciliar_periodo(arca_rows, erp_rows, tipo_libro="compras")
    assert res["resumen"]["cant_exactos"] == 1
    assert res["resumen"]["cant_revisar"] == 0


# ==============================================================================
# 2. CRUCE 3 NIVELES: NO CONFUNDIR FACTURA/NC + NRO DISTINTO + PERCEPCIONES/IVA
# ==============================================================================


def test_cruce_tres_niveles_tipo_nro_y_percepciones() -> None:
    arca = [
        # Nivel 2: ARCA tiene Factura A 1-100, ERP tiene NC A 1-100 -> [ALERTA TIPO]
        {
            "row_excel": 2, "fecha": "05/03/2026", "fecha_date": date(2026, 3, 5), "periodo_fecha": "2026-03",
            "tipo_raw": "1 - Factura A", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 1, "num": 100, "cuit": "30111111111", "contraparte": "ALFA",
            "moneda": "$", "tipo_cambio": Decimal("1"), "es_moneda_extranjera": False,
            "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("210.00"), "otros_tributos": Decimal("0.00"), "total": Decimal("1210.00"),
        },
        # Nivel 3: Distinto número pero mismo CUIT y mismo Total -> [NRO DISTINTO]
        {
            "row_excel": 3, "fecha": "06/03/2026", "fecha_date": date(2026, 3, 6), "periodo_fecha": "2026-03",
            "tipo_raw": "1 - Factura A", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 2, "num": 200, "cuit": "30222222222", "contraparte": "BETA",
            "moneda": "$", "tipo_cambio": Decimal("1"), "es_moneda_extranjera": False,
            "neto": Decimal("2000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("420.00"), "otros_tributos": Decimal("0.00"), "total": Decimal("2420.00"),
        },
        # Diferencia de percepciones e IVA (mismo total, distinta composición)
        {
            "row_excel": 4, "fecha": "07/03/2026", "fecha_date": date(2026, 3, 7), "periodo_fecha": "2026-03",
            "tipo_raw": "1 - Factura A", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 3, "num": 300, "cuit": "30712345679", "contraparte": "GAMMA",
            "moneda": "$", "tipo_cambio": Decimal("1"), "es_moneda_extranjera": False,
            "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("210.00"), "otros_tributos": Decimal("100.00"), "total": Decimal("1310.00"),
        },
    ]
    erp = [
        {
            "row_excel": 2, "fecha": "05/03/2026", "fecha_date": date(2026, 3, 5), "periodo_fecha": "2026-03",
            "comp_raw": "NCPA 00001-00000100", "pfx_raw": "NCPA", "tipo_canonico": "NOTA_CREDITO_A", "familia": "NOTA_CREDITO",
            "pv": 1, "num": 100, "cuit": "30111111111", "contraparte": "ALFA",
            "neto": Decimal("-1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("-210.00"), "percepciones_total": Decimal("0.00"), "total": Decimal("-1210.00"),
        },
        {
            "row_excel": 3, "fecha": "06/03/2026", "fecha_date": date(2026, 3, 6), "periodo_fecha": "2026-03",
            "comp_raw": "FACPA 00002-00000209", "pfx_raw": "FACPA", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 2, "num": 209, "cuit": "30222222222", "contraparte": "BETA",
            "neto": Decimal("2000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("420.00"), "percepciones_total": Decimal("0.00"), "total": Decimal("2420.00"),
        },
        {
            "row_excel": 4, "fecha": "07/03/2026", "fecha_date": date(2026, 3, 7), "periodo_fecha": "2026-03",
            "comp_raw": "FACPA 00003-00000300", "pfx_raw": "FACPA", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 3, "num": 300, "cuit": "30712345679", "contraparte": "GAMMA",
            "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("310.00"), "percepciones_total": Decimal("0.00"), "total": Decimal("1310.00"),
        },
    ]

    res = conciliar_periodo(arca, erp, tipo_libro="compras")
    assert res["resumen"]["cant_exactos"] == 0
    assert res["resumen"]["cant_alertas"] == 2
    assert res["resumen"]["cant_dif_montos"] == 1

    diags_alerta = [x["diagnostico"] for x in res["alertas"]]
    assert any("[ALERTA TIPO]" in d for d in diags_alerta)
    assert any("[NRO DISTINTO]" in d for d in diags_alerta)

    diag_dif = res["dif_montos"][0]["diagnostico"]
    assert "[DIF. PERCEPCIONES]" in diag_dif
    assert "[DIF. IVA]" in diag_dif


# ==============================================================================
# 3. REGLA DE FECHAS (MISMO MES SIN ALERTA VS INTER-PERÍODO [ALERTA MES])
# ==============================================================================


def test_regla_fechas_mismo_mes_vs_interperiodo_rango() -> None:
    # Mes 05: factura del 12/05 cargada el 18/05 (EXACTO sin alerta) + factura del 29/05 que solo aparece en ERP de junio
    arca_05 = [
        {
            "row_excel": 2, "fecha": "12/05/2026", "fecha_date": date(2026, 5, 12), "periodo_fecha": "2026-05",
            "tipo_raw": "1 - Factura A", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 1, "num": 1, "cuit": "30111111111", "contraparte": "ALFA",
            "moneda": "$", "tipo_cambio": Decimal("1"), "es_moneda_extranjera": False,
            "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("210.00"), "otros_tributos": Decimal("0.00"), "total": Decimal("1210.00"),
        },
        {
            "row_excel": 3, "fecha": "29/05/2026", "fecha_date": date(2026, 5, 29), "periodo_fecha": "2026-05",
            "tipo_raw": "1 - Factura A", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 1, "num": 2, "cuit": "30222222222", "contraparte": "BETA",
            "moneda": "$", "tipo_cambio": Decimal("1"), "es_moneda_extranjera": False,
            "neto": Decimal("500.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("105.00"), "otros_tributos": Decimal("0.00"), "total": Decimal("605.00"),
        },
    ]
    erp_05 = [
        {
            "row_excel": 2, "fecha": "18/05/2026", "fecha_date": date(2026, 5, 18), "periodo_fecha": "2026-05",
            "comp_raw": "FACPA 00001-00000001", "pfx_raw": "FACPA", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 1, "num": 1, "cuit": "30111111111", "contraparte": "ALFA",
            "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("210.00"), "percepciones_total": Decimal("0.00"), "total": Decimal("1210.00"),
        },
    ]
    erp_06 = [
        {
            "row_excel": 2, "fecha": "01/06/2026", "fecha_date": date(2026, 6, 1), "periodo_fecha": "2026-06",
            "comp_raw": "FACPA 00001-00000002", "pfx_raw": "FACPA", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
            "pv": 1, "num": 2, "cuit": "30222222222", "contraparte": "BETA",
            "neto": Decimal("500.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
            "iva": Decimal("105.00"), "percepciones_total": Decimal("0.00"), "total": Decimal("605.00"),
        },
    ]

    res_rango = conciliar_rango(
        [("2026_05", arca_05, erp_05), ("2026_06", [], erp_06)],
        tipo_libro="compras",
    )
    assert res_rango["resumen_consolidado"]["cant_exactos"] == 1
    assert res_rango["resumen_consolidado"]["cant_interperiodo"] == 1
    assert res_rango["resumen_consolidado"]["cant_solo_arca"] == 0
    assert res_rango["resumen_consolidado"]["cant_solo_erp"] == 0
    assert "[ALERTA MES] ARCA 05/2026 vs ERP 06/2026" in res_rango["alertas_interperiodo"][0]["diagnostico"]


# ==============================================================================
# 4. REGLA USD (ARCA COMO FUENTE DE VERDAD + [ALERTA USD])
# ==============================================================================


def test_regla_usd_arca_fuente_de_verdad(tmp_path: Path) -> None:
    f_arca = _crear_arca_xlsx(
        tmp_path / "ARCA_Compras_2026_04.xlsx",
        [
            # USD 100 * TC 1200 = 120000 Neto, 25200 IVA, 145200 Total -> ERP coincide exacto
            ("10/04/2026", "1 - Factura A", 1, 10, 10, "76040000000001", 80, "30111111111", "PROVEEDOR USD OK", 1200, "DOL", 100, 0, 0, 21, 121),
            # USD 100 * TC 1200 = 145200 Total -> ERP cargó 140000 -> [ALERTA USD]
            ("11/04/2026", "1 - Factura A", 1, 11, 11, "76040000000002", 80, "30222222222", "PROVEEDOR USD DIF", 1200, "USD", 100, 0, 0, 21, 121),
        ],
        tipo="compras",
    )
    f_erp = _crear_erp_compras_xlsx(
        tmp_path / "ERP_Compras_2026_04.xlsx",
        [
            ("10/04/2026", "FACPA 00001-00000010", "PROVEEDOR USD OK", "30-11111111-1", 120000, 25200, 0, 0, 0, 0, 145200, "CC"),
            ("11/04/2026", "FACPA 00001-00000011", "PROVEEDOR USD DIF", "30-22222222-2", 115702.48, 24297.52, 0, 0, 0, 0, 140000, "CC"),
        ],
    )

    arca_rows = leer_arca_unificado(f_arca, tipo_libro="compras")
    erp_rows = leer_erp_unificado(f_erp, tipo_libro="compras")
    assert arca_rows[0]["es_moneda_extranjera"] is True
    assert arca_rows[0]["total"] == Decimal("145200.00")

    res = conciliar_periodo(arca_rows, erp_rows, tipo_libro="compras")
    assert res["resumen"]["cant_exactos"] == 1
    assert res["resumen"]["cant_alertas"] == 1
    assert "[ALERTA USD]" in res["alertas"][0]["diagnostico"]
    assert "TC ARCA 1200" in res["alertas"][0]["diagnostico"]


# ==============================================================================
# 5. REPORTE EXCEL OPCIÓN A (MENSUAL 3 SOLAPAS + RANGO COMPRAS Y VENTAS)
# ==============================================================================


def test_reporte_excel_opcion_a_mensual_sin_discrepancias_y_rango(
    sandbox_env: dict[str, Path],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    del sandbox_env
    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(DIR_CONFIG / "negocio.json"))
    config_negocio.recargar_negocio()

    try:
        # 5a. Mensual 100% cuadrado -> 1 fila verde "Sin discrepancias" en 2_Revisar
        arca_ok = [
            {
                "row_excel": 2, "fecha": "05/01/2026", "fecha_date": date(2026, 1, 5), "periodo_fecha": "2026-01",
                "tipo_raw": "1 - Factura A", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
                "pv": 1, "num": 1, "cuit": "30111111111", "contraparte": "ALFA",
                "moneda": "$", "tipo_cambio": Decimal("1"), "es_moneda_extranjera": False,
                "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
                "iva": Decimal("210.00"), "otros_tributos": Decimal("0.00"), "total": Decimal("1210.00"),
            }
        ]
        erp_ok = [
            {
                "row_excel": 2, "fecha": "05/01/2026", "fecha_date": date(2026, 1, 5), "periodo_fecha": "2026-01",
                "comp_raw": "FACPA 00001-00000001", "pfx_raw": "FACPA", "tipo_canonico": "FACTURA_A", "familia": "FACTURA",
                "pv": 1, "num": 1, "cuit": "30111111111", "contraparte": "ALFA",
                "neto": Decimal("1000.00"), "no_grav": Decimal("0.00"), "exento": Decimal("0.00"),
                "iva": Decimal("210.00"), "percepciones_total": Decimal("0.00"), "total": Decimal("1210.00"),
            }
        ]
        res_ok = conciliar_periodo(arca_ok, erp_ok, tipo_libro="compras")
        out_ok = generar_excel_mensual(res_ok, tmp_path / "out_ok", "compras", "01", "2026", erp_nombre="ERP")
        wb_ok = openpyxl.load_workbook(out_ok, data_only=True)
        try:
            assert wb_ok.sheetnames == ["1_Resumen", "2_Revisar", "3_Exactos"]
            assert wb_ok["2_Revisar"]["A2"].value == "Sin discrepancias"
            assert wb_ok["3_Exactos"].max_row == 2
        finally:
            wb_ok.close()

        # 5b. Rango E2E Compras y Ventas vía fachadas públicas
        dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")
        dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")

        # Compras 2026_01 y 2026_02 con 1 comprobante inter-período
        _crear_arca_xlsx(
            dir_arca / "2026" / "ARCA_Compras_2026_01.xlsx",
            [("28/01/2026", "1 - Factura A", 1, 77, 77, "76010000000077", 80, "30111111111", "ALFA", 1, "$", 1000, 0, 0, 210, 1210)],
            tipo="compras",
        )
        _crear_erp_compras_xlsx(dir_erp / "2026" / "ERP_Compras_2026_01.xlsx", [])
        _crear_arca_xlsx(dir_arca / "2026" / "ARCA_Compras_2026_02.xlsx", [], tipo="compras")
        _crear_erp_compras_xlsx(
            dir_erp / "2026" / "ERP_Compras_2026_02.xlsx",
            [("02/02/2026", "FACPA 00001-00000077", "ALFA", "30-11111111-1", 1000, 210, 0, 0, 0, 0, 1210, "CC")],
        )

        assert conciliar_rango_compras("01", "2026", "02", "2026") is True
        out_rc = get_path(
            "subdiarios_iva",
            "2_Resultados/compras/2026_01_a_2026_02 - Conciliacion Subdiario Compras.xlsx",
        )
        assert out_rc.exists()
        wb_rc = openpyxl.load_workbook(out_rc, data_only=True)
        try:
            assert wb_rc.sheetnames == ["Resumen_Consolidado", "Alertas_Interperiodo", "2026_01", "2026_02"]
            assert "[ALERTA MES]" in str(wb_rc["Alertas_Interperiodo"]["C5"].value)
        finally:
            wb_rc.close()

        # Ventas 2026_01 y 2026_02
        _crear_arca_xlsx(
            dir_arca / "2026" / "ARCA_Ventas_2026_01.xlsx",
            [("15/01/2026", "1 - Factura A", 3, 10, 10, "76011000000010", 80, "30222222222", "CLIENTE BETA", 1, "$", 2000, 0, 0, 420, 2420)],
            tipo="ventas",
        )
        _crear_erp_ventas_xlsx(
            dir_erp / "2026" / "ERP_Ventas_2026_01.xlsx",
            [("15/01/2026", "FACA 00003-00000010", "CLIENTE BETA", "30-22222222-2", 2000, 420, 0, 0, 0, 2420)],
        )
        _crear_arca_xlsx(
            dir_arca / "2026" / "ARCA_Ventas_2026_02.xlsx",
            [("10/02/2026", "1 - Factura A", 3, 11, 11, "76011000000011", 80, "30222222222", "CLIENTE BETA", 1, "$", 3000, 0, 0, 630, 3630)],
            tipo="ventas",
        )
        _crear_erp_ventas_xlsx(
            dir_erp / "2026" / "ERP_Ventas_2026_02.xlsx",
            [("10/02/2026", "FACA 00003-00000011", "CLIENTE BETA", "30-22222222-2", 3000, 630, 0, 0, 0, 3630)],
        )

        assert conciliar_rango_ventas("01", "2026", "02", "2026") is True
        out_rv = get_path(
            "subdiarios_iva",
            "2_Resultados/ventas/2026_01_a_2026_02 - Conciliacion Subdiario Ventas.xlsx",
        )
        assert out_rv.exists()
        wb_rv = openpyxl.load_workbook(out_rv, data_only=True)
        try:
            assert wb_rv.sheetnames == ["Resumen_Consolidado", "Alertas_Interperiodo", "2026_01", "2026_02"]
            assert wb_rv["Alertas_Interperiodo"]["A5"].value == "Sin alertas inter-período"
        finally:
            wb_rv.close()
    finally:
        monkeypatch.undo()
        config_negocio.recargar_negocio()


# ==============================================================================
# 6. SERVICIO REGISTRADO `subdiarios.compras_rango`
# ==============================================================================


def test_servicio_subdiarios_compras_rango_registrado() -> None:
    spec = obtener_servicio("subdiarios.compras_rango")
    assert spec.modulo == "subdiarios_iva"
    assert spec.attr_name == "conciliar_rango_compras"
    fn = resolver_callable("subdiarios.compras_rango")
    assert fn is conciliar_rango_compras


# ==============================================================================
# 7. REGRESIÓN HEADERS ABREVIADOS ERP VENTAS (`I.V.A.`, `Perc.IVA`, `Per.IIBB`, `Exen/NoGr`)
# ==============================================================================


def test_erp_ventas_headers_abreviados_iva_con_puntos(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Empresa Demo S.A."])
    ws.append(["Libro de IVA Ventas"])
    ws.append(["", "Fecha", "Comprobante", "Cliente", "Cuit", "Neto", "I.V.A.", "Perc.IVA", "Per.IIBB", "Exen/NoGr", "", "Total"])
    ws.append(["", "15/07/2026", "FACA 00003-00000100", "CLIENTE DEMO SA", "30-22222222-2", 1000.00, 210.00, 15.00, 25.00, 50.00, "", 1300.00])
    ruta = tmp_path / "ERP_Ventas_2026_07.xlsx"
    wb.save(ruta)

    filas = leer_erp_unificado(ruta, "ventas")
    assert len(filas) == 1
    f = filas[0]
    assert f["neto"] == Decimal("1000.00")
    assert f["iva"] == Decimal("210.00")
    assert f["percepciones"] == Decimal("90.00")  # Total - Neto - IVA (Perc.IVA 15 + Per.IIBB 25 + Exen/NoGr 50)
    assert f["no_grav"] == Decimal("50.00")
    assert f["total"] == Decimal("1300.00")


# ==============================================================================
# 8. BLOQUE SIMÉTRICO `Otros = Total - Neto - IVA` Y TABLA DE MAPEO ARCA <-> ERP
# ==============================================================================


def test_otros_simetrico_y_mapeo_tipos_declarativo(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import json

    from sr_backoffice.core.comprobantes import normalizar_tipo_arca, normalizar_tipo_erp

    # 1. Mapeos nativos en core/comprobantes.json
    assert normalizar_tipo_arca("17 - Liquidación de Servicios Públicos Clase A") == "FACTURA_A"
    assert normalizar_tipo_erp("FACPA") == "FACTURA_A"
    assert normalizar_tipo_arca("99 - Otro Comprobante que No Cumple con la RG 1415 y sus Modif.") == "RESUMEN_BANCARIO"
    assert normalizar_tipo_erp("RCTAB") == "RESUMEN_BANCARIO"

    # 2. Override declarativo en negocio*.json sin tocar Python
    negocio_custom = tmp_path / "negocio_tipos.json"
    negocio_custom.write_text(
        json.dumps(
            {
                "erp": {
                    "mapeo_tipos_erp": {"MI_PREF_CUSTOM": "FACTURA_A"},
                    "mapeo_tipos_arca": {"63 - LIQUIDACION A": "RESUMEN_BANCARIO"},
                }
            }
        ),
        encoding="utf-8",
    )
    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_custom))
    config_negocio.recargar_negocio()
    try:
        assert normalizar_tipo_erp("MI_PREF_CUSTOM") == "FACTURA_A"
        assert normalizar_tipo_arca("63 - Liquidación A") == "RESUMEN_BANCARIO"
    finally:
        monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)
        config_negocio.recargar_negocio()

    # 3. Bloque simétrico Otros = Total - Neto - IVA (agrupa No Gravado + Percepciones + Retenciones + Sellos)
    arca_path = tmp_path / "ARCA_Compras_2026_07.xlsx"
    erp_path = tmp_path / "ERP_Compras_2026_07.xlsx"
    _crear_arca_xlsx(
        arca_path,
        [
            # Neto=75, NoGrav=5, Exento=0, IVA=10, Total=100 -> Otros ARCA = 100 - 75 - 10 = 15 (incluye NoGrav + Percep/Sellos)
            ("10/07/2026", "17 - Liquidación de Servicios Públicos Clase A", 1, 500, 500, "76000000000500", 80, "30111111111", "SERVICIO SA", 1, "$", 75, 5, 0, 10, 100),
        ],
        tipo="compras",
    )
    _crear_erp_compras_xlsx(
        erp_path,
        [
            # Neto=75, IVA=10, PercIVA=4, PercIIBB=6, RetGcias=0, NoGrav=5, Total=100 -> Otros ERP = 100 - 75 - 10 = 15
            ("10/07/2026", "FACPA 00001-00000500", "SERVICIO SA", "30-11111111-1", 75, 10, 4, 6, 0, 5, 100, "CC"),
        ],
    )
    res = conciliar_periodo(leer_arca_unificado(arca_path, "compras"), leer_erp_unificado(erp_path, "compras"), "compras")
    assert res["resumen"]["cant_exactos"] == 1
    assert res["resumen"]["cant_alertas"] == 0
    assert res["resumen"]["cant_dif_montos"] == 0

    # 4. Maestro de equivalencias muchos-a-muchos (LIQUIDACION_A <-> RESUMEN_BANCARIO y FACTURA_A, VENTA_CONTADO_A <-> FACTURA_A, 90 NC Otros)
    from sr_backoffice.core.comprobantes import son_tipos_compatibles

    assert son_tipos_compatibles("LIQUIDACION_A", "RESUMEN_BANCARIO") is True
    assert son_tipos_compatibles("LIQUIDACION_A", "FACTURA_A") is True
    assert son_tipos_compatibles("VENTA_CONTADO_A", "FACTURA_A") is True
    assert normalizar_tipo_arca("90 - Nota de Crédito Otro Comprobante que No Cumple con la RG 1415 y sus Modif.") == "NOTA_CREDITO_OTROS"
    assert son_tipos_compatibles("NOTA_CREDITO_OTROS", "RESUMEN_BANCARIO") is True
    assert son_tipos_compatibles("FACTURA_A", "NOTA_CREDITO_A") is False
