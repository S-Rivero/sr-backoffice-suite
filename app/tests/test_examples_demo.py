"""
Suite E2E sobre los 7 datasets DEMO sintéticos en `app/examples/<slug>/`.

Cada test:
1. Copia `app/examples/<slug>/input/` al sandbox temporal `sandbox_env` (`tmp_path`).
2. Ejecuta el pipeline canónico desde `sr_backoffice.<slug>`.
3. Verifica `$0.00` / 0 diferencias contra todos los artefactos en `app/examples/<slug>/expected/`
   usando `sr_backoffice.core.golden_master`.
"""

from __future__ import annotations

import json
import os
import shutil
from decimal import Decimal
from pathlib import Path
from typing import Callable, Dict, List, Tuple

import openpyxl
import pytest

from sr_backoffice.core import config_negocio, golden_master
from sr_backoffice.core.paths import DIR_CONFIG, get_external_path, get_path
from sr_backoffice.services.registry import modulo_disponible


Comparacion = Tuple[Path, Path, str]  # (expected_path, generated_path, "excel" | "texto")


def _copiar_arbol(origen: Path, destino: Path) -> None:
    destino.mkdir(parents=True, exist_ok=True)
    for item in origen.iterdir():
        dst_item = destino / item.name
        if item.is_dir():
            shutil.copytree(item, dst_item, dirs_exist_ok=True)
        else:
            shutil.copy2(item, dst_item)


def _run_demo_etiquetas_zpl(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.etiquetas_zpl.formateador_zpl import ejecutar_formateo_etiquetas

    ex = examples_dir / "etiquetas_zpl"
    dir_ent = get_path("etiquetas_zpl", "1_Entrada")
    dir_res = get_path("etiquetas_zpl", "2_Resultados")
    inp = dir_ent / "ml_full_zpl_2col_demo_2026_01_15.txt"
    shutil.copy2(ex / "input" / inp.name, inp)

    res = ejecutar_formateo_etiquetas(ruta_archivo=inp, dir_salida=dir_res)
    assert res is not None
    salida = Path(res["ruta_salida"])
    assert salida.exists()

    return [
        (ex / "expected" / "termica_zpl_3col_demo_2026_01_15.txt", salida, "texto"),
    ]


def _run_demo_nivelacion_precios(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.nivelacion_precios.run_actualizar import ejecutar_lote

    ex = examples_dir / "nivelacion_precios"
    inp_dir = ex / "input"

    dir_maestro = get_path("nivelacion_precios", "3_Maestro")
    dir_lote = get_path("nivelacion_precios", "1_Entrada_Lotes") / "DEMO_L01"
    dir_maestro.mkdir(parents=True, exist_ok=True)
    dir_lote.mkdir(parents=True, exist_ok=True)

    shutil.copy2(
        inp_dir / "maestro_equivalencias_demo.xlsx",
        dir_maestro / "Maestro_Equivalencias_Web.xlsx",
    )
    for nombre in (
        "lista_nueva_costos_demo.xlsx",
        "export_mercadolibre_demo.xlsx",
        "export_tiendanube_demo.csv",
        "export_woocommerce_demo.csv",
    ):
        shutil.copy2(inp_dir / nombre, dir_lote / nombre)

    prev_negocio = os.environ.get(config_negocio.ENV_NEGOCIO_FILE)
    os.environ[config_negocio.ENV_NEGOCIO_FILE] = str(DIR_CONFIG / "negocio.json")
    config_negocio.recargar_negocio()
    try:
        salidas = ejecutar_lote("DEMO_L01")
        for k in ("comparativa", "ML", "TN", "WC"):
            assert salidas[k] is not None and Path(salidas[k]).exists(), f"Faltó salida {k}"
    finally:
        if prev_negocio is None:
            os.environ.pop(config_negocio.ENV_NEGOCIO_FILE, None)
        else:
            os.environ[config_negocio.ENV_NEGOCIO_FILE] = prev_negocio
        config_negocio.recargar_negocio()

    exp = ex / "expected"
    return [
        (exp / "comparativa_spread_web_demo.xlsx", Path(salidas["comparativa"]), "excel"),
        (exp / "importar_mercadolibre_demo.xlsx", Path(salidas["ML"]), "excel"),
        (exp / "importar_tiendanube_demo.csv", Path(salidas["TN"]), "texto"),
        (exp / "importar_woocommerce_demo.csv", Path(salidas["WC"]), "texto"),
    ]


def _run_demo_conciliacion_bancaria(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.conciliacion_bancaria.in_banco_galicia import parsear_banco_galicia
    from sr_backoffice.conciliacion_bancaria.in_erp import parsear_erp
    from sr_backoffice.conciliacion_bancaria.out_reporte import generar_reporte_conciliacion
    from sr_backoffice.conciliacion_bancaria.proc_conciliador import conciliar_movimientos

    ex = examples_dir / "conciliacion_bancaria"
    dir_gal = get_path("conciliacion_bancaria", "1_Entrada/galicia")
    dir_res = get_path("conciliacion_bancaria", "2_Resultados")
    _copiar_arbol(ex / "input", dir_gal)

    prev_negocio = os.environ.get(config_negocio.ENV_NEGOCIO_FILE)
    os.environ[config_negocio.ENV_NEGOCIO_FILE] = str(DIR_CONFIG / "negocio.json")
    config_negocio.recargar_negocio()
    try:
        res_erp = parsear_erp(dir_gal / "2026_01-erp-galicia_demo.xlsx", banco="Galicia")
        res_banco = parsear_banco_galicia(
            dir_gal / "2026_01-Movimientos-Galicia_demo.csv", periodo="2026-01"
        )
        conc = conciliar_movimientos(res_erp, res_banco)

        resumen = conc["resumen"]
        assert resumen["cuadre_exacto"] is True
        assert resumen["diferencia_conciliacion"] == Decimal("0.00")

        salida = generar_reporte_conciliacion(
            conc,
            ruta_salida=dir_res / "2026-01 - Conciliacion_Galicia.xlsx",
        )
        assert salida.exists()
    finally:
        if prev_negocio is None:
            os.environ.pop(config_negocio.ENV_NEGOCIO_FILE, None)
        else:
            os.environ[config_negocio.ENV_NEGOCIO_FILE] = prev_negocio
        config_negocio.recargar_negocio()

    return [
        (ex / "expected" / "2026-01 - Conciliacion_Galicia.xlsx", salida, "excel"),
    ]


def _run_demo_facturas_proveedores(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.facturas_proveedores.run_facturas import ejecutar_pipeline_facturas

    ex = examples_dir / "facturas_proveedores"
    inp = ex / "input"
    for prov in ("andreani", "linkedstore", "mercadolibre"):
        _copiar_arbol(inp / prov, get_path("facturas_proveedores", f"1_Entrada/{prov}"))

    shutil.copy2(
        inp / "erp_compras_demo_2026_01.xlsx",
        get_path("subdiarios_iva", "1_Entrada/erp") / "erp_compras_demo_2026_01.xlsx",
    )

    prev_negocio = os.environ.get(config_negocio.ENV_NEGOCIO_FILE)
    os.environ[config_negocio.ENV_NEGOCIO_FILE] = str(DIR_CONFIG / "negocio.json")
    config_negocio.recargar_negocio()
    try:
        rc = ejecutar_pipeline_facturas(dry_run=False, verbose=False)
        assert rc == 0
    finally:
        if prev_negocio is None:
            os.environ.pop(config_negocio.ENV_NEGOCIO_FILE, None)
        else:
            os.environ[config_negocio.ENV_NEGOCIO_FILE] = prev_negocio
        config_negocio.recargar_negocio()

    dups = list(get_path("facturas_proveedores", "3_Revisar/duplicados").glob("*.pdf"))
    assert len(dups) == 1, f"Se esperaba 1 PDF duplicado en 3_Revisar/duplicados/, encontrados: {dups}"

    exp = ex / "expected"
    return [
        (
            exp / "Facturas_Proveedores_Lote_Actual.xlsx",
            get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Lote_Actual.xlsx"),
            "excel",
        ),
        (
            exp / "Indice_Facturas_Proveedores.xlsx",
            get_external_path("PROV_ARCHIVE_DIR") / "Indice_Facturas_Proveedores.xlsx",
            "excel",
        ),
        (
            exp / "Facturas_Proveedores_Pendientes_ERP.xlsx",
            get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Pendientes_ERP.xlsx"),
            "excel",
        ),
    ]


def _run_demo_subdiarios_iva(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.subdiarios_iva.proc_compras import ejecutar_conciliacion_subdiario_compras
    from sr_backoffice.subdiarios_iva.proc_correlatividad_ventas import ejecutar_verificacion_ventas
    from sr_backoffice.subdiarios_iva.proc_ventas_arca import conciliar_subdiario_ventas

    ex = examples_dir / "subdiarios_iva"
    inp = ex / "input"
    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")

    for f in inp.glob("ERP_*.xlsx"):
        shutil.copy2(f, dir_erp / f.name)
    for f in inp.glob("ARCA_*.xlsx"):
        shutil.copy2(f, dir_arca / f.name)

    prev_negocio = os.environ.get(config_negocio.ENV_NEGOCIO_FILE)
    os.environ[config_negocio.ENV_NEGOCIO_FILE] = str(DIR_CONFIG / "negocio.json")
    config_negocio.recargar_negocio()
    try:
        assert ejecutar_conciliacion_subdiario_compras("01", "2026") is True
        assert conciliar_subdiario_ventas(mes="01", anio="2026") is True
        assert ejecutar_verificacion_ventas("01", "2026", "individual") is True
    finally:
        if prev_negocio is None:
            os.environ.pop(config_negocio.ENV_NEGOCIO_FILE, None)
        else:
            os.environ[config_negocio.ENV_NEGOCIO_FILE] = prev_negocio
        config_negocio.recargar_negocio()

    exp = ex / "expected"
    return [
        (
            exp / "2026_01 - Conciliacion Subdiario Compras.xlsx",
            get_path("subdiarios_iva", "2_Resultados/compras/2026_01 - Conciliacion Subdiario Compras.xlsx"),
            "excel",
        ),
        (
            exp / "2026_01 - Conciliacion Subdiario Ventas.xlsx",
            get_path("subdiarios_iva", "2_Resultados/ventas/2026_01 - Conciliacion Subdiario Ventas.xlsx"),
            "excel",
        ),
        (
            exp / "2026_01 - Correlatividad Ventas.xlsx",
            get_path("subdiarios_iva", "2_Resultados/ventas/2026_01 - Correlatividad Ventas.xlsx"),
            "excel",
        ),
    ]


def _run_demo_analytics_ecommerce(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.analytics_ecommerce.run_contribucion_marginal import ejecutar_resumen_estadisticas
    from sr_backoffice.analytics_ecommerce.run_ingresos import ejecutar_pipeline_ingresos

    ex = examples_dir / "analytics_ecommerce"
    inp = ex / "input"

    _copiar_arbol(inp / "listas_de_costos", get_path("analytics_ecommerce", "3_Maestros/listas_de_costos"))
    _copiar_arbol(inp / "estad_prod_cf", get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf"))
    _copiar_arbol(inp / "mayor_gastos", get_path("analytics_ecommerce", "1_Entrada/mayor_gastos"))
    _copiar_arbol(inp / "subdiario_ventas_erp", get_path("subdiarios_iva", "1_Entrada/erp"))

    prev_negocio = os.environ.get(config_negocio.ENV_NEGOCIO_FILE)
    os.environ[config_negocio.ENV_NEGOCIO_FILE] = str(DIR_CONFIG / "negocio.json")
    config_negocio.recargar_negocio()
    try:
        ejecutar_pipeline_ingresos(periodo_desde="2026-01", periodo_hasta="2026-01")
        res_cm = ejecutar_resumen_estadisticas(
            mes_desde="01",
            anio_desde="2026",
            mes_hasta="01",
            anio_hasta="2026",
            tiendas="TODAS",
            incluir_gastos=True,
        )
        assert res_cm is not False
    finally:
        if prev_negocio is None:
            os.environ.pop(config_negocio.ENV_NEGOCIO_FILE, None)
        else:
            os.environ[config_negocio.ENV_NEGOCIO_FILE] = prev_negocio
        config_negocio.recargar_negocio()

    out_ing = get_path(
        "analytics_ecommerce",
        "2_Resultados/ingresos/26_01-26_01 - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx",
    )
    dir_cm = get_path("analytics_ecommerce", "2_Resultados/contribucion_marginal")
    candidatos_cm = sorted(dir_cm.glob("2026_01_a_2026_01 - Resumen Costos TODAS*.xlsx"))
    assert candidatos_cm, f"No se generó el resumen CM en {dir_cm}"

    exp = ex / "expected"
    return [
        (exp / "26_01-26_01 - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx", out_ing, "excel"),
        (exp / "2026_01_a_2026_01 - Resumen Costos TODAS.xlsx", candidatos_cm[-1], "excel"),
    ]


def _run_demo_conciliaciones_mp(examples_dir: Path) -> List[Comparacion]:
    from sr_backoffice.conciliaciones_mp.billetera_mp.run_billetera import ejecutar_orquestador_billetera
    from sr_backoffice.conciliaciones_mp.tiendas.run_tiendas import ejecutar_orquestador_tiendas

    ex = examples_dir / "conciliaciones_mp"
    _copiar_arbol(ex / "input", get_path("conciliaciones_mp", "1_Entrada"))

    prev_negocio = os.environ.get(config_negocio.ENV_NEGOCIO_FILE)
    os.environ[config_negocio.ENV_NEGOCIO_FILE] = str(DIR_CONFIG / "negocio.json")
    config_negocio.recargar_negocio()
    try:
        assert ejecutar_orquestador_tiendas("01", "2026") is not False
        assert ejecutar_orquestador_billetera("01", "2026") is not False
    finally:
        if prev_negocio is None:
            os.environ.pop(config_negocio.ENV_NEGOCIO_FILE, None)
        else:
            os.environ[config_negocio.ENV_NEGOCIO_FILE] = prev_negocio
        config_negocio.recargar_negocio()

    exp = ex / "expected"
    return [
        (
            exp / "2026_01 - Conciliacion Tiendas.xlsx",
            get_path("conciliaciones_mp", "2_Resultados/tiendas/2026_01 - Conciliacion Tiendas.xlsx"),
            "excel",
        ),
        (
            exp / "2026_01 - Conciliacion Billetera MP.xlsx",
            get_path("conciliaciones_mp", "2_Resultados/billetera_mp/2026_01 - Conciliacion Billetera MP.xlsx"),
            "excel",
        ),
    ]


DEMO_RUNNERS: Dict[str, Callable[[Path], List[Comparacion]]] = {
    "etiquetas_zpl": _run_demo_etiquetas_zpl,
    "nivelacion_precios": _run_demo_nivelacion_precios,
    "conciliacion_bancaria": _run_demo_conciliacion_bancaria,
    "facturas_proveedores": _run_demo_facturas_proveedores,
    "subdiarios_iva": _run_demo_subdiarios_iva,
    "analytics_ecommerce": _run_demo_analytics_ecommerce,
    "conciliaciones_mp": _run_demo_conciliaciones_mp,
}


_SLUGS_DEMO_DISPONIBLES = [
    slug for slug in DEMO_RUNNERS.keys() if modulo_disponible(f"sr_backoffice.{slug}")
]


@pytest.mark.parametrize("slug", _SLUGS_DEMO_DISPONIBLES)
def test_example_demo_e2e(slug: str, sandbox_env: dict[str, Path]) -> None:
    """Ejecuta el pipeline E2E de `app/examples/<slug>/` en `tmp_path` y verifica $0.00 / 0 diferencias."""
    comparaciones = DEMO_RUNNERS[slug](sandbox_env["examples_dir"])
    assert comparaciones, f"No se declararon archivos esperados para {slug}"

    for expected_path, generated_path, modo in comparaciones:
        assert expected_path.exists(), f"Falta baseline esperado: {expected_path}"
        assert generated_path.exists(), f"Falta salida generada para {slug}: {generated_path}"

        if modo == "texto":
            res = golden_master.comparar_texto(expected_path, generated_path)
        else:
            res = golden_master.comparar_excel(
                expected_path,
                generated_path,
                tolerancia=Decimal("0.00"),
                ignorar_timestamps=True,
            )

        assert res["ok"], (
            f"[{slug}] Golden Master FAIL en '{expected_path.name}': "
            f"{res.get('diferencias', [])}"
        )


def test_subdiarios_iva_prefijo_erp_custom(
    sandbox_env: dict[str, Path],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica que `subdiarios_iva` detecta prefijos y nombre de ERP custom vía `SR_NEGOCIO_FILE`."""
    if not modulo_disponible("sr_backoffice.subdiarios_iva"):
        pytest.skip("Módulo subdiarios_iva no disponible en disco.")

    from sr_backoffice.subdiarios_iva.proc_compras import ejecutar_conciliacion_subdiario_compras
    from sr_backoffice.subdiarios_iva.proc_ventas_arca import conciliar_subdiario_ventas

    negocio_custom = tmp_path / "negocio_custom.json"
    negocio_custom.write_text(
        json.dumps(
            {"erp": {"nombre": "MIERP", "prefijos_archivo": ["mierp", "erp"]}},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_custom))
    config_negocio.recargar_negocio()

    inp = sandbox_env["examples_dir"] / "subdiarios_iva" / "input"
    dir_erp = get_path("subdiarios_iva", "1_Entrada/erp")
    dir_arca = get_path("subdiarios_iva", "1_Entrada/arca")

    shutil.copy2(inp / "ERP_Compras_2026_01.xlsx", dir_erp / "MIERP_Compras_2026_01.xlsx")
    shutil.copy2(inp / "ERP_Ventas_2026_01.xlsx", dir_erp / "MIERP_Ventas_2026_01.xlsx")
    for f in inp.glob("ARCA_*.xlsx"):
        shutil.copy2(f, dir_arca / f.name)

    try:
        assert ejecutar_conciliacion_subdiario_compras("01", "2026") is True
        assert conciliar_subdiario_ventas(mes="01", anio="2026") is True

        out_compras = get_path(
            "subdiarios_iva", "2_Resultados/compras/2026_01 - Conciliacion Subdiario Compras.xlsx"
        )
        out_ventas = get_path(
            "subdiarios_iva", "2_Resultados/ventas/2026_01 - Conciliacion Subdiario Ventas.xlsx"
        )
        assert out_compras.exists()
        assert out_ventas.exists()

        for out_xlsx in (out_compras, out_ventas):
            wb = openpyxl.load_workbook(out_xlsx, data_only=True)
            try:
                assert wb.sheetnames == ["1_Resumen", "2_Revisar", "3_Exactos"]
                headers_rev = [wb["2_Revisar"].cell(row=1, column=c).value for c in range(1, 18)]
                assert "Comp. MIERP" in headers_rev
                assert "Total MIERP" in headers_rev
                assert "Fila MIERP" in headers_rev
                titulo_res = str(wb["1_Resumen"]["A1"].value or "")
                assert "MIERP" in titulo_res
            finally:
                wb.close()
    finally:
        monkeypatch.undo()
        config_negocio.recargar_negocio()


def test_conciliacion_bancaria_overrides_y_erp_custom(
    sandbox_env: dict[str, Path],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica `bancos.patrones_erp_extra` y prefijo/etiqueta ERP custom en `conciliacion_bancaria`."""
    if not modulo_disponible("sr_backoffice.conciliacion_bancaria"):
        pytest.skip("Módulo conciliacion_bancaria no disponible en disco.")

    from sr_backoffice.conciliacion_bancaria.cfg_mapeador import resolver_concepto_estandar_erp
    from sr_backoffice.conciliacion_bancaria.run_conciliador import ejecutar_conciliacion

    negocio_custom = tmp_path / "negocio_bancos_custom.json"
    negocio_custom.write_text(
        json.dumps(
            {
                "erp": {"nombre": "MIERP", "prefijos_archivo": ["mierp", "erp"]},
                "bancos": {
                    "entidades_habilitadas": ["galicia"],
                    "patrones_erp_extra": {
                        "DESCUENTO_VALORES": {"comprobantes": ["COD_VAL_CUSTOM"]},
                        "COMERCIO_EXTERIOR": {"patrones": ["PROVEEDOR_EXT_DEMO"]},
                    },
                },
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_custom))
    config_negocio.recargar_negocio()

    try:
        assert resolver_concepto_estandar_erp("COD_VAL_CUSTOM", "Operación X", "OPERATIVO") == "DESCUENTO_VALORES"
        assert resolver_concepto_estandar_erp("OP", "Pago PROVEEDOR_EXT_DEMO", "OPERATIVO") == "COMERCIO_EXTERIOR"

        ex = sandbox_env["examples_dir"] / "conciliacion_bancaria" / "input"
        dir_gal = get_path("conciliacion_bancaria", "1_Entrada/galicia")
        dir_gal.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ex / "2026_01-erp-galicia_demo.xlsx", dir_gal / "2026_01-mierp-galicia_demo.xlsx")
        shutil.copy2(ex / "2026_01-Movimientos-Galicia_demo.csv", dir_gal / "2026_01-Movimientos-Galicia_demo.csv")

        out_xlsx = ejecutar_conciliacion(banco="Galicia", periodo="2026-01", verbose=False)
        assert out_xlsx.exists()

        wb = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            assert "Pendientes MIERP" in wb.sheetnames
        finally:
            wb.close()
    finally:
        monkeypatch.undo()
        config_negocio.recargar_negocio()


def test_nivelacion_precios_tienda_custom(
    sandbox_env: dict[str, Path],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica que `nivelacion_precios` despacha códigos de tienda custom por `plataforma` vía `SR_NEGOCIO_FILE`."""
    if not modulo_disponible("sr_backoffice.nivelacion_precios"):
        pytest.skip("Módulo nivelacion_precios no disponible en disco.")

    from sr_backoffice.nivelacion_precios.run_actualizar import ejecutar_lote

    negocio_custom = tmp_path / "negocio_precios_custom.json"
    negocio_custom.write_text(
        json.dumps(
            {
                "erp": {"nombre": "MIERP"},
                "tiendas": [
                    {
                        "codigo": "ML",
                        "nombre": "Mercado Libre",
                        "plataforma": "mercadolibre",
                        "orden": 1,
                        "habilitada": True,
                        "precios_web": {"habilitado": True, "recargo_pct": 10.0, "regla_redondeo": "DEFAULT"},
                    },
                    {
                        "codigo": "TN",
                        "nombre": "Tienda Nube",
                        "plataforma": "tiendanube",
                        "orden": 2,
                        "habilitada": True,
                        "precios_web": {"habilitado": True, "recargo_pct": 0.0, "regla_redondeo": "DEFAULT"},
                    },
                    {
                        "codigo": "DS",
                        "nombre": "Tienda Woo Custom",
                        "plataforma": "woocommerce",
                        "orden": 3,
                        "habilitada": True,
                        "precios_web": {"habilitado": True, "recargo_pct": 0.0, "regla_redondeo": "DEFAULT"},
                    },
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_custom))
    config_negocio.recargar_negocio()

    try:
        inp_dir = sandbox_env["examples_dir"] / "nivelacion_precios" / "input"
        dir_maestro = get_path("nivelacion_precios", "3_Maestro")
        dir_lote = get_path("nivelacion_precios", "1_Entrada_Lotes") / "DEMO_CUSTOM"
        dir_maestro.mkdir(parents=True, exist_ok=True)
        dir_lote.mkdir(parents=True, exist_ok=True)

        shutil.copy2(
            inp_dir / "maestro_equivalencias_demo.xlsx",
            dir_maestro / "Maestro_Equivalencias_Web.xlsx",
        )
        for nombre in (
            "lista_nueva_costos_demo.xlsx",
            "export_mercadolibre_demo.xlsx",
            "export_tiendanube_demo.csv",
            "export_woocommerce_demo.csv",
        ):
            shutil.copy2(inp_dir / nombre, dir_lote / nombre)

        salidas = ejecutar_lote("DEMO_CUSTOM")
        assert salidas["DS"] is not None and Path(salidas["DS"]).exists()
        assert Path(salidas["DS"]).name == "Importar_DS_DEMO_CUSTOM.csv"
        assert salidas["comparativa"] is not None and Path(salidas["comparativa"]).exists()
        assert salidas["lista_web_sin_iva"] is not None and Path(salidas["lista_web_sin_iva"]).exists()

        wb_comp = openpyxl.load_workbook(salidas["comparativa"], data_only=True)
        try:
            assert "Detalle DS" in wb_comp.sheetnames
        finally:
            wb_comp.close()

        wb_erp = openpyxl.load_workbook(salidas["lista_web_sin_iva"], data_only=True)
        try:
            assert "Lista_MIERP_Sin_IVA" in wb_erp.sheetnames
        finally:
            wb_erp.close()
    finally:
        monkeypatch.undo()
        config_negocio.recargar_negocio()


def test_conciliaciones_mp_cuentas_y_tienda_custom(
    sandbox_env: dict[str, Path],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica que `conciliaciones_mp` respeta cuentas billetera, CF y tienda woocommerce custom vía `SR_NEGOCIO_FILE`."""
    if not modulo_disponible("sr_backoffice.conciliaciones_mp"):
        pytest.skip("Módulo conciliaciones_mp no disponible en disco.")

    from sr_backoffice.conciliaciones_mp.billetera_mp.run_billetera import ejecutar_orquestador_billetera
    from sr_backoffice.conciliaciones_mp.tiendas.run_tiendas import ejecutar_orquestador_tiendas

    negocio_custom = tmp_path / "negocio_mp_custom.json"
    negocio_custom.write_text(
        json.dumps(
            {
                "erp": {
                    "nombre": "MIERP",
                    "cliente_consumidor_final": "CF_CUSTOM",
                    "cuentas_billetera_mp": {
                        "neto": "CUENTA_NETO",
                        "retenciones": "CUENTA_RET",
                        "comisiones": "CUENTA_COM",
                    },
                },
                "tiendas": [
                    {
                        "codigo": "ML",
                        "nombre": "Mercado Libre",
                        "plataforma": "mercadolibre",
                        "orden": 1,
                        "habilitada": True,
                        "color_excel": "D9EAD3",
                        "mp": {
                            "clasificar": {"canal_contiene": ["MERCADO LIBRE"], "id_prefijo": "200"},
                            "comprimir_ventana_seg": 3,
                            "cancelaciones_negativas": True,
                            "pasadas": ["NETO", "BRUTO", "NETO_ENVIO"],
                            "ajustes_envio_fijos": [7000, 7470],
                            "clientes_erp_legacy": [],
                        },
                        "analytics": {"vendedores": [7000]},
                    },
                    {
                        "codigo": "TN",
                        "nombre": "Tienda Nube",
                        "plataforma": "tiendanube",
                        "orden": 2,
                        "habilitada": True,
                        "color_excel": "CFE2F3",
                        "mp": {
                            "clasificar": {"id_rango_numerico": [1700000000, 2300000000]},
                            "pasadas": ["NETO", "BRUTO"],
                            "clientes_erp_legacy": [],
                        },
                    },
                    {
                        "codigo": "SH",
                        "nombre": "Shop Custom",
                        "plataforma": "woocommerce",
                        "orden": 3,
                        "habilitada": True,
                        "color_excel": "FFF2CC",
                        "mp": {
                            "clasificar": {"id_prefijo": "SHOPCUSTOM"},
                            "pasadas": ["NETO", "BRUTO"],
                            "clientes_erp_legacy": [],
                        },
                    },
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_custom))
    config_negocio.recargar_negocio()

    try:
        ex_inp = sandbox_env["examples_dir"] / "conciliaciones_mp" / "input"
        dir_ent = get_path("conciliaciones_mp", "1_Entrada")
        _copiar_arbol(ex_inp, dir_ent)

        # Adaptar cliente CF y prefijo tienda woocommerce en los archivos copiados al sandbox
        f_pt = dir_ent / "comprobantes_pendientes" / "2026_01 - Pendientes Tiendas.xlsx"
        wb_pt = openpyxl.load_workbook(f_pt)
        for ws in wb_pt.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value == "CF_GENERAL":
                        cell.value = "CF_CUSTOM"
        wb_pt.save(f_pt)
        wb_pt.close()

        f_mp = dir_ent / "reportes_mp" / "2026_01 - Reporte MP.xlsx"
        wb_mp = openpyxl.load_workbook(f_mp)
        for ws in wb_mp.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and "WEBSTORE" in cell.value:
                        cell.value = cell.value.replace("WEBSTORE", "SHOPCUSTOM")
        wb_mp.save(f_mp)
        wb_mp.close()

        assert ejecutar_orquestador_tiendas("01", "2026") is True
        assert ejecutar_orquestador_billetera("01", "2026") is True

        out_tiendas = get_path("conciliaciones_mp", "2_Resultados/tiendas/2026_01 - Conciliacion Tiendas.xlsx")
        out_billetera = get_path(
            "conciliaciones_mp", "2_Resultados/billetera_mp/2026_01 - Conciliacion Billetera MP.xlsx"
        )
        assert out_tiendas.exists()
        assert out_billetera.exists()

        wb_t = openpyxl.load_workbook(out_tiendas, data_only=True)
        try:
            ws_cf = wb_t["CFINAL"]
            headers_cf = [ws_cf.cell(row=2, column=c).value for c in range(1, 10)]
            assert "CUENTA_NETO" in headers_cf
            assert "CUENTA_RET" in headers_cf
            assert "CUENTA_COM" in headers_cf
        finally:
            wb_t.close()

        wb_b = openpyxl.load_workbook(out_billetera, data_only=True)
        try:
            ws_rc = wb_b["Resumen Carteras"]
            headers_rc = [ws_rc.cell(row=1, column=c).value for c in range(1, 16)]
            assert "Neto MP (CUENTA_NETO)" in headers_rc
            assert "Retenciones (CUENTA_RET)" in headers_rc
            assert "Comisiones (CUENTA_COM)" in headers_rc
            grupos_rc = [ws_rc.cell(row=r, column=5).value for r in range(2, 7)]
            assert "SH" in grupos_rc
            ws_pl = wb_b["Plantilla Pendientes"]
            headers_pl = [ws_pl.cell(row=1, column=c).value for c in range(1, 9)]
            assert "Monto en Caja CUENTA_NETO" in headers_pl
        finally:
            wb_b.close()
    finally:
        monkeypatch.undo()
        config_negocio.recargar_negocio()


def test_analytics_ecommerce_reglas_y_tiendas_custom(
    sandbox_env: dict[str, Path],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica que `analytics_ecommerce` parametriza tiendas custom, `split_gastos` y `reclasificaciones_comprobantes` vía `SR_NEGOCIO_FILE`."""
    if not modulo_disponible("sr_backoffice.analytics_ecommerce"):
        pytest.skip("Módulo analytics_ecommerce no disponible en disco.")

    from sr_backoffice.analytics_ecommerce.run_contribucion_marginal import ejecutar_resumen_estadisticas
    from sr_backoffice.analytics_ecommerce.run_ingresos import ejecutar_pipeline_ingresos

    negocio_custom = tmp_path / "negocio_analytics_custom.json"
    negocio_custom.write_text(
        json.dumps(
            {
                "erp": {"nombre": "MIERP", "prefijos_archivo": ["mierp", "erp"]},
                "tiendas": [
                    {
                        "codigo": "ML",
                        "nombre": "Mercado Libre",
                        "plataforma": "mercadolibre",
                        "orden": 1,
                        "habilitada": True,
                        "analytics": {"fuente": "estadisticas_erp", "vendedores": [7000]},
                    },
                    {
                        "codigo": "SH",
                        "nombre": "Shop Propio",
                        "plataforma": "woocommerce",
                        "orden": 2,
                        "habilitada": True,
                        "analytics": {
                            "fuente": "estadisticas_erp",
                            "vendedores": [7003],
                            "vendedor_min": 9000,
                            "split_gastos": {"proveedor": "linkedstore", "pct": 0.25},
                        },
                    },
                    {
                        "codigo": "TN",
                        "nombre": "Tienda Nube",
                        "plataforma": "tiendanube",
                        "orden": 3,
                        "habilitada": True,
                        "analytics": {
                            "fuente": "estadisticas_erp",
                            "vendedores": [7001],
                            "split_gastos": {"proveedor": "linkedstore", "pct": 0.75},
                        },
                    },
                ],
                "reglas_excepcionales": {
                    "reclasificaciones_comprobantes": [
                        {
                            "comprobante": "FB 00006-00000107",
                            "destino_canal": "Ecommerce",
                            "destino_tienda": "SH",
                        }
                    ],
                    "mapeo_exacto_facturas_a": {},
                },
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_custom))
    config_negocio.recargar_negocio()

    try:
        inp = sandbox_env["examples_dir"] / "analytics_ecommerce" / "input"
        _copiar_arbol(inp / "listas_de_costos", get_path("analytics_ecommerce", "3_Maestros/listas_de_costos"))
        _copiar_arbol(inp / "estad_prod_cf", get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf"))
        _copiar_arbol(inp / "mayor_gastos", get_path("analytics_ecommerce", "1_Entrada/mayor_gastos"))
        _copiar_arbol(inp / "subdiario_ventas_erp", get_path("subdiarios_iva", "1_Entrada/erp"))

        ejecutar_pipeline_ingresos(periodo_desde="2026-01", periodo_hasta="2026-01")
        assert ejecutar_resumen_estadisticas(
            mes_desde="01",
            anio_desde="2026",
            mes_hasta="01",
            anio_hasta="2026",
            tiendas="TODAS",
            incluir_gastos=True,
        ) is True

        # 1. Verificar reclasificación excepcional y encabezados dinámicos en Ingresos
        out_ing = get_path(
            "analytics_ecommerce",
            "2_Resultados/ingresos/26_01-26_01 - Ventas_Consolidadas_Subdiario_Ecommerce.xlsx",
        )
        assert out_ing.exists()
        wb_ing = openpyxl.load_workbook(out_ing, data_only=True)
        try:
            ws_ec = wb_ing["Ecommerce"]
            row3_vals = [ws_ec.cell(row=3, column=c).value for c in range(1, ws_ec.max_column + 1)]
            assert "SHOP PROPIO (SH)" in row3_vals
            ws_det = wb_ing["Detalle Ecommerce"]
            comps_ecom = [str(ws_det.cell(row=r, column=3).value or "") for r in range(2, ws_det.max_row + 1)]
            tiendas_ecom = [str(ws_det.cell(row=r, column=7).value or "") for r in range(2, ws_det.max_row + 1)]
            assert any("00006-00000107" in c for c in comps_ecom), f"No se reclasificó FB 00006-00000107: {comps_ecom}"
            assert "SH" in tiendas_ecom
        finally:
            wb_ing.close()

        # 2. Verificar solapa custom SH y split_gastos 25%/75% en Contribución Marginal y JSON gastos
        gastos_json = get_path("analytics_ecommerce", "1_Entrada/mayor_gastos/gastos_servicios.json")
        datos_g = json.loads(gastos_json.read_text(encoding="utf-8"))
        assert datos_g["grupos"]["SH"]["mensual"]["2026-01"]["Cargos-Comisiones"] == pytest.approx(300.0, abs=0.01)
        assert datos_g["grupos"]["TN"]["mensual"]["2026-01"]["Cargos-Comisiones"] == pytest.approx(900.0, abs=0.01)

        dir_cm = get_path("analytics_ecommerce", "2_Resultados/contribucion_marginal")
        cands_cm = sorted(dir_cm.glob("2026_01_a_2026_01 - Resumen Costos TODAS*.xlsx"))
        assert cands_cm
        wb_cm = openpyxl.load_workbook(cands_cm[-1], data_only=True)
        try:
            assert "SH" in wb_cm.sheetnames
            assert "ML" in wb_cm.sheetnames
            assert "TN" in wb_cm.sheetnames
            assert "WC" not in wb_cm.sheetnames
        finally:
            wb_cm.close()
    finally:
        monkeypatch.undo()
        config_negocio.recargar_negocio()
