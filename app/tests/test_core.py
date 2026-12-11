"""
Tests unitarios e integración del núcleo transversal (`sr_backoffice.core`).
Cubre:
- `paths.py`: anclas físicas, resolución dinámica por slug y override `SR_DATA_DIR` / `PROV_ARCHIVE_DIR`.
- `sync_carpetas.py`: estructura, insert & shift (4->2 y 4->7) en 2 fases, `mover_orden_gui`, `renombrar_modulo`.
- `decimal_utils.py`: aritmética exacta `Decimal`, redondeo contable y guardado resiliente `PermissionError`.
- `comprobantes.py`: normalización AFIP/ERP/ARCA y nombres de archivo.
- `erp_compras.py`: limpieza de CUIT, parsing de comprobantes y lectura real de subdiario sintético.
- `golden_master.py`: comparación exacta texto/CRLF y Excel con tolerancia Decimal y timestamps.
"""

from __future__ import annotations

import shutil
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
import pytest

from sr_backoffice.core import (
    comprobantes,
    decimal_utils,
    erp_compras,
    golden_master,
    paths,
    sync_carpetas,
)


# ==============================================================================
# 1. PATHS Y OVERRIDE DE ENTORNO
# ==============================================================================
def test_paths_anclas_y_override_entorno(sandbox_env: dict[str, Path]) -> None:
    assert paths.DIR_APP.name == "app"
    assert paths.DIR_SUITE == paths.DIR_APP.parent
    assert (paths.DIR_CONFIG / "modulos.json").exists()
    assert (paths.DIR_CONFIG / "entorno.json").exists()
    assert paths.DIR_EXAMPLES.exists()

    assert paths.get_datos_root().resolve() == sandbox_env["datos_root"]
    assert paths.get_external_path("PROV_ARCHIVE_DIR").resolve() == sandbox_env["prov_archive"]
    assert paths.get_external_path("GOLDEN_MASTER_DIR").resolve() == sandbox_env["golden_dir"]

    modulos = paths.listar_modulos(orden="id")
    assert len(modulos) == 7
    assert [m["id"] for m in modulos] == ["01", "02", "03", "04", "05", "06", "07"]
    for m in modulos:
        assert m["ruta"].resolve().is_relative_to(sandbox_env["datos_root"])
        assert m["ruta"].exists()

    deps_prov = paths.get_dependencias_modulo("facturas_proveedores")
    assert len(deps_prov) == 1
    assert deps_prov[0]["modulo"] == "subdiarios_iva"
    assert deps_prov[0]["ruta"] == paths.get_path("subdiarios_iva", "1_Entrada/erp")

    # Sistema aislado y redirección transparente de _cache -> 99_Sistema_No_Tocar/_cache/<slug>/
    sistema_dir = paths.get_sistema_dir()
    assert sistema_dir == sandbox_env["datos_root"] / "99_Sistema_No_Tocar"
    assert sistema_dir.exists()
    cache_prov = paths.get_path("facturas_proveedores", "_cache")
    assert cache_prov == sistema_dir / "_cache" / "facturas_proveedores"
    assert cache_prov.exists()
    assert (
        paths.get_path("facturas_proveedores", "_cache/prov_estado_carga_erp.json")
        == cache_prov / "prov_estado_carga_erp.json"
    )
    assert (
        paths.get_path("analytics_ecommerce", "_cache/segmentados")
        == sistema_dir / "_cache" / "analytics_ecommerce" / "segmentados"
    )

    # Traducción neutra de prefijos heredados hacia Propuesta 1
    assert paths.get_path("subdiarios_iva", "entrada/erp") == paths.get_path("subdiarios_iva", "1_Entrada/erp")
    assert paths.get_path("subdiarios_iva", "resultados/compras") == paths.get_path("subdiarios_iva", "2_Resultados/compras")
    assert paths.get_path("analytics_ecommerce", "maestros/listas_de_costos") == paths.get_path(
        "analytics_ecommerce", "3_Maestros/listas_de_costos"
    )
    assert paths.get_path("nivelacion_precios", "lotes") == paths.get_path("nivelacion_precios", "1_Entrada_Lotes")
    assert paths.get_path("nivelacion_precios", "_maestro") == paths.get_path("nivelacion_precios", "3_Maestro")
    assert paths.get_path("facturas_proveedores", "_duplicados") == paths.get_path(
        "facturas_proveedores", "3_Revisar/duplicados"
    )
    assert paths.get_path("facturas_proveedores", "_error_revision") == paths.get_path(
        "facturas_proveedores", "3_Revisar/error_revision"
    )

    with pytest.raises(KeyError):
        paths.get_module_dir("modulo_inexistente_xyz")


# ==============================================================================
# 2. SYNC CARPETAS: INSERT & SHIFT (4->2 y 4->7) EN 2 FASES + GUI + RENOMBRE
# ==============================================================================
def test_sync_carpetas_shift_4_a_2_y_4_a_7(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # Limpiar overrides de SO para que el config_path temporal resuelva ../datos propio
    monkeypatch.delenv("SR_DATA_DIR", raising=False)
    monkeypatch.delenv("PROV_ARCHIVE_DIR", raising=False)
    monkeypatch.delenv("GOLDEN_MASTER_DIR", raising=False)

    cfg_dir = tmp_path / "app" / "config"
    cfg_dir.mkdir(parents=True)
    shutil.copy2(paths.DIR_CONFIG / "modulos.json", cfg_dir / "modulos.json")
    shutil.copy2(paths.DIR_CONFIG / "entorno.json", cfg_dir / "entorno.json")
    cfg_path = cfg_dir / "modulos.json"

    sync_carpetas.asegurar_estructura(
        config_path=cfg_path,
        entorno_dir=cfg_dir,
        crear_gitkeep=True,
        crear_accesos=False,
    )
    datos_root = paths.get_datos_root(config_path=cfg_path, entorno_dir=cfg_dir)
    assert datos_root == (tmp_path / "datos").resolve()

    # Sembrar archivo testigo en cada uno de los 7 módulos
    for m in paths.listar_modulos(config_path=cfg_path, entorno_dir=cfg_dir):
        (m["ruta"] / f"testigo_{m['slug']}.txt").write_text(m["slug"], encoding="utf-8")

    # A) SUBIR CON DESPLAZAMIENTO (4 -> 2): subdiarios_iva (04) -> 02
    res_up = sync_carpetas.mover_modulo(
        "subdiarios_iva",
        nueva_posicion=2,
        sincronizar_gui=True,
        aplicar_en_disco=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )
    assert [(s, i) for s, i, _ in res_up["nuevo_orden_id"]] == [
        ("conciliacion_bancaria", "01"),
        ("subdiarios_iva", "02"),
        ("conciliaciones_mp", "03"),
        ("facturas_proveedores", "04"),
        ("analytics_ecommerce", "05"),
        ("nivelacion_precios", "06"),
        ("etiquetas_zpl", "07"),
    ]
    assert (datos_root / "02_Conciliacion_Subdiarios_IVA" / "testigo_subdiarios_iva.txt").read_text(encoding="utf-8") == "subdiarios_iva"
    assert (datos_root / "03_Conciliaciones_MP" / "testigo_conciliaciones_mp.txt").read_text(encoding="utf-8") == "conciliaciones_mp"
    assert (datos_root / "04_Facturas_Proveedores" / "testigo_facturas_proveedores.txt").read_text(encoding="utf-8") == "facturas_proveedores"

    # Dependencia de facturas_proveedores se actualiza en cascada
    deps_prov = paths.get_dependencias_modulo("facturas_proveedores", config_path=cfg_path, entorno_dir=cfg_dir)
    assert deps_prov[0]["ruta"] == datos_root / "02_Conciliacion_Subdiarios_IVA" / "1_Entrada" / "erp"

    # B) BAJAR CON DESPLAZAMIENTO (4 -> 7): facturas_proveedores (ahora 04) -> 07
    res_down = sync_carpetas.mover_modulo(
        "facturas_proveedores",
        nueva_posicion=7,
        sincronizar_gui=True,
        aplicar_en_disco=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )
    assert [(s, i) for s, i, _ in res_down["nuevo_orden_id"]] == [
        ("conciliacion_bancaria", "01"),
        ("subdiarios_iva", "02"),
        ("conciliaciones_mp", "03"),
        ("analytics_ecommerce", "04"),
        ("nivelacion_precios", "05"),
        ("etiquetas_zpl", "06"),
        ("facturas_proveedores", "07"),
    ]
    assert (datos_root / "07_Facturas_Proveedores" / "testigo_facturas_proveedores.txt").read_text(encoding="utf-8") == "facturas_proveedores"
    assert (datos_root / "04_Analytics_Ecommerce" / "testigo_analytics_ecommerce.txt").read_text(encoding="utf-8") == "analytics_ecommerce"

    # C) MOVER SOLO ORDEN GUI (sin tocar carpetas en disco)
    nuevo_gui = sync_carpetas.mover_orden_gui("etiquetas_zpl", nueva_posicion_gui=1, config_path=cfg_path)
    assert nuevo_gui[0] == ("etiquetas_zpl", 1)
    assert (datos_root / "06_Conversor_Etiquetas_ZPL").exists()

    # D) RENOMBRAR MÓDULO (propagación en disco y cascada)
    renombres = sync_carpetas.renombrar_modulo(
        "subdiarios_iva",
        nuevo_nombre="Subdiarios_Fiscales_IVA",
        nuevo_titulo_gui="Subdiarios Fiscales",
        aplicar_en_disco=True,
        config_path=cfg_path,
        entorno_dir=cfg_dir,
    )
    assert len(renombres) == 1
    assert (datos_root / "02_Subdiarios_Fiscales_IVA" / "testigo_subdiarios_iva.txt").read_text(encoding="utf-8") == "subdiarios_iva"
    deps_prov_post = paths.get_dependencias_modulo("facturas_proveedores", config_path=cfg_path, entorno_dir=cfg_dir)
    assert deps_prov_post[0]["ruta"] == datos_root / "02_Subdiarios_Fiscales_IVA" / "1_Entrada" / "erp"


# ==============================================================================
# 3. DECIMAL UTILS Y GUARDADO RESILIENTE
# ==============================================================================
@pytest.mark.parametrize(
    "raw, esperado",
    [
        ("$ 1.234,56", Decimal("1234.56")),
        ("1,234.56", Decimal("1234.56")),
        ("(500,25)", Decimal("-500.25")),
        ("-1.000,00", Decimal("-1000.00")),
        ("250,5", Decimal("250.5")),
        (150, Decimal("150")),
        (Decimal("99.99"), Decimal("99.99")),
        (None, Decimal("0.00")),
        ("", Decimal("0.00")),
        ("-", Decimal("0.00")),
        (float("nan"), Decimal("0.00")),
        (True, Decimal("0.00")),
    ],
)
def test_parse_decimal(raw: Any, esperado: Decimal) -> None:
    assert decimal_utils.parse_decimal(raw) == esperado


def test_redondear_moneda_half_up() -> None:
    assert decimal_utils.redondear_moneda(Decimal("10.005")) == Decimal("10.01")
    assert decimal_utils.redondear_moneda(Decimal("10.004")) == Decimal("10.00")
    assert decimal_utils.redondear_moneda(Decimal("-1.235")) == Decimal("-1.24")


def test_guardar_workbook_resiliente_y_fallback_permission_error(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    wb.active["A1"] = "OK"
    destino = tmp_path / "reporte.xlsx"

    ruta_ok, bloqueado_ok = decimal_utils.guardar_workbook_resiliente(wb, destino)
    assert ruta_ok == destino
    assert bloqueado_ok is False
    assert destino.exists()

    # Simular archivo bloqueado por Excel en el primer save()
    class _FakeLockedWorkbook:
        def __init__(self) -> None:
            self.calls: list[Path] = []

        def save(self, path: Path) -> None:
            p = Path(path)
            self.calls.append(p)
            if p == destino:
                raise PermissionError("Bloqueado por Excel")
            p.write_bytes(b"fallback-ok")

    fake_wb = _FakeLockedWorkbook()
    ruta_alt, bloqueado_alt = decimal_utils.guardar_workbook_resiliente(fake_wb, destino)
    assert bloqueado_alt is True
    assert ruta_alt == tmp_path / "reporte_actualizado.xlsx"
    assert ruta_alt.exists()


# ==============================================================================
# 4. COMPROBANTES Y COMPRAS ERP
# ==============================================================================
def test_comprobantes_normalizacion() -> None:
    assert comprobantes.normalizar_tipo_erp("FACPA") == "FACTURA_A"
    assert comprobantes.normalizar_tipo_erp("N/C P") == "NOTA_CREDITO_A"
    assert comprobantes.normalizar_tipo_erp("feb") == "FACTURA_B"
    assert comprobantes.normalizar_tipo_erp("") == "DESCONOCIDO"

    assert comprobantes.normalizar_tipo_arca("1 - FACTURA A") == "FACTURA_A"
    assert comprobantes.normalizar_tipo_arca("203 - NOTA DE CRÉDITO ELECTRÓNICA MIPYMES (FCE) A") == "NOTA_CREDITO_A"
    assert comprobantes.normalizar_tipo_arca("3 - NOTA DE CREDITO A") == "NOTA_CREDITO_A"

    assert comprobantes.familia_comprobante("FACTURA_A") == "FACTURA"
    assert comprobantes.familia_comprobante("NCPA") == "NOTA_CREDITO"
    assert comprobantes.familia_comprobante("NDPA") == "NOTA_DEBITO"
    assert comprobantes.familia_comprobante("RECIBO_A") == "RECIBO"

    assert comprobantes.tipo_erp_desde_codigo_afip("1") == "FACPA"
    assert comprobantes.tipo_erp_desde_codigo_afip("003") == "NCPA"
    assert comprobantes.tipo_archivo_desde_comprobante("003") == "Nota_de_Credito_A"
    assert comprobantes.tipo_archivo_desde_comprobante("FACPA") == "Factura_A"


def test_erp_compras_parser() -> None:
    assert erp_compras.clean_cuit("30-71234567-9") == "30712345679"
    assert erp_compras.clean_cuit(None) == ""

    comp_s, pfx, canon, pv, num = erp_compras.parse_erp_comp("FACPA 00001-00000141")
    assert (comp_s, pfx, canon, pv, num) == ("FACPA 00001-00000141", "FACPA", "FACTURA_A", 1, 141)

    _, pfx2, canon2, pv2, num2 = erp_compras.parse_erp_comp("N/C P 00008-00000420")
    assert (pfx2, canon2, pv2, num2) == ("N/C P", "NOTA_CREDITO_A", 8, 420)

    demo_erp = paths.DIR_EXAMPLES / "facturas_proveedores" / "input" / "erp_compras_demo_2026_01.xlsx"
    filas = erp_compras.leer_erp(demo_erp)
    assert len(filas) >= 1
    primera = filas[0]
    assert primera["tipo_canonico"] == "FACTURA_A"
    assert primera["pv"] > 0
    assert primera["num"] > 0
    assert len(primera["cuit"]) == 11


# ==============================================================================
# 5. GOLDEN MASTER (TEXTO Y EXCEL)
# ==============================================================================
def test_golden_master_texto_y_excel(tmp_path: Path) -> None:
    t1 = tmp_path / "a.txt"
    t2 = tmp_path / "b.txt"
    t3 = tmp_path / "c.txt"
    t1.write_bytes(b"linea 1\r\nlinea 2\r\n")
    t2.write_bytes(b"linea 1\nlinea 2\n")
    t3.write_bytes(b"linea 1\nlinea DISTINTA\n")

    assert golden_master.comparar_texto(t1, t2)["ok"] is True
    res_diff_txt = golden_master.comparar_texto(t1, t3)
    assert res_diff_txt["ok"] is False
    assert res_diff_txt["diferencias"]

    x1 = tmp_path / "x1.xlsx"
    x2 = tmp_path / "x2.xlsx"
    x3 = tmp_path / "x3.xlsx"

    for ruta, ts, monto in [
        (x1, "Generado: 2026-01-15 10:00:00", 1234.56),
        (x2, "Generado: 2026-12-02 18:45:12", 1234.56),
        (x3, "Generado: 2026-12-02 18:45:12", 1235.00),
    ]:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Resumen"
        ws["A1"] = ts
        ws["B1"] = monto
        wb.save(ruta)
        wb.close()

    assert golden_master.comparar_excel(x1, x2, tolerancia=Decimal("0.00"), ignorar_timestamps=False)["ok"] is False
    assert golden_master.comparar_excel(x1, x2, tolerancia=Decimal("0.00"), ignorar_timestamps=True)["ok"] is True

    res_delta = golden_master.comparar_excel(x1, x3, tolerancia=Decimal("0.00"), ignorar_timestamps=True)
    assert res_delta["ok"] is False
    assert any("delta=" in d for d in res_delta["diferencias"])
