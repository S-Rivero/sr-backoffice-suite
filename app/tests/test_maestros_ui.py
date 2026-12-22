"""
Pruebas automatizadas del editor de Mapeos y Maestros de Equivalencias.
100% aisladas en `tmp_path` (sin modificar `app/config/negocio.local.json` ni `datos/`).
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import pytest

from sr_backoffice.core import comprobantes, config_negocio, paths
from sr_backoffice.gui import app as gui_main
from sr_backoffice.gui.components import render_editor_maestros
from sr_backoffice.gui.tabs import tab_config


def test_guardar_erp_mapeos_locales_preserva_otras_claves_y_limpia_vacios(
    tmp_path: Path,
) -> None:
    """`guardar_erp_mapeos_locales()` preserva todas las demás claves de `negocio.local.json`."""
    ruta_local = tmp_path / "negocio.local.json"
    estado_previo = {
        "_nota": "config privada de prueba",
        "erp": {
            "nombre": "ERP_LOCAL_TEST",
            "cliente_consumidor_final": "CF_LOCAL",
        },
        "tiendas": [{"codigo": "ML", "nombre": "Tienda ML", "habilitada": True}],
        "bancos": {"entidades_habilitadas": ["galicia"]},
        "proveedores": [{"id": "andreani", "habilitado": True}],
        "reglas_excepcionales": {"mapeo_exacto_facturas_a": {"1001": "CTA_1"}},
    }
    ruta_local.write_text(
        json.dumps(estado_previo, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )

    guardado = config_negocio.guardar_erp_mapeos_locales(
        mapeo_tipos_erp={"facpx": "factura_a"},
        mapeo_tipos_arca={"98 - comprobante demo": "nota_credito_a"},
        equivalencias_tipos={"tipo_especial": ["factura_a", "tipo_especial"]},
        config_dir=tmp_path,
    )
    assert guardado == ruta_local

    leido = config_negocio.leer_negocio_local(config_dir=tmp_path)
    assert leido["_nota"] == "config privada de prueba"
    assert leido["erp"]["nombre"] == "ERP_LOCAL_TEST"
    assert leido["erp"]["cliente_consumidor_final"] == "CF_LOCAL"
    assert leido["erp"]["mapeo_tipos_erp"] == {"FACPX": "FACTURA_A"}
    assert leido["erp"]["mapeo_tipos_arca"] == {"98 - COMPROBANTE DEMO": "NOTA_CREDITO_A"}
    assert leido["erp"]["equivalencias_tipos"] == {
        "TIPO_ESPECIAL": ["FACTURA_A", "TIPO_ESPECIAL"]
    }
    assert leido["tiendas"] == estado_previo["tiendas"]
    assert leido["bancos"] == estado_previo["bancos"]
    assert leido["proveedores"] == estado_previo["proveedores"]
    assert leido["reglas_excepcionales"] == estado_previo["reglas_excepcionales"]

    # Vaciar una clave puntual la elimina sin romper el resto de `erp`
    config_negocio.guardar_erp_mapeos_locales(
        mapeo_tipos_erp={},
        config_dir=tmp_path,
    )
    leido_after = config_negocio.leer_negocio_local(config_dir=tmp_path)
    assert "mapeo_tipos_erp" not in leido_after["erp"]
    assert leido_after["erp"]["nombre"] == "ERP_LOCAL_TEST"
    assert leido_after["erp"]["mapeo_tipos_arca"] == {
        "98 - COMPROBANTE DEMO": "NOTA_CREDITO_A"
    }
    assert leido_after["erp"]["equivalencias_tipos"] == {
        "TIPO_ESPECIAL": ["FACTURA_A", "TIPO_ESPECIAL"]
    }


def test_obtener_tabla_mapeos_vigente_con_override_y_default(tmp_path: Path) -> None:
    """Expone valor vigente con override transparente y metadata de default/solo-local."""
    # Sin negocio.local.json: todo es default de fábrica
    tablas_base = comprobantes.obtener_tabla_mapeos_vigente(config_dir=tmp_path)
    assert set(tablas_base.keys()) == {
        "erp_a_canonico",
        "arca_a_canonico",
        "equivalencias_cruce",
    }
    fila_facpa_base = next(
        f for f in tablas_base["erp_a_canonico"] if f["clave"] == "FACPA"
    )
    assert fila_facpa_base["valor_vigente"] == "FACTURA_A"
    assert fila_facpa_base["valor_default"] == "FACTURA_A"
    assert fila_facpa_base["es_personalizado"] is False
    assert fila_facpa_base["es_solo_local"] is False

    # Aplicar override sobre default + fila solo-local + equivalencia personalizada
    config_negocio.guardar_erp_mapeos_locales(
        mapeo_tipos_erp={"FACPA": "FACTURA_B", "SIGLA_CUSTOM": "FACTURA_C"},
        equivalencias_tipos={
            "LIQUIDACION_A": ["FACTURA_A", "LIQUIDACION_A"],
            "EQUIV_LOCAL": ["FACTURA_B", "EQUIV_LOCAL"],
        },
        config_dir=tmp_path,
    )

    tablas = comprobantes.obtener_tabla_mapeos_vigente(config_dir=tmp_path)
    by_key_erp = {f["clave"]: f for f in tablas["erp_a_canonico"]}
    assert by_key_erp["FACPA"]["valor_vigente"] == "FACTURA_B"
    assert by_key_erp["FACPA"]["valor_default"] == "FACTURA_A"
    assert by_key_erp["FACPA"]["es_personalizado"] is True
    assert by_key_erp["FACPA"]["es_solo_local"] is False

    assert by_key_erp["SIGLA_CUSTOM"]["valor_vigente"] == "FACTURA_C"
    assert by_key_erp["SIGLA_CUSTOM"]["valor_default"] is None
    assert by_key_erp["SIGLA_CUSTOM"]["es_personalizado"] is True
    assert by_key_erp["SIGLA_CUSTOM"]["es_solo_local"] is True

    by_key_eq = {f["clave"]: f for f in tablas["equivalencias_cruce"]}
    assert by_key_eq["LIQUIDACION_A"]["valor_vigente"] == ["FACTURA_A", "LIQUIDACION_A"]
    assert by_key_eq["LIQUIDACION_A"]["valor_default"] == [
        "FACTURA_A",
        "LIQUIDACION_A",
        "RESUMEN_BANCARIO",
    ]
    assert by_key_eq["LIQUIDACION_A"]["es_personalizado"] is True
    assert by_key_eq["LIQUIDACION_A"]["es_solo_local"] is False
    assert by_key_eq["EQUIV_LOCAL"]["es_solo_local"] is True

    # Lista de tipos canónicos disponibles ordenada y deduplicada
    canonicos = comprobantes.obtener_tipos_canonicos_disponibles()
    assert canonicos == sorted(set(canonicos))
    for esperado in ("FACTURA_A", "NOTA_CREDITO_A", "RESUMEN_BANCARIO", "LIQUIDACION_A"):
        assert esperado in canonicos


def test_calcular_overrides_desde_borrador_diff_minimo(tmp_path: Path) -> None:
    """Persiste únicamente el diff mínimo respecto a `core/comprobantes.json`."""
    tablas = comprobantes.obtener_tabla_mapeos_vigente(config_dir=tmp_path)

    # Sin modificaciones -> diff vacío
    assert comprobantes.calcular_overrides_desde_borrador(
        "erp_a_canonico", tablas["erp_a_canonico"]
    ) == {}
    assert comprobantes.calcular_overrides_desde_borrador(
        "arca_a_canonico", tablas["arca_a_canonico"]
    ) == {}
    assert comprobantes.calcular_overrides_desde_borrador(
        "equivalencias_cruce", tablas["equivalencias_cruce"]
    ) == {}

    # Modificar una fila de fábrica y agregar una local
    borrador_erp = [dict(f) for f in tablas["erp_a_canonico"]]
    for fila in borrador_erp:
        if fila["clave"] == "FACPA":
            fila["valor_vigente"] = "FACTURA_M"
    borrador_erp.append(
        {
            "clave": "NUEVA_SIGLA",
            "valor_vigente": "NOTA_DEBITO_A",
            "valor_default": None,
            "es_personalizado": True,
            "es_solo_local": True,
        }
    )

    diff_erp = comprobantes.calcular_overrides_desde_borrador("erp_a_canonico", borrador_erp)
    assert diff_erp == {
        "FACPA": "FACTURA_M",
        "NUEVA_SIGLA": "NOTA_DEBITO_A",
    }

    # Restaurar FACPA a su default la elimina del diff
    for fila in borrador_erp:
        if fila["clave"] == "FACPA":
            fila["valor_vigente"] = fila["valor_default"]
    diff_restaurado = comprobantes.calcular_overrides_desde_borrador(
        "erp_a_canonico", borrador_erp
    )
    assert diff_restaurado == {"NUEVA_SIGLA": "NOTA_DEBITO_A"}

    # Equivalencias de cruce: cambio mínimo y restauración
    borrador_eq = [
        {"clave": f["clave"], "valor_vigente": list(f["valor_vigente"])}
        for f in tablas["equivalencias_cruce"]
    ]
    for fila in borrador_eq:
        if fila["clave"] == "TIQUE_FACTURA_A":
            fila["valor_vigente"] = ["FACTURA_A", "TIQUE_FACTURA_A", "RESUMEN_BANCARIO"]
    diff_eq = comprobantes.calcular_overrides_desde_borrador(
        "equivalencias_cruce", borrador_eq
    )
    assert diff_eq == {
        "TIQUE_FACTURA_A": ["FACTURA_A", "RESUMEN_BANCARIO", "TIQUE_FACTURA_A"]
    }

    with pytest.raises(ValueError):
        comprobantes.calcular_overrides_desde_borrador("tabla_invalida", [])


def test_integracion_en_vivo_normalizar_y_compatibles_con_negocio_local(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Tras guardar en `negocio.local.json`, los helpers de normalización y cruce responden en vivo."""
    cfg_dir = tmp_path / "config"
    cfg_dir.mkdir(parents=True)
    shutil.copy2(paths.DIR_CONFIG / "negocio.json", cfg_dir / "negocio.json")

    ruta_local = config_negocio.guardar_erp_mapeos_locales(
        mapeo_tipos_erp={"SIGLA_DEMO_ERP": "FACTURA_A"},
        mapeo_tipos_arca={"97 - COMPROBANTE LOCAL DEMO": "NOTA_CREDITO_A"},
        equivalencias_tipos={"TIPO_DEMO_CRUCE": ["FACTURA_A", "TIPO_DEMO_CRUCE"]},
        config_dir=cfg_dir,
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(ruta_local))
    try:
        config_negocio.recargar_negocio()
        assert comprobantes.normalizar_tipo_erp("sigla_demo_erp") == "FACTURA_A"
        assert (
            comprobantes.normalizar_tipo_arca("97 - Comprobante Local Demo")
            == "NOTA_CREDITO_A"
        )
        assert comprobantes.son_tipos_compatibles("TIPO_DEMO_CRUCE", "FACTURA_A") is True
        assert comprobantes.son_tipos_compatibles("FACTURA_A", "TIPO_DEMO_CRUCE") is True
        # Nunca cruza Factura con Nota de Crédito
        assert comprobantes.son_tipos_compatibles("FACTURA_A", "NOTA_CREDITO_A") is False
    finally:
        monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)
        config_negocio.recargar_negocio()


def test_tab_config_expone_quinta_seccion_maestros_y_gui_check() -> None:
    """Verifica la 5ª sección `maestros` en `tab_config` y diagnóstico `gui --check` PASS."""
    assert len(tab_config._SECCIONES_CONFIG) == 5
    key, emoji, titulo, _desc = tab_config._SECCIONES_CONFIG[4]
    assert key == "maestros"
    assert emoji == "🗂️"
    assert titulo == "Mapeos y Maestros de Equivalencias"
    assert tab_config._ALCANCE_SECCION["maestros"] == (
        "Proyecto (negocio.local.json)",
        "warn",
    )
    assert callable(render_editor_maestros)
    assert gui_main.ejecutar_diagnostico() == 0
