"""
Tests de G1.0 — Configuración declarativa de negocio (`core/config_negocio.py`)
y parser neutro de compras ERP (`core/erp_compras.py`).
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import pytest

from sr_backoffice.core import comprobantes, config_negocio, erp_compras, paths


# ==============================================================================
# 1. CONFIGURACIÓN DECLARATIVA DE NEGOCIO (DEEP-MERGE, OVERRIDE Y GETTERS)
# ==============================================================================


def test_cargar_negocio_base_generico_en_sandbox(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica carga pura de `app/config/negocio.json` sin `negocio.local.json`."""
    monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)

    cfg_dir = tmp_path / "config"
    cfg_dir.mkdir(parents=True)
    shutil.copy2(paths.DIR_CONFIG / "negocio.json", cfg_dir / "negocio.json")

    erp = config_negocio.get_erp_config(config_dir=cfg_dir)
    assert erp["nombre"] == "ERP"
    assert erp["cliente_consumidor_final"] == "CF_GENERAL"
    assert erp["cuentas_billetera_mp"] == {
        "neto": "MP_NETO",
        "retenciones": "MP_RET",
        "comisiones": "MP_COM",
    }

    tiendas = config_negocio.get_tiendas(solo_habilitadas=True, config_dir=cfg_dir)
    assert [t["codigo"] for t in tiendas] == ["ML", "TN", "WC"]

    t_tn = config_negocio.get_tienda("tn", config_dir=cfg_dir)
    assert t_tn is not None
    assert t_tn["plataforma"] == "tiendanube"
    assert config_negocio.get_tienda("NO_EXISTE", config_dir=cfg_dir) is None

    proveedores = config_negocio.get_proveedores(config_dir=cfg_dir)
    assert len(proveedores) == 4
    assert {p["id"] for p in proveedores} == {"andreani", "dlocal", "linkedstore", "mercadolibre"}

    bancos = config_negocio.get_bancos_config(config_dir=cfg_dir)
    assert "galicia" in bancos["entidades_habilitadas"]
    assert bancos == config_negocio.get_bancos_overrides(config_dir=cfg_dir)

    reglas = config_negocio.get_reglas_excepcionales(config_dir=cfg_dir)
    assert reglas["reclasificaciones_comprobantes"] == []
    assert reglas["mapeo_exacto_facturas_a"] == {}

    logistica = config_negocio.get_logistica_mp(config_dir=cfg_dir)
    assert any(item["codigo"] == "ANDREANI" for item in logistica)


def test_deep_merge_negocio_local_en_tmp_path(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica deep-merge recursivo `negocio.json` <- `negocio.local.json`."""
    monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)

    cfg_dir = tmp_path / "config"
    cfg_dir.mkdir(parents=True)
    shutil.copy2(paths.DIR_CONFIG / "negocio.json", cfg_dir / "negocio.json")

    override_local = {
        "_comentario": "ignorado en el merge",
        "erp": {
            "nombre": "MI_ERP_DEMO",
            "cuentas_billetera_mp": {
                "neto": "CTA_NETO_LOCAL",
            },
        },
        "tiendas": [
            {"codigo": "ZETA", "nombre": "Tienda Zeta", "orden": 2, "habilitada": True},
            {"codigo": "ALFA", "nombre": "Tienda Alfa", "orden": 1, "habilitada": True},
            {"codigo": "OFF", "nombre": "Inactiva", "orden": 3, "habilitada": False},
        ],
        "bancos": {
            "patrones_erp_extra": {"galicia": ["PATRON_DEMO"]},
        },
    }
    (cfg_dir / "negocio.local.json").write_text(
        json.dumps(override_local, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    erp = config_negocio.get_erp_config(config_dir=cfg_dir)
    assert erp["nombre"] == "MI_ERP_DEMO"
    # Claves no sobrescritas se preservan por deep-merge recursivo
    assert erp["cliente_consumidor_final"] == "CF_GENERAL"
    assert erp["cuentas_billetera_mp"] == {
        "neto": "CTA_NETO_LOCAL",
        "retenciones": "MP_RET",
        "comisiones": "MP_COM",
    }

    tiendas_activas = config_negocio.get_tiendas(solo_habilitadas=True, config_dir=cfg_dir)
    assert [t["codigo"] for t in tiendas_activas] == ["ALFA", "ZETA"]

    tiendas_todas = config_negocio.get_tiendas(solo_habilitadas=False, config_dir=cfg_dir)
    assert [t["codigo"] for t in tiendas_todas] == ["ALFA", "ZETA", "OFF"]
    assert config_negocio.get_tienda("off", config_dir=cfg_dir)["habilitada"] is False

    bancos = config_negocio.get_bancos_config(config_dir=cfg_dir)
    assert "galicia" in bancos["entidades_habilitadas"]
    assert bancos["patrones_erp_extra"] == {"galicia": ["PATRON_DEMO"]}


def test_override_sr_negocio_file_y_recarga(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verifica override por variable de entorno `SR_NEGOCIO_FILE` y `recargar_negocio()`."""
    custom_file = tmp_path / "negocio_custom.json"
    custom_file.write_text(
        json.dumps(
            {
                "erp": {
                    "nombre": "ERP_TEST_ENV",
                    "cliente_consumidor_final": "CF_TEST",
                }
            }
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(custom_file))
    try:
        cfg = config_negocio.recargar_negocio()
        assert cfg["erp"]["nombre"] == "ERP_TEST_ENV"
        assert cfg["erp"]["cliente_consumidor_final"] == "CF_TEST"
        assert config_negocio.get_erp_config()["cuentas_billetera_mp"]["neto"] == "MP_NETO"
    finally:
        monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)
        config_negocio.recargar_negocio()

    # Archivo inexistente debe fallar explícitamente (Fail-Fast)
    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(tmp_path / "no_existe.json"))
    with pytest.raises(FileNotFoundError):
        config_negocio.cargar_negocio(forzar=True)


def test_archivos_negocio_versionables_validos() -> None:
    """Verifica que `negocio.json` y `negocio.example.json` existan y sean JSON válidos."""
    for nombre in ("negocio.json", "negocio.example.json"):
        ruta = paths.DIR_CONFIG / nombre
        assert ruta.exists(), f"Falta app/config/{nombre}"
        data = json.loads(ruta.read_text(encoding="utf-8"))
        for seccion in ("erp", "tiendas", "proveedores", "bancos", "reglas_excepcionales"):
            assert seccion in data, f"Falta sección '{seccion}' en {nombre}"


# ==============================================================================
# 2. CORE/ERP_COMPRAS.PY Y ALIAS NEUTROS EN COMPROBANTES.PY
# ==============================================================================


def test_erp_compras_parser_y_alias_comprobantes() -> None:
    assert erp_compras.clean_cuit("30-71234567-9") == "30712345679"
    assert erp_compras.clean_cuit(None) == ""

    comp_s, pfx, canon, pv, num = erp_compras.parse_erp_comp("FACPA 00001-00000141")
    assert (comp_s, pfx, canon, pv, num) == ("FACPA 00001-00000141", "FACPA", "FACTURA_A", 1, 141)

    _, pfx2, canon2, pv2, num2 = erp_compras.parse_erp_comp("N/C P 00008-00000420")
    assert (pfx2, canon2, pv2, num2) == ("N/C P", "NOTA_CREDITO_A", 8, 420)

    demo_erp = paths.DIR_EXAMPLES / "facturas_proveedores" / "input" / "erp_compras_demo_2026_01.xlsx"
    filas = erp_compras.leer_erp(demo_erp)
    assert len(filas) >= 1
    assert filas[0]["tipo_canonico"] == "FACTURA_A"
    assert filas[0]["pv"] > 0
    assert filas[0]["num"] > 0
    assert len(filas[0]["cuit"]) == 11

    # Símbolos neutros en comprobantes.py (sin aliases legacy)
    assert isinstance(comprobantes.MAPEO_TIPO_ERP_A_FISCAL, dict) and len(comprobantes.MAPEO_TIPO_ERP_A_FISCAL) > 0
    assert isinstance(comprobantes.CANONICO_A_ERP_PROV, dict) and len(comprobantes.CANONICO_A_ERP_PROV) > 0
    assert callable(comprobantes.normalizar_tipo_erp)
    assert callable(comprobantes.tipo_erp_desde_codigo_afip)
