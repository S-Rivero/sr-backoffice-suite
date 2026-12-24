"""
Tests unitarios de la Bandeja Global de Ingesta (`00_Ingesta_Global/` y `SR_INGESTA_DIR`).
100% aislados en `tmp_path` (sin tocar `datos/` ni archivos reales).
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from sr_backoffice.core.config_negocio import recargar_negocio
from sr_backoffice.core.paths import (
    DIR_CONFIG,
    get_ingesta_global_dir,
    recargar_paths,
)
from sr_backoffice.gui.components.config_dialogs import (
    CLAVES_ENTORNO_EDITABLES,
    guardar_override_entorno_local,
    restaurar_override_entorno_local,
)
from sr_backoffice.gui.components.ingesta_bandeja import (
    contar_pendientes_bandeja_global,
    escanear_bandeja_global,
    procesar_lote_bandeja_global,
)
from sr_backoffice.gui.components.ingesta_detectors import detectar_insumo_universal


@pytest.fixture()
def entorno_bandeja(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    datos_dir = tmp_path / "datos"
    datos_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("SR_DATA_DIR", str(datos_dir))
    monkeypatch.delenv("SR_INGESTA_DIR", raising=False)
    monkeypatch.setenv("SR_NEGOCIO_FILE", str(DIR_CONFIG / "negocio.json"))
    recargar_paths()
    recargar_negocio()
    yield datos_dir
    monkeypatch.delenv("SR_DATA_DIR", raising=False)
    monkeypatch.delenv("SR_INGESTA_DIR", raising=False)
    monkeypatch.delenv("SR_NEGOCIO_FILE", raising=False)
    recargar_paths()
    recargar_negocio()


def test_get_ingesta_global_dir_default_y_override_env(
    entorno_bandeja: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    ruta_def = get_ingesta_global_dir(crear=True)
    assert ruta_def == (entorno_bandeja / "00_Ingesta_Global").resolve()
    assert ruta_def.exists() and ruta_def.is_dir()

    ruta_custom = tmp_path / "mi_bandeja_externa"
    monkeypatch.setenv("SR_INGESTA_DIR", str(ruta_custom))
    recargar_paths()
    ruta_eff = get_ingesta_global_dir(crear=True)
    assert ruta_eff == ruta_custom.resolve()
    assert ruta_eff.exists()


def test_escanear_bandeja_global_ignora_temporales_y_respeta_extensiones(
    entorno_bandeja: Path,
) -> None:
    _ = entorno_bandeja
    bandeja = get_ingesta_global_dir(crear=True)

    # Archivos temporales / sistema que deben ignorarse
    (bandeja / "~$temporal.xlsx").write_bytes(b"tmp")
    (bandeja / "descarga.pdf.crdownload").write_bytes(b"parcial")
    (bandeja / "otro.part").write_bytes(b"parcial")
    (bandeja / "parcial.tmp").write_bytes(b"parcial")
    (bandeja / ".gitkeep").write_bytes(b"")
    (bandeja / "Thumbs.db").write_bytes(b"db")
    (bandeja / "subcarpeta_ignorada").mkdir()

    # Archivos válidos
    p1 = bandeja / "reporte_mp.csv"
    p2 = bandeja / "factura_01.pdf"
    p1.write_bytes(b"a;b\n1;2\n")
    p2.write_bytes(b"%PDF-1.4")
    os.utime(p1, (1_760_000_000.0, 1_760_000_000.0))
    os.utime(p2, (1_760_000_120.0, 1_760_000_120.0))

    todos = escanear_bandeja_global()
    assert [p.name for p in todos] == ["factura_01.pdf", "reporte_mp.csv"]
    assert contar_pendientes_bandeja_global() == 2

    solo_pdf = escanear_bandeja_global(extensiones=[".pdf"])
    assert [p.name for p in solo_pdf] == ["factura_01.pdf"]


def test_procesar_lote_bandeja_global_modo_mover_y_modo_copiar(
    entorno_bandeja: Path,
) -> None:
    _ = entorno_bandeja
    bandeja = get_ingesta_global_dir(crear=True)

    csv_arca = (
        "Fecha;Tipo;Punto de Venta;Número Desde;Tipo Doc. Vendedor;Nro. Doc. Vendedor;Imp. Total\n"
        "10/11/2026;1 - Factura A;1;100;80;30711111119;1210.00\n"
    ).encode("utf-8")
    csv_mp = (
        "SOURCE_ID;EXTERNAL_REFERENCE;TRANSACTION_AMOUNT;NET_RECEIVED_AMOUNT\n"
        "123456;20000111222;5000.00;4700.00\n"
    ).encode("utf-8")
    csv_random = b"col1;col2\nhola;mundo\n"

    f_arca = bandeja / "descarga_arca.csv"
    f_mp = bandeja / "descarga_mp.csv"
    f_omit = bandeja / "borrador.csv"
    f_arca.write_bytes(csv_arca)
    f_mp.write_bytes(csv_mp)
    f_omit.write_bytes(csv_random)

    # En Modo Bandeja Global (modulo_contexto=None), ambos módulos se reconocen como válidos
    res_arca = detectar_insumo_universal(f_arca.name, csv_arca, modulo_contexto=None)
    res_mp = detectar_insumo_universal(f_mp.name, csv_mp, modulo_contexto=None)
    res_omit = detectar_insumo_universal(f_omit.name, csv_random, modulo_contexto=None)

    assert res_arca.valido is True and res_arca.modulo == "subdiarios_iva"
    assert res_mp.valido is True and res_mp.modulo == "conciliaciones_mp"
    assert res_omit.valido is False

    # 1. Modo COPIAR (mover_origen=False): guarda válidos y conserva los 3 originales
    guardados_c, omitidos_c, movidos_c = procesar_lote_bandeja_global(
        [
            (f_arca.name, csv_arca, res_arca, f_arca),
            (f_mp.name, csv_mp, res_mp, f_mp),
            (f_omit.name, csv_random, res_omit, f_omit),
        ],
        reemplazar=True,
        mover_origen=False,
    )
    assert len(guardados_c) == 2
    assert omitidos_c == ["borrador.csv"]
    assert movidos_c == []
    assert f_arca.exists() and f_mp.exists() and f_omit.exists()

    # 2. Modo MOVER (mover_origen=True): guarda válidos, quita solo los válidos y deja intacto el omitido
    guardados_m, omitidos_m, movidos_m = procesar_lote_bandeja_global(
        [
            (f_arca.name, csv_arca, res_arca, f_arca),
            (f_mp.name, csv_mp, res_mp, f_mp),
            (f_omit.name, csv_random, res_omit, f_omit),
        ],
        reemplazar=True,
        mover_origen=True,
    )
    assert len(guardados_m) == 2
    assert omitidos_m == ["borrador.csv"]
    assert len(movidos_m) == 2
    assert not f_arca.exists()
    assert not f_mp.exists()
    assert f_omit.exists()
    assert contar_pendientes_bandeja_global() == 1


def test_override_sr_ingesta_dir_en_entorno_local(tmp_path: Path) -> None:
    import json

    assert "SR_INGESTA_DIR" in CLAVES_ENTORNO_EDITABLES
    cfg_dir = tmp_path / "config"
    cfg_dir.mkdir()
    destino_custom = str(tmp_path / "bandeja_personal")

    ruta_json = guardar_override_entorno_local("SR_INGESTA_DIR", destino_custom, config_dir=cfg_dir)
    assert ruta_json.exists()
    data = json.loads(ruta_json.read_text(encoding="utf-8"))
    assert data["SR_INGESTA_DIR"] == destino_custom

    assert restaurar_override_entorno_local("SR_INGESTA_DIR", config_dir=cfg_dir) is True
    data_after = json.loads(ruta_json.read_text(encoding="utf-8"))
    assert "SR_INGESTA_DIR" not in data_after


def test_modal_carga_instancia_unica_por_cliente() -> None:
    from types import SimpleNamespace

    from sr_backoffice.gui.components.upload_modal import (
        _hay_modal_carga_abierto,
        _registrar_modal_carga,
    )

    class _FakeDialog:
        def __init__(self) -> None:
            self.value = True
            self.is_deleted = False
            self._handlers: dict[str, list] = {}

        def on(self, event: str, cb) -> None:
            self._handlers.setdefault(event, []).append(cb)

        def delete(self) -> None:
            self.is_deleted = True

        def trigger_hide(self) -> None:
            self.value = False
            for cb in self._handlers.get("hide", []):
                cb()

    fake_ui = SimpleNamespace(context=SimpleNamespace(client=SimpleNamespace(id="cli-test-1")))
    assert _hay_modal_carga_abierto(fake_ui) is False

    dlg = _FakeDialog()
    _registrar_modal_carga(fake_ui, dlg)
    assert _hay_modal_carga_abierto(fake_ui) is True

    # Al cerrarse (hide), libera el bloqueo y elimina el diálogo del DOM
    dlg.trigger_hide()
    assert dlg.is_deleted is True
    assert _hay_modal_carga_abierto(fake_ui) is False
