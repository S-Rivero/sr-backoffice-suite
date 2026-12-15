"""
Tests unitarios del motor de ingesta modal Drag & Drop y escáner de resultados recientes.
100% aislados en `tmp_path` (sin tocar `datos/` ni archivos reales).
"""

from __future__ import annotations

import asyncio
import io
import os
from pathlib import Path
from types import SimpleNamespace

from sr_backoffice.gui.components.module_flow import (
    escanear_resultados_recientes,
    formatear_tamano,
)
from sr_backoffice.gui.components.upload_modal import (
    _leer_evento_upload,
    construir_nombre_destino,
    guardar_bytes_ingesta,
    sanitizar_comentario,
)


def test_sanitizar_comentario_acentos_espacios_y_simbolos() -> None:
    assert sanitizar_comentario("  sin pago nube!  ") == "sin_pago_nube"
    assert sanitizar_comentario("Corrección / Versión #2 (final)") == "Correccion_Version_2_final"
    assert sanitizar_comentario("___---___") == ""
    assert sanitizar_comentario("") == ""


def test_construir_nombre_destino_prefijo_protegido_y_comentario(tmp_path: Path) -> None:
    dest = tmp_path / "1_Entrada" / "erp"

    sin_com = construir_nombre_destino(
        nombre_original="mi_export_cualquiera.XLSX",
        destino_dir=dest,
        prefijo_fijo="ERP_Compras_2026-11",
        comentario_adicional="",
        reemplazar=True,
    )
    assert sin_com == dest / "ERP_Compras_2026-11.xlsx"

    con_com = construir_nombre_destino(
        nombre_original="exportado (1).csv",
        destino_dir=dest,
        prefijo_fijo="ARCA_Compras_2026-11",
        comentario_adicional="sin pago nube",
        reemplazar=True,
    )
    assert con_com == dest / "ARCA_Compras_2026-11_sin_pago_nube.csv"


def test_construir_nombre_destino_bloquea_path_traversal(tmp_path: Path) -> None:
    dest = tmp_path / "bandeja"
    dest.mkdir()

    p1 = construir_nombre_destino(
        nombre_original="../../secretos/../../factura_01.pdf",
        destino_dir=dest,
        prefijo_fijo=None,
        comentario_adicional="../../malo",
        reemplazar=True,
    )
    assert p1.parent == dest
    assert p1.name == "factura_01_malo.pdf"

    p2 = construir_nombre_destino(
        nombre_original=r"C:\Windows\System32\drivers\etc\hosts.xlsx",
        destino_dir=dest,
        prefijo_fijo=r"..\escape\ERP_Ventas_2026-11",
        comentario_adicional="",
        reemplazar=True,
    )
    assert p2.parent == dest
    assert p2.name == "ERP_Ventas_2026-11.xlsx"


def test_construir_nombre_destino_politica_duplicados_reemplazar_vs_sufijo(
    tmp_path: Path,
) -> None:
    dest = tmp_path / "entrada"
    dest.mkdir()

    # Crear archivo inicial y _2
    (dest / "2026_11-erp-galicia.xls").write_bytes(b"v1")
    (dest / "2026_11-erp-galicia_2.xls").write_bytes(b"v2")

    # reemplazar=True conserva el nombre exacto para sobrescribir
    p_reemplazar = construir_nombre_destino(
        nombre_original="export.xls",
        destino_dir=dest,
        prefijo_fijo="2026_11-erp-galicia",
        reemplazar=True,
    )
    assert p_reemplazar == dest / "2026_11-erp-galicia.xls"

    # reemplazar=False salta al siguiente sufijo libre (_3)
    p_nuevo = construir_nombre_destino(
        nombre_original="export.xls",
        destino_dir=dest,
        prefijo_fijo="2026_11-erp-galicia",
        reemplazar=False,
    )
    assert p_nuevo == dest / "2026_11-erp-galicia_3.xls"


def test_construir_nombre_destino_sin_prefijo_conserva_nombre_original(tmp_path: Path) -> None:
    dest = tmp_path / "pdfs"
    p = construir_nombre_destino(
        nombre_original="Factura_Andreani_0001.pdf",
        destino_dir=dest,
        prefijo_fijo=None,
        comentario_adicional="lote octubre",
        reemplazar=True,
    )
    assert p == dest / "Factura_Andreani_0001_lote_octubre.pdf"


def test_guardar_bytes_ingesta_crea_subcarpetas_y_escribe_bytes_exactos(tmp_path: Path) -> None:
    dest_anidado = tmp_path / "nivel1" / "nivel2" / "entrada"
    payload = b"PK\x03\x04contenido-excel-demo-123456"

    ruta_1 = guardar_bytes_ingesta(
        contenido=payload,
        destino_dir=dest_anidado,
        nombre_original="subdiario.xlsx",
        prefijo_fijo="ERP_Compras_2026-11",
        comentario_adicional="ok",
        reemplazar=True,
    )
    assert ruta_1.exists()
    assert ruta_1.name == "ERP_Compras_2026-11_ok.xlsx"
    assert ruta_1.read_bytes() == payload

    payload_2 = b"contenido-v2"
    ruta_2 = guardar_bytes_ingesta(
        contenido=payload_2,
        destino_dir=dest_anidado,
        nombre_original="subdiario.xlsx",
        prefijo_fijo="ERP_Compras_2026-11",
        comentario_adicional="ok",
        reemplazar=False,
    )
    assert ruta_2.name == "ERP_Compras_2026-11_ok_2.xlsx"
    assert ruta_2.read_bytes() == payload_2
    assert ruta_1.read_bytes() == payload


def test_escanear_resultados_recientes_orden_mtime_limite_y_exclusiones(tmp_path: Path) -> None:
    res_a = tmp_path / "2_Resultados" / "compras"
    res_b = tmp_path / "2_Resultados" / "ventas"
    res_a.mkdir(parents=True)
    res_b.mkdir(parents=True)

    # Archivos que deben ignorarse
    (res_a / "~$temp_bloqueado.xlsx").write_bytes(b"tmp")
    (res_a / ".gitkeep").write_bytes(b"")
    (res_b / "Thumbs.db").write_bytes(b"db")

    # Crear 7 archivos reales con mtimes crecientes controlados
    archivos = [
        res_a / "reporte_01.xlsx",
        res_b / "reporte_02.xlsx",
        res_a / "reporte_03.xlsx",
        res_b / "reporte_04.xlsx",
        res_a / "reporte_05.xlsx",
        res_b / "reporte_06.xlsx",
        res_a / "reporte_07.xlsx",
    ]
    base_ts = 1_760_000_000.0
    for idx, p in enumerate(archivos):
        p.write_bytes(b"x" * (100 * (idx + 1)))
        ts = base_ts + idx * 60.0
        os.utime(p, (ts, ts))

    recientes = escanear_resultados_recientes([res_a, res_b], limite=5)
    assert len(recientes) == 5
    nombres = [r["nombre"] for r in recientes]
    assert nombres == [
        "reporte_07.xlsx",
        "reporte_06.xlsx",
        "reporte_05.xlsx",
        "reporte_04.xlsx",
        "reporte_03.xlsx",
    ]
    assert all(not n.startswith("~$") and not n.startswith(".") for n in nombres)
    assert recientes[0]["tamano_str"] == formatear_tamano(700)
    assert recientes[0]["carpeta_rel"] == "compras"
    assert recientes[1]["carpeta_rel"] == "ventas"


def test_leer_evento_upload_nicegui_316_y_fallback() -> None:
    class _FakeFileUpload316:
        name = "extracto.csv"

        async def read(self) -> bytes:
            return b"col1,col2\n1,2\n"

    ev_316 = SimpleNamespace(file=_FakeFileUpload316())
    nom_1, data_1 = asyncio.run(_leer_evento_upload(ev_316))
    assert nom_1 == "extracto.csv"
    assert data_1 == b"col1,col2\n1,2\n"

    ev_legacy = SimpleNamespace(name="viejo.xlsx", content=io.BytesIO(b"bytes-legacy"))
    nom_2, data_2 = asyncio.run(_leer_evento_upload(ev_legacy))
    assert nom_2 == "viejo.xlsx"
    assert data_2 == b"bytes-legacy"
