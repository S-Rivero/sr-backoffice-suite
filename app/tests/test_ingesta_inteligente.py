"""
Tests unitarios del motor genérico de Ingesta Inteligente Multi-Archivo.
100% aislados en `tmp_path` (sin tocar `datos/` ni archivos productivos).
"""

from __future__ import annotations

import io
from pathlib import Path

import openpyxl
import pytest

from sr_backoffice.core.config_negocio import recargar_negocio
from sr_backoffice.core.paths import DIR_CONFIG, recargar_paths
from sr_backoffice.gui.components.ingesta_detectors import (
    ENV_INGESTA_CATALOGO_FILE,
    ResolucionIngesta,
    construir_destino_manual,
    detectar_insumo_universal,
    detectar_subdiario_iva,
    listar_modulos_ingesta,
    listar_tipos_entrada_modulo,
    recargar_catalogo_ingesta,
)
from sr_backoffice.gui.components.upload_modal import (
    construir_nombre_destino,
    guardar_lote_ingesta,
)


@pytest.fixture()
def entorno_aislado(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Aísla `SR_DATA_DIR` en `tmp_path` y usa `app/config/negocio.json` genérico."""
    datos_dir = tmp_path / "datos"
    datos_dir.mkdir(parents=True, exist_ok=True)
    monkeypatch.setenv("SR_DATA_DIR", str(datos_dir))
    monkeypatch.setenv("SR_NEGOCIO_FILE", str(DIR_CONFIG / "negocio.json"))
    recargar_paths()
    recargar_negocio()
    yield datos_dir
    monkeypatch.delenv("SR_DATA_DIR", raising=False)
    monkeypatch.delenv("SR_NEGOCIO_FILE", raising=False)
    recargar_paths()
    recargar_negocio()


def _crear_xlsx_bytes(filas: list[list[object]]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    for fila in filas:
        ws.append(fila)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_detectar_subdiario_iva_por_nombre_arca_y_erp(entorno_aislado: Path) -> None:
    casos = [
        (
            "Mis Comprobantes Recibidos 2026 07.xlsx",
            "arca_compras",
            "1_Entrada/arca/2026",
            "ARCA_Subdiario_Compras_2026_07",
        ),
        (
            "ARCA_Emitidos_2026_05.csv",
            "arca_ventas",
            "1_Entrada/arca/2026",
            "ARCA_Subdiario_Ventas_2026_05",
        ),
        (
            "ERP_Compras_07-2026.xls",
            "erp_compras",
            "1_Entrada/erp/2026",
            "ERP_Subdiario_Compras_2026_07",
        ),
        (
            "Subdiario_Ventas_2026_08.xlsx",
            "erp_ventas",
            "1_Entrada/erp/2026",
            "ERP_Subdiario_Ventas_2026_08",
        ),
    ]

    for nombre, tipo_esperado, subruta_rel, prefijo_esperado in casos:
        res = detectar_subdiario_iva(nombre, b"")
        assert isinstance(res, ResolucionIngesta)
        assert res.valido is True, f"Falló detección para {nombre}: {res.motivo_error}"
        assert res.modulo == "subdiarios_iva"
        assert res.tipo_id == tipo_esperado
        assert res.prefijo_fijo == prefijo_esperado
        assert res.destino_dir.as_posix().endswith(subruta_rel)
        assert str(entorno_aislado) in str(res.destino_dir)


def test_detectar_subdiario_iva_por_contenido_xlsx_sin_fecha_en_nombre(
    entorno_aislado: Path,
) -> None:
    _ = entorno_aislado
    xlsx_arca = _crear_xlsx_bytes(
        [
            ["Mis Comprobantes Recibidos - CUIT 30000000000"],
            [
                "Fecha",
                "Tipo",
                "Punto de Venta",
                "Número Desde",
                "Tipo Doc. Vendedor",
                "Nro. Doc. Vendedor",
                "Imp. Total",
            ],
            ["15/07/2026", "1 - Factura A", 1, 123, 80, "30711111119", 12100.0],
        ]
    )
    res_arca = detectar_subdiario_iva("descarga_1.xlsx", xlsx_arca)
    assert res_arca.valido is True
    assert res_arca.tipo_id == "arca_compras"
    assert res_arca.prefijo_fijo == "ARCA_Subdiario_Compras_2026_07"
    assert res_arca.destino_dir.as_posix().endswith("1_Entrada/arca/2026")

    xlsx_erp = _crear_xlsx_bytes(
        [
            ["Libro de IVA Ventas"],
            ["Desde la Fecha 01/09/2026 Hasta la Fecha 30/09/2026"],
            ["Fecha", "Comprobante", "Cliente", "CUIT", "Total"],
            ["02/09/2026", "FACA 0001-00000123", "CLIENTE DEMO", "30722222227", 5000.0],
        ]
    )
    res_erp = detectar_subdiario_iva("reporte_sin_nombre.xlsx", xlsx_erp)
    assert res_erp.valido is True
    assert res_erp.tipo_id == "erp_ventas"
    assert res_erp.prefijo_fijo == "ERP_Subdiario_Ventas_2026_09"
    assert res_erp.destino_dir.as_posix().endswith("1_Entrada/erp/2026")

    # ERP Ventas con headers abreviados con puntos (I.V.A., C.U.I.T.)
    xlsx_erp_puntos = _crear_xlsx_bytes(
        [
            ["", "Fecha", "Comprobante", "Cliente", "C.U.I.T.", "Neto", "I.V.A.", "Per.IIBB", "Total"],
            ["", "10/10/2026", "FACA 00003-00000100", "CLIENTE DEMO", "30-22222222-2", 1000.0, 210.0, 20.0, 1230.0],
        ]
    )
    res_puntos = detectar_subdiario_iva("export_puntos.xlsx", xlsx_erp_puntos)
    assert res_puntos.valido is True
    assert res_puntos.tipo_id == "erp_ventas"
    assert res_puntos.prefijo_fijo == "ERP_Subdiario_Ventas_2026_10"

    # ERP Compras posicional sin fila de encabezados (formato clásico de 12 columnas)
    xlsx_erp_posicional = _crear_xlsx_bytes(
        [
            ["15/11/2026", "FACPA 00001-00000141", "PROVEEDOR ALFA S.A.", "30-11111111-1", 1000.0, 210.0, 0.0, 0.0, 0.0, 0.0, 1210.0, "CC"],
        ]
    )
    res_pos = detectar_subdiario_iva("export_sin_header.xlsx", xlsx_erp_posicional)
    assert res_pos.valido is True
    assert res_pos.tipo_id == "erp_compras"
    assert res_pos.prefijo_fijo == "ERP_Subdiario_Compras_2026_11"


def test_detectar_subdiario_iva_por_contenido_csv_sin_fecha_en_nombre(
    entorno_aislado: Path,
) -> None:
    _ = entorno_aislado
    csv_arca_ventas = (
        "Fecha;Tipo;Punto de Venta;Número Desde;Tipo Doc. Comprador;Nro. Doc. Comprador;Imp. Total\n"
        "20/06/2026;6 - Factura B;2;456;96;30123456;2500.00\n"
    ).encode("utf-8")

    res = detectar_subdiario_iva("export.csv", csv_arca_ventas)
    assert res.valido is True
    assert res.tipo_id == "arca_ventas"
    assert res.prefijo_fijo == "ARCA_Subdiario_Ventas_2026_06"
    assert res.destino_dir.as_posix().endswith("1_Entrada/arca/2026")


def test_archivo_sin_estructura_de_entrada_no_se_reconoce(entorno_aislado: Path) -> None:
    _ = entorno_aislado
    # Planilla arbitraria o archivo de salida que no cumple ninguna firma estructural de entrada
    xlsx_arbitrario = _crear_xlsx_bytes(
        [
            ["Canal", "Orden", "Referencia", "Estado", "Diferencia"],
            ["Web", "10001", "FACA 0001-00000999", "OK", 0.0],
        ]
    )
    res = detectar_insumo_universal("planilla_2026_11.xlsx", xlsx_arbitrario, modulo_contexto="subdiarios_iva")
    assert res.valido is False
    assert res.compatible_otro_modulo is False
    assert res.prefijo_fijo is None
    assert res.motivo_error


def test_clasificador_universal_avisa_compatibilidad_con_otro_modulo(
    entorno_aislado: Path,
) -> None:
    _ = entorno_aislado
    # Insumo válido de Conciliaciones MP arrastrado mientras el usuario está en Subdiarios IVA
    csv_mp = (
        "SOURCE_ID;EXTERNAL_REFERENCE;TRANSACTION_AMOUNT;NET_RECEIVED_AMOUNT\n"
        "999888777;20000123456;15000.00;13800.00\n"
    ).encode("utf-8")

    res_desde_sub = detectar_insumo_universal(
        "export_mp.csv",
        csv_mp,
        modulo_contexto="subdiarios_iva",
    )
    assert res_desde_sub.valido is False
    assert res_desde_sub.compatible_otro_modulo is True
    assert res_desde_sub.modulo == "conciliaciones_mp"
    assert res_desde_sub.tipo_id == "reportes_mp"
    assert res_desde_sub.destino_dir.as_posix().endswith("1_Entrada/reportes_mp")
    assert "Conciliaciones MP" in res_desde_sub.motivo_error

    # El mismo archivo invocado desde su propio módulo se reconoce y mapea directamente
    res_desde_mp = detectar_insumo_universal(
        "export_mp.csv",
        csv_mp,
        modulo_contexto="conciliaciones_mp",
    )
    assert res_desde_mp.valido is True
    assert res_desde_mp.compatible_otro_modulo is False
    assert res_desde_mp.modulo == "conciliaciones_mp"
    assert res_desde_mp.tipo_id == "reportes_mp"

    # Insumo de Analytics (Estadísticas de Productos por Comprobante) arrastrado en Subdiarios IVA
    # no debe confundirse con ERP Ventas aunque tenga fechas y comprobantes FEB/FACA
    xlsx_prod = _crear_xlsx_bytes(
        [
            ["Producto: SKU001 Articulo Demo"],
            ["Fecha", "Comprobante", "Vendedor", "Cantidad", "Precio", "Dto", "Total", "Obs"],
            ["12/09/2026", "FEB 0006-00001234", 7000, 2, 1000.0, 0.0, 2000.0, ""],
        ]
    )
    res_prod = detectar_insumo_universal("26_09.xlsx", xlsx_prod, modulo_contexto="subdiarios_iva")
    assert res_prod.valido is False
    assert res_prod.compatible_otro_modulo is True
    assert res_prod.modulo == "analytics_ecommerce"
    assert res_prod.tipo_id == "estad_prod_cf"
    assert res_prod.destino_dir.as_posix().endswith("1_Entrada/estad_prod_cf")


def test_rescate_manual_mismo_modulo_y_cross_modulo(entorno_aislado: Path) -> None:
    _ = entorno_aislado
    modulos = dict(listar_modulos_ingesta())
    assert "subdiarios_iva" in modulos
    assert "facturas_proveedores" in modulos
    assert "conciliacion_bancaria" in modulos

    tipos_sub = listar_tipos_entrada_modulo("subdiarios_iva")
    assert any(t["id"] == "arca_compras" and t["requiere_periodo"] is True for t in tipos_sub)

    res_sub = construir_destino_manual(
        modulo_slug="subdiarios_iva",
        tipo_id="arca_compras",
        nombre_original="archivo_raro.xlsx",
        anio="2026",
        mes="07",
    )
    assert res_sub.valido is True
    assert res_sub.destino_dir.as_posix().endswith("1_Entrada/arca/2026")
    assert res_sub.prefijo_fijo == "ARCA_Subdiario_Compras_2026_07"
    ruta_final = construir_nombre_destino(
        nombre_original="archivo_raro.xlsx",
        destino_dir=res_sub.destino_dir,
        prefijo_fijo=res_sub.prefijo_fijo,
    )
    assert ruta_final.name == "ARCA_Subdiario_Compras_2026_07.xlsx"

    tipos_prov = listar_tipos_entrada_modulo("facturas_proveedores")
    assert any(t["id"] == "andreani" and t["requiere_periodo"] is False for t in tipos_prov)

    res_prov = construir_destino_manual(
        modulo_slug="facturas_proveedores",
        tipo_id="andreani",
        nombre_original="FC_Andreani_001.pdf",
    )
    assert res_prov.valido is True
    assert res_prov.destino_dir.as_posix().endswith("1_Entrada/andreani")
    assert res_prov.prefijo_fijo is None


def test_guardado_en_lote_guarda_validos_y_omite_invalidos(entorno_aislado: Path) -> None:
    _ = entorno_aislado
    csv_arca = (
        "Fecha;Tipo;Punto de Venta;Número Desde;Tipo Doc. Vendedor;Nro. Doc. Vendedor;Imp. Total\n"
        "10/07/2026;1 - Factura A;1;100;80;30711111119;1210.00\n"
    ).encode("utf-8")
    res_ok_1 = detectar_subdiario_iva("ARCA_Compras_2026_07.csv", csv_arca)
    res_ok_2 = construir_destino_manual(
        modulo_slug="facturas_proveedores",
        tipo_id="andreani",
        nombre_original="factura_demo.pdf",
    )
    res_invalido = detectar_subdiario_iva("desconocido.csv", b"x;y\nfoo;bar\n")

    assert res_ok_1.valido is True
    assert res_ok_2.valido is True
    assert res_invalido.valido is False

    guardados, omitidos = guardar_lote_ingesta(
        [
            ("ARCA_Compras_2026_07.csv", csv_arca, res_ok_1),
            ("factura_demo.pdf", b"%PDF-1.4 demo", res_ok_2),
            ("desconocido.csv", b"x;y\nfoo;bar\n", res_invalido),
        ],
        reemplazar=True,
    )

    assert len(guardados) == 2
    assert omitidos == ["desconocido.csv"]
    assert all(p.exists() for p in guardados)
    assert guardados[0].name == "ARCA_Subdiario_Compras_2026_07.csv"
    assert guardados[1].name == "factura_demo.pdf"
    assert guardados[1].parent.as_posix().endswith("1_Entrada/andreani")


def test_extensibilidad_por_json_externo_sin_tocar_python(
    entorno_aislado: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import json

    _ = entorno_aislado
    override_json = tmp_path / "ingesta_custom.json"
    override_json.write_text(
        json.dumps(
            {
                "modulos": {
                    "analytics_ecommerce": {
                        "tipos": [
                            {
                                "id": "mi_reporte_custom",
                                "label": "Mi Reporte Custom",
                                "etiqueta_base": "Analytics · Custom",
                                "requiere_periodo": False,
                                "extensiones": [".csv"],
                                "subruta": "1_Entrada/mayor_gastos",
                                "firmas": [
                                    {
                                        "tipo": "columnas",
                                        "grupos_requeridos": [
                                            ["codigo_externo_unico"],
                                            ["metrica_personalizada"],
                                        ],
                                    }
                                ],
                            }
                        ]
                    }
                }
            }
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(ENV_INGESTA_CATALOGO_FILE, str(override_json))
    recargar_catalogo_ingesta()
    try:
        csv_custom = b"codigo_externo_unico;metrica_personalizada\nSKU1;42.5\n"
        res = detectar_insumo_universal(
            "cualquier_nombre.csv",
            csv_custom,
            modulo_contexto="analytics_ecommerce",
        )
        assert res.valido is True
        assert res.modulo == "analytics_ecommerce"
        assert res.tipo_id == "mi_reporte_custom"
        assert res.destino_dir.as_posix().endswith("1_Entrada/mayor_gastos")
    finally:
        monkeypatch.delenv(ENV_INGESTA_CATALOGO_FILE, raising=False)
        recargar_catalogo_ingesta()
