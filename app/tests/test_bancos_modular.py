"""
Suite de pruebas para F1 — Conciliación Bancaria Modular y 100% Dinámica (`DEC-013`).

Cobertura aislada en `tmp_path` (sin tocar `datos/` reales ni producción):
1. Banco custom 100% por perfil JSON (`AdaptadorBancoPerfil`) — columna única `importe`
   + conciliación end-to-end contra ERP sintético + reporte Excel sin escribir Python.
2. Banco custom 100% por perfil JSON — 2 columnas `debito`/`credito` + cronología
   descendente + `ignorar_filas_contiene` + `reglas_clasificacion_extra` + `mapeos_banco_extra`.
3. Carpetas y GUI dinámicas vía `SR_NEGOCIO_FILE`: `sync_carpetas.asegurar_estructura()`,
   `resolver_rutas_internas_gui()` (`cb_entrada_<slug>`) y `escanear_disponibilidad_bancos()`.
4. Retrocompatibilidad estricta de `config_negocio` con `entidades_habilitadas` legacy
   y eliminación de `santander` en `negocio.json`.
5. Determinismo estricto de `buscar_subset_leave_k_out()` (`(k, |error|, ids)`).
6. Registro enchufable de Auditor PDF (`soporta_auditoria_pdf()` + `registrar_auditor_pdf()`).
"""

from __future__ import annotations

import json
import shutil
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict

import openpyxl
import pytest

from sr_backoffice.conciliacion_bancaria.cfg_mapeador import resolver_concepto_estandar_banco
from sr_backoffice.conciliacion_bancaria.in_banco_universal import COLUMNAS_CANONICAS
from sr_backoffice.conciliacion_bancaria.proc_conciliador import buscar_subset_leave_k_out
from sr_backoffice.conciliacion_bancaria.registry_bancos import (
    AdaptadorBancoPerfil,
    obtener_adaptador,
    obtener_extensiones_banco,
)
from sr_backoffice.conciliacion_bancaria.run_conciliador import ejecutar_conciliacion
from sr_backoffice.conciliacion_bancaria.tool_auditor_pdf import (
    REGISTRO_AUDITORES_PDF,
    registrar_auditor_pdf,
    soporta_auditoria_pdf,
)
from sr_backoffice.core import config_negocio, paths, sync_carpetas
from sr_backoffice.gui import scanners


def _escribir_erp_sintetico(ruta: Path, filas: list[list[Any]], saldo_anterior: str = "10.000,00") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([f"Saldo Anterior: {saldo_anterior}"])
    ws.append(["Fecha", "Comprobante", "Numero", "Titular", "Entrada", "Salida"])
    for fila in filas:
        ws.append(fila)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)


# ==============================================================================
# 1. BANCO CUSTOM 100% PERFIL JSON — COLUMNA ÚNICA `importe` (END-TO-END)
# ==============================================================================


def test_banco_custom_perfil_json_importe_unico_e2e(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    datos_root = tmp_path / "datos"
    negocio_file = tmp_path / "negocio_banco_unico.json"
    negocio_file.write_text(
        json.dumps(
            {
                "bancos": {
                    "entidades": [
                        {
                            "slug": "banco_alfa",
                            "nombre": "Banco Alfa",
                            "habilitada": True,
                            "adaptador": "perfil",
                            "prefijo_id": "ALF",
                            "extensiones_extracto": [".csv"],
                            "auditoria_pdf": False,
                        }
                    ],
                    "perfiles_extracto": {
                        "banco_alfa": {
                            "nombre": "Banco Alfa",
                            "prefijo_id": "ALF",
                            "cronologia_descendente": False,
                            "fila_encabezado": 0,
                            "columnas": {
                                "fecha": ["fecha"],
                                "descripcion": ["detalle"],
                                "numero": ["nro"],
                                "importe": ["importe"],
                                "saldo": ["saldo"],
                            },
                        }
                    },
                }
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv("SR_DATA_DIR", str(datos_root))
    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_file))
    paths.recargar_paths()
    config_negocio.recargar_negocio()
    try:
        dir_alfa = paths.get_path("conciliacion_bancaria", "1_Entrada/banco_alfa")
        dir_alfa.mkdir(parents=True, exist_ok=True)

        # Extracto bancario CSV con columna única `importe`
        csv_path = dir_alfa / "2026_05-Movimientos-banco_alfa.csv"
        csv_path.write_text(
            "Fecha;Nro;Detalle;Importe;Saldo\n"
            "05/05/2026;1001;TRANSFERENCIA RECIBIDA CLIENTE A;5.000,00;15.000,00\n"
            "10/05/2026;1002;PAGO TARJETA VISA;-2.000,00;13.000,00\n"
            "15/05/2026;1003;IMPUESTO LEY 25413;-120,00;12.880,00\n",
            encoding="utf-8",
        )

        # Mayor ERP sintético equivalente
        erp_path = dir_alfa / "2026_05-erp-banco_alfa.xlsx"
        _escribir_erp_sintetico(
            erp_path,
            filas=[
                ["05/05/2026", "TRF", "1001", "TRANSFERENCIA CLIENTE A", 5000.00, 0.00],
                ["10/05/2026", "VISA", "1002", "PAGO VISA", 0.00, 2000.00],
                ["15/05/2026", "LOTE", "0", "GASTOS BANCARIOS", 0.00, 120.00],
            ],
            saldo_anterior="10.000,00",
        )

        adaptador = obtener_adaptador("banco_alfa")
        assert isinstance(adaptador, AdaptadorBancoPerfil)
        assert adaptador.prefijo_id == "ALF"
        assert obtener_extensiones_banco("banco_alfa") == (".csv",)

        parsed = adaptador.parsear(csv_path, periodo="2026-05")
        assert list(parsed["df"].columns) == COLUMNAS_CANONICAS
        assert parsed["cantidad_movimientos"] == 3
        assert parsed["saldo_inicial"] == Decimal("10000.00")
        assert parsed["saldo_final_registrado"] == Decimal("12880.00")
        assert parsed["desvio_cuadre"] == Decimal("0.00")

        # Conciliación end-to-end + reporte Excel sin escribir Python para el banco
        out_xlsx = ejecutar_conciliacion(banco="banco_alfa", periodo="2026-05", verbose=False)
        assert out_xlsx.exists()
        assert out_xlsx.suffix == ".xlsx"
        wb = openpyxl.load_workbook(out_xlsx, data_only=False)
        assert "Resumen" in wb.sheetnames
        assert "Cruce Cara a Cara" in wb.sheetnames
        wb.close()
    finally:
        monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)
        monkeypatch.delenv("SR_DATA_DIR", raising=False)
        paths.recargar_paths()
        config_negocio.recargar_negocio()


# ==============================================================================
# 2. BANCO CUSTOM PERFIL JSON — PAR `debito`/`credito` + DESCENDENTE + REGLAS
# ==============================================================================


def test_banco_custom_perfil_json_debito_credito_descendente_y_reglas(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    negocio_file = tmp_path / "negocio_banco_dc.json"
    negocio_file.write_text(
        json.dumps(
            {
                "bancos": {
                    "entidades": [
                        {
                            "slug": "banco_beta",
                            "nombre": "Banco Beta",
                            "habilitada": True,
                            "adaptador": "perfil",
                            "prefijo_id": "BET",
                            "extensiones_extracto": [".xlsx"],
                        }
                    ],
                    "mapeos_banco_extra": {
                        "banco_beta": {
                            "COMERCIO_EXTERIOR": {"patrones": ["GIRO EXTERIOR BETA"]}
                        }
                    },
                    "perfiles_extracto": {
                        "banco_beta": {
                            "nombre": "Banco Beta",
                            "prefijo_id": "BET",
                            "cronologia_descendente": True,
                            "palabras_encabezado": ["fecha", "concepto", "debito", "credito"],
                            "columnas": {
                                "fecha": ["fecha"],
                                "descripcion": ["concepto"],
                                "numero": ["referencia"],
                                "debito": ["debito"],
                                "credito": ["credito"],
                                "saldo": ["saldo"],
                            },
                            "ignorar_filas_contiene": ["saldo anterior", "totales"],
                            "reglas_clasificacion_extra": [
                                {
                                    "contiene": ["PERCEPCION MUNICIPAL"],
                                    "clase": "FISCAL_BANCARIO",
                                    "categoria": "IMP_IIBB",
                                    "comprobante": "IMPUESTO",
                                }
                            ],
                        }
                    },
                }
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_file))
    config_negocio.recargar_negocio()
    try:
        xlsx_path = tmp_path / "2026_06-Movimientos-banco_beta.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Extracto Oficial Banco Beta"])
        ws.append(["Fecha", "Referencia", "Concepto", "Debito", "Credito", "Saldo"])
        # Orden descendente (más reciente primero)
        ws.append(["20/06/2026", "503", "PERCEPCION MUNICIPAL CABA", "350,00", "0,00", "14.650,00"])
        ws.append(["15/06/2026", "502", "GIRO EXTERIOR BETA USD", "1.000,00", "0,00", "15.000,00"])
        ws.append(["05/06/2026", "501", "TRANSFERENCIA CLIENTE Z", "0,00", "6.000,00", "16.000,00"])
        ws.append(["01/06/2026", "", "SALDO ANTERIOR", "0,00", "0,00", "10.000,00"])
        wb.save(xlsx_path)

        adaptador = obtener_adaptador("banco_beta")
        res = adaptador.parsear(xlsx_path, periodo="2026-06")

        assert res["cantidad_movimientos"] == 3
        assert res["saldo_inicial"] == Decimal("10000.00")
        assert res["saldo_final_registrado"] == Decimal("14650.00")
        assert res["desvio_cuadre"] == Decimal("0.00")

        df = res["df"]
        # Cronología invertida a ascendente
        assert list(df["fecha"]) == [date(2026, 6, 5), date(2026, 6, 15), date(2026, 6, 20)]
        assert list(df["importe"]) == [Decimal("6000.00"), Decimal("-1000.00"), Decimal("-350.00")]

        # Regla extra de clasificación aplicada
        fila_muni = df.iloc[2]
        assert fila_muni["clase"] == "FISCAL_BANCARIO"
        assert fila_muni["categoria"] == "IMP_IIBB"

        # Mapeo extra de banco aplicado vía cfg_mapeador
        assert (
            resolver_concepto_estandar_banco("banco_beta", "MOV_BANC", "GIRO EXTERIOR BETA USD", "OPERATIVO")
            == "COMERCIO_EXTERIOR"
        )
    finally:
        monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)
        config_negocio.recargar_negocio()


# ==============================================================================
# 3. CARPETAS Y GUI DINÁMICAS CON BANCO CUSTOM VÍA `SR_NEGOCIO_FILE`
# ==============================================================================


def test_carpetas_rutas_y_scanner_gui_dinamicos_con_banco_custom(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    datos_root = tmp_path / "datos_sandbox"
    negocio_file = tmp_path / "negocio_gui_custom.json"
    negocio_file.write_text(
        json.dumps(
            {
                "bancos": {
                    "entidades": [
                        {
                            "slug": "galicia",
                            "nombre": "Galicia",
                            "habilitada": True,
                            "adaptador": "galicia",
                            "extensiones_extracto": [".csv"],
                        },
                        {
                            "slug": "banco_gamma",
                            "nombre": "Banco Gamma",
                            "habilitada": True,
                            "adaptador": "perfil",
                            "extensiones_extracto": [".xlsx"],
                        },
                    ]
                }
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv("SR_DATA_DIR", str(datos_root))
    monkeypatch.setenv(config_negocio.ENV_NEGOCIO_FILE, str(negocio_file))
    paths.recargar_paths()
    config_negocio.recargar_negocio()
    try:
        sync_carpetas.asegurar_estructura(crear_gitkeep=False, crear_accesos=False)

        dir_gamma = paths.get_path("conciliacion_bancaria", "1_Entrada/banco_gamma")
        assert dir_gamma.exists(), "sync_carpetas debe crear 1_Entrada/banco_gamma dinámicamente"
        assert not (paths.get_path("conciliacion_bancaria", "1_Entrada/santander")).exists()

        rutas_internas = scanners.resolver_rutas_internas_gui()
        assert "cb_entrada_banco_gamma" in rutas_internas
        assert "cb_entrada_santander" not in rutas_internas
        assert rutas_internas["cb_entrada_banco_gamma"].resolve() == dir_gamma.resolve()

        # Sembrar insumos para 2026-07 y verificar escaneo dinámico
        (dir_gamma / "2026_07-erp-banco_gamma.xlsx").write_bytes(b"erp")
        (dir_gamma / "2026_07-Movimientos-banco_gamma.xlsx").write_bytes(b"banco")

        filas = scanners.escanear_disponibilidad_bancos()
        fila_gamma = next((f for f in filas if f["banco_slug"] == "banco_gamma"), None)
        assert fila_gamma is not None
        assert fila_gamma["banco"] == "Banco Gamma"
        assert fila_gamma["periodo"] == "2026-07"
        assert fila_gamma["estado"] == "LISTO"
    finally:
        monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)
        monkeypatch.delenv("SR_DATA_DIR", raising=False)
        paths.recargar_paths()
        config_negocio.recargar_negocio()


# ==============================================================================
# 4. RETROCOMPATIBILIDAD `entidades_habilitadas` Y LIMPIEZA DE `santander`
# ==============================================================================


def test_config_negocio_retrocompatibilidad_entidades_habilitadas_y_sin_santander(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv(config_negocio.ENV_NEGOCIO_FILE, raising=False)

    cfg_dir = tmp_path / "config"
    cfg_dir.mkdir(parents=True)
    shutil.copy2(paths.DIR_CONFIG / "negocio.json", cfg_dir / "negocio.json")

    # 1. Base limpio sin santander y con las 4 entidades reales
    ents_base = config_negocio.get_bancos_entidades(solo_habilitadas=True, config_dir=cfg_dir)
    slugs_base = [e["slug"] for e in ents_base]
    assert slugs_base == ["galicia", "comafi", "macro", "nacion"]
    assert "santander" not in slugs_base

    # 2. Override legacy con SOLO `entidades_habilitadas`
    (cfg_dir / "negocio.local.json").write_text(
        json.dumps(
            {
                "bancos": {
                    "entidades_habilitadas": ["galicia", "banco_legacy_x"],
                }
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    ents_legacy = config_negocio.get_bancos_entidades(solo_habilitadas=True, config_dir=cfg_dir)
    assert [e["slug"] for e in ents_legacy] == ["galicia", "banco_legacy_x"]
    assert ents_legacy[0]["extensiones_extracto"] == [".csv"]
    assert ents_legacy[1]["nombre"] == "Banco Legacy X"
    assert ents_legacy[1]["prefijo_id"] == "BAN"


# ==============================================================================
# 5. DETERMINISMO ESTRICTO EN `buscar_subset_leave_k_out()`
# ==============================================================================


def test_buscar_subset_leave_k_out_determinista_y_optimo() -> None:
    # Caso A: k=1 prefiere error $0.00 sobre error $5.00 aunque el de $5.00 venga primero
    movs_k1 = [
        ("B_ERR5", Decimal("105.00")),
        ("A_EXACTO", Decimal("100.00")),
        ("C_ERR2", Decimal("98.00")),
    ]
    assert buscar_subset_leave_k_out(movs_k1, Decimal("100.00"), Decimal("10.00")) == ["A_EXACTO"]
    assert buscar_subset_leave_k_out(list(reversed(movs_k1)), Decimal("100.00"), Decimal("10.00")) == ["A_EXACTO"]

    # Caso B: k=2 prefiere error $0.00 y desempata por tupla de IDs ordenados sin importar orden de entrada
    movs_k2_a = [
        ("M4", Decimal("52.00")),
        ("M3", Decimal("50.00")),
        ("M2", Decimal("50.00")),
        ("M1", Decimal("50.00")),
    ]
    movs_k2_b = list(reversed(movs_k2_a))
    res_a = buscar_subset_leave_k_out(movs_k2_a, Decimal("100.00"), Decimal("10.00"))
    res_b = buscar_subset_leave_k_out(movs_k2_b, Decimal("100.00"), Decimal("10.00"))
    assert res_a == ["M1", "M2"]
    assert res_b == ["M1", "M2"]

    # Caso C: k=3 determinista ante permutaciones
    movs_k3 = [
        ("Z3", Decimal("30.00")),
        ("Z2", Decimal("30.00")),
        ("Z1", Decimal("30.00")),
        ("Z4", Decimal("31.00")),
    ]
    assert buscar_subset_leave_k_out(movs_k3, Decimal("90.00"), Decimal("5.00")) == ["Z1", "Z2", "Z3"]
    assert buscar_subset_leave_k_out(list(reversed(movs_k3)), Decimal("90.00"), Decimal("5.00")) == ["Z1", "Z2", "Z3"]


# ==============================================================================
# 6. REGISTRO ENCHUFABLE DE AUDITOR PDF
# ==============================================================================


def test_registro_enchufable_auditor_pdf(monkeypatch: pytest.MonkeyPatch) -> None:
    assert soporta_auditoria_pdf("comafi") is True
    assert soporta_auditoria_pdf("Comafi") is True
    assert soporta_auditoria_pdf("galicia") is False
    assert soporta_auditoria_pdf("banco_pdf_custom") is False

    # Registrar un auditor PDF custom y limpiar al finalizar
    monkeypatch.setitem(REGISTRO_AUDITORES_PDF, "banco_pdf_custom", lambda _r: {"banco": "Custom"})
    assert soporta_auditoria_pdf("banco_pdf_custom") is True

    # Verificar API pública registrar_auditor_pdf
    registrar_auditor_pdf("banco_pdf_custom", lambda _r: {"banco": "CustomV2"})
    assert soporta_auditoria_pdf("banco_pdf_custom") is True
