"""
SR BackOffice Suite — Comparador Golden Master (core/golden_master.py)
======================================================================
Herramienta transversal para verificar que cada módulo migrado al sandbox
produzca exactamente el mismo resultado que el sistema actual ($0.00 de desvío)
ANTES de encarar mejoras o refactors.

Soporta:
- Comparación de libros Excel (`.xlsx`): hojas, dimensiones, textos y números con Decimal.
- Comparación de archivos de texto / ZPL / CSV: línea por línea con normalización CRLF/LF.
"""

from __future__ import annotations

import argparse
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List

_RE_TIMESTAMP = re.compile(r"\b\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}(?::\d{2})?\b|\b\d{2}/\d{2}/\d{4}[ T]\d{2}:\d{2}(?::\d{2})?\b")

import openpyxl

_DIR_SRC = Path(__file__).resolve().parents[2]
if str(_DIR_SRC) not in sys.path:
    sys.path.insert(0, str(_DIR_SRC))

from sr_backoffice.core.decimal_utils import parse_decimal


def comparar_texto(ruta_baseline: Path, ruta_candidato: Path) -> Dict[str, Any]:
    """Compara dos archivos de texto (ZPL, TXT, CSV) normalizando saltos de línea."""
    a = ruta_baseline.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n")
    b = ruta_candidato.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n")
    if a == b:
        return {"ok": True, "diferencias": [], "lineas_baseline": len(a.splitlines())}

    la, lb = a.splitlines(), b.splitlines()
    diffs: List[str] = []
    if len(la) != len(lb):
        diffs.append(f"Cantidad de líneas distinta: baseline={len(la)} vs candidato={len(lb)}")
    for idx, (xa, xb) in enumerate(zip(la, lb), start=1):
        if xa != xb:
            diffs.append(f"Línea {idx}: '{xa[:80]}' != '{xb[:80]}'")
            if len(diffs) >= 15:
                diffs.append("... (truncado a 15 diferencias)")
                break
    return {"ok": False, "diferencias": diffs, "lineas_baseline": len(la)}


def comparar_excel(
    ruta_baseline: Path,
    ruta_candidato: Path,
    tolerancia: Decimal = Decimal("0.00"),
    ignorar_timestamps: bool = False,
) -> Dict[str, Any]:
    """
    Compara dos libros `.xlsx` (data_only=True) hoja por hoja y celda por celda.
    Garantiza equivalencia de estructura y valores numéricos con precisión `Decimal`.
    """
    wb_a = openpyxl.load_workbook(ruta_baseline, data_only=True)
    wb_b = openpyxl.load_workbook(ruta_candidato, data_only=True)

    diffs: List[str] = []
    if wb_a.sheetnames != wb_b.sheetnames:
        diffs.append(f"Hojas distintas: baseline={wb_a.sheetnames} vs candidato={wb_b.sheetnames}")

    hojas_comunes = [s for s in wb_a.sheetnames if s in wb_b.sheetnames]
    celdas_comparadas = 0

    for hoja in hojas_comunes:
        ws_a, ws_b = wb_a[hoja], wb_b[hoja]
        max_r = max(ws_a.max_row, ws_b.max_row)
        max_c = max(ws_a.max_column, ws_b.max_column)
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                va = ws_a.cell(r, c).value
                vb = ws_b.cell(r, c).value
                celdas_comparadas += 1
                if va == vb:
                    continue
                if ignorar_timestamps and isinstance(va, str) and isinstance(vb, str):
                    if _RE_TIMESTAMP.sub("<TS>", va) == _RE_TIMESTAMP.sub("<TS>", vb):
                        continue
                if isinstance(va, (int, float, Decimal)) and isinstance(vb, (int, float, Decimal)):
                    da = parse_decimal(va)
                    db = parse_decimal(vb)
                    if abs(da - db) <= tolerancia:
                        continue
                    diffs.append(f"[{hoja} R{r}C{c}] {da} != {db} (delta={db - da})")
                else:
                    diffs.append(f"[{hoja} R{r}C{c}] {va!r} != {vb!r}")
                if len(diffs) >= 25:
                    diffs.append("... (truncado a 25 diferencias)")
                    return {
                        "ok": False,
                        "diferencias": diffs,
                        "hojas_comparadas": len(hojas_comunes),
                        "celdas_comparadas": celdas_comparadas,
                    }

    return {
        "ok": len(diffs) == 0,
        "diferencias": diffs,
        "hojas_comparadas": len(hojas_comunes),
        "celdas_comparadas": celdas_comparadas,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Comparador Golden Master (SR BackOffice Suite)")
    parser.add_argument("baseline", type=Path, help="Archivo oficial generado por el sistema actual")
    parser.add_argument("candidato", type=Path, help="Archivo generado por el módulo migrado")
    parser.add_argument("--tolerancia", type=str, default="0.00", help="Tolerancia Decimal (default 0.00)")
    parser.add_argument(
        "--ignorar-timestamps",
        action="store_true",
        help="Normaliza marcas de fecha/hora en subtítulos de reporte al comparar Excel.",
    )
    args = parser.parse_args()

    ext = args.baseline.suffix.lower()
    if ext == ".xlsx":
        res = comparar_excel(
            args.baseline,
            args.candidato,
            tolerancia=Decimal(args.tolerancia),
            ignorar_timestamps=args.ignorar_timestamps,
        )
    else:
        res = comparar_texto(args.baseline, args.candidato)

    if res["ok"]:
        print(f"[GOLDEN MASTER OK] Salida 100% equivalente ({args.baseline.name}).")
    else:
        print(f"[GOLDEN MASTER FAIL] Se detectaron diferencias en {args.baseline.name}:")
        for d in res["diferencias"]:
            print(f"  - {d}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
