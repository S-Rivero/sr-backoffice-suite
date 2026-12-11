"""
SR BackOffice Suite — Utilidades Contables Capa 1 (core/decimal_utils.py)
=========================================================================
Invariantes compartidos de dominio:
1. Precisión decimal exacta (`Decimal`, prohibido float binario para importes).
2. Guardado resiliente de archivos Excel / binarios ante bloqueos `PermissionError` en Windows.
"""

from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Tuple

CENTAVO = Decimal("0.01")


def parse_decimal(valor: Any, default: Decimal = Decimal("0.00")) -> Decimal:
    """
    Convierte strings con formato argentino (`$ 1.234,56`), internacional (`1,234.56`),
    enteros o `Decimal` a `Decimal` exacto.
    """
    if valor is None:
        return default
    if isinstance(valor, Decimal):
        return valor
    if isinstance(valor, bool):
        return default
    if isinstance(valor, int):
        return Decimal(valor)
    if isinstance(valor, float):
        if valor != valor:  # NaN
            return default
        return Decimal(str(valor))

    texto = str(valor).strip()
    if not texto or texto in {"-", "—", "nan", "NaN", "None"}:
        return default

    negativo = texto.startswith("(") and texto.endswith(")")
    texto = re.sub(r"[^\d,.\-]", "", texto)
    if not texto or texto in {"-", ".", ","}:
        return default

    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            # Formato argentino: 1.234,56
            texto = texto.replace(".", "").replace(",", ".")
        else:
            # Formato internacional: 1,234.56
            texto = texto.replace(",", "")
    elif "," in texto:
        # Si hay una única coma y 1-2 decimales -> coma decimal
        partes = texto.split(",")
        if len(partes) == 2 and len(partes[1]) <= 4:
            texto = texto.replace(",", ".")
        else:
            texto = texto.replace(",", "")

    try:
        dec = Decimal(texto)
        return -abs(dec) if negativo else dec
    except InvalidOperation:
        return default


def redondear_moneda(valor: Decimal) -> Decimal:
    """Redondea a 2 decimales con ROUND_HALF_UP (estándar contable)."""
    return valor.quantize(CENTAVO, rounding=ROUND_HALF_UP)


def guardar_workbook_resiliente(wb: Any, ruta_destino: Path) -> Tuple[Path, bool]:
    """
    Guarda un workbook de openpyxl manejando `PermissionError` en Windows.
    Si el archivo está abierto en Excel, guarda una copia `_actualizado.xlsx` y devuelve
    `(ruta_final, True)`. Si guarda normal, devuelve `(ruta_destino, False)`.
    """
    ruta_destino = Path(ruta_destino)
    ruta_destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(ruta_destino)
        return ruta_destino, False
    except PermissionError:
        alternativa = ruta_destino.with_name(f"{ruta_destino.stem}_actualizado{ruta_destino.suffix}")
        wb.save(alternativa)
        print(
            f"[AVISO BLOQUEO] '{ruta_destino.name}' está abierto en Excel. "
            f"Se guardó automáticamente como '{alternativa.name}'."
        )
        return alternativa, True
