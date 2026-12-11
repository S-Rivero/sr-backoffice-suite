"""
Parser de entrada para la tabla limpia 'Lista Nueva' (.xlsx / .csv)
del módulo de Actualización de Listas de Precios Web (lp_).

Cumple Capa 1 (aritmética Decimal exacta, sin float binario) y Capa 2 (core.paths).
"""

from __future__ import annotations

import argparse
import csv
import io
import sys
import tempfile
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from sr_backoffice.core.config_negocio import get_erp_config  # noqa: E402
from sr_backoffice.nivelacion_precios.cfg_maestro import (  # noqa: E402
    generar_plantilla_lista_nueva,
    normalizar_sku,
    normalizar_texto,
    parsear_booleano_si_no,
    parsear_decimal_seguro,
    parsear_entero_positivo,
)

# -------------------------------------------------------------------------
# ALIAS DE ENCABEZADOS PARA TABLA LIMPIA 'LISTA NUEVA'
# -------------------------------------------------------------------------

ALIASES_SKU = {
    "SKU",
    "CODIGO",
    "CODIGO_ERP",
    "CODIGOERP",
    "COD_ARTICULO",
    "ARTICULO",
    "COD",
}
ALIASES_PRODUCTO = {
    "PRODUCTO",
    "DESCRIPCION",
    "NOMBRE",
    "NOMBRE_ERP",
    "DETALLE",
    "TITULO",
}


def _aliases_dinamicos_erp() -> Tuple[set[str], set[str]]:
    """Enriquece aliases de SKU/Producto con el nombre de ERP configurado en `negocio*.json`."""
    skus = set(ALIASES_SKU)
    prods = set(ALIASES_PRODUCTO)
    try:
        erp_nom = _normalizar_header(get_erp_config().get("nombre", ""))
        if erp_nom:
            skus.add(f"CODIGO_{erp_nom}")
            skus.add(f"CODIGO{erp_nom}")
            prods.add(f"NOMBRE_{erp_nom}")
    except Exception:
        pass
    return skus, prods
ALIASES_PRECIO = {
    "PRECIO_NETO",
    "PRECIO",
    "PRECIO_UNITARIO",
    "PRECIO_LISTA",
    "NETO",
    "PRECIO_SIN_IVA",
}
ALIASES_INCLUYE_IVA = {
    "INCLUYE_IVA",
    "CON_IVA",
    "IVA_INCLUIDO",
    "PRECIO_CON_IVA",
}
ALIASES_CANT_BULTO = {
    "CANT_BULTO",
    "CANTIDAD_BULTO",
    "BULTO",
    "UNIDADES_BULTO",
    "UXB",
    "PACK",
}
ALIASES_MARCA = {"MARCA", "BRAND", "LINEA"}

# Encabezados característicos de otras plataformas (para descartar falsos positivos)
FIRMAS_EXCLUIDAS = {
    "IDENTIFICADOR_DE_URL",
    "PRECIO_NORMAL",
    "ITEM_ID",
    "NUMERO_DE_PUBLICACION",
}


@dataclass
class ItemListaNueva:
    sku: str
    producto: str
    precio_neto: Decimal
    incluye_iva: bool = False
    cant_bulto: Optional[int] = None
    marca: str = ""
    fila_origen: int = 0

    def a_dict_serializable(self) -> Dict[str, Any]:
        return {
            "sku": self.sku,
            "producto": self.producto,
            "precio_neto": str(self.precio_neto),
            "incluye_iva": self.incluye_iva,
            "cant_bulto": self.cant_bulto,
            "marca": self.marca,
            "fila_origen": self.fila_origen,
        }


@dataclass
class ResultadoListaNueva:
    ruta_origen: Path
    hoja_origen: str = ""
    encoding: str = "utf-8"
    delimitador: str = ""
    items: List[ItemListaNueva] = field(default_factory=list)
    items_por_sku: Dict[str, ItemListaNueva] = field(default_factory=dict)
    duplicados: List[Dict[str, Any]] = field(default_factory=list)
    filas_omitidas: List[Dict[str, Any]] = field(default_factory=list)


def _normalizar_header(texto: Any) -> str:
    """Normaliza encabezado a ASCII UPPER_SNAKE para matcheo robusto."""
    if texto is None:
        return ""
    s = str(texto).strip()
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.upper().replace("-", "_").replace("/", "_").replace(" ", "_")
    while "__" in s:
        s = s.replace("__", "_")
    return s.strip("_")


def _detectar_mapa_columnas(fila: List[Any]) -> Optional[Dict[str, int]]:
    """
    Evalúa si una fila corresponde a los encabezados de Lista Nueva.
    Requiere al menos SKU, Producto y Precio_Neto, y no pertenecer a exports de tiendas web.
    """
    norm = [_normalizar_header(c) for c in fila]
    conjunto = set(norm)
    if conjunto & FIRMAS_EXCLUIDAS:
        return None

    aliases_sku, aliases_prod = _aliases_dinamicos_erp()
    mapa: Dict[str, int] = {}
    for idx, h in enumerate(norm):
        if not h:
            continue
        if "sku" not in mapa and h in aliases_sku:
            mapa["sku"] = idx
        elif "producto" not in mapa and h in aliases_prod:
            mapa["producto"] = idx
        elif "precio_neto" not in mapa and h in ALIASES_PRECIO:
            mapa["precio_neto"] = idx
        elif "incluye_iva" not in mapa and h in ALIASES_INCLUYE_IVA:
            mapa["incluye_iva"] = idx
        elif "cant_bulto" not in mapa and h in ALIASES_CANT_BULTO:
            mapa["cant_bulto"] = idx
        elif "marca" not in mapa and h in ALIASES_MARCA:
            mapa["marca"] = idx

    if {"sku", "producto", "precio_neto"}.issubset(mapa.keys()):
        return mapa
    return None


def _decodificar_csv_bytes(raw: bytes) -> Tuple[str, str]:
    """Decodifica bytes de CSV intentando utf-8-sig, utf-8, cp1252, latin-1."""
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace"), "latin-1"


def _detectar_delimitador_csv(texto: str) -> str:
    """Detecta delimitador ';' o ',' a partir de la primera línea no vacía."""
    primera = ""
    for linea in texto.splitlines():
        if linea.strip():
            primera = linea
            break
    if not primera:
        return ","
    return ";" if primera.count(";") >= primera.count(",") else ","


def _leer_filas_xlsx(ruta: Path) -> Tuple[str, List[List[Any]]]:
    """Lee la primera hoja con firma de Lista Nueva (o la hoja activa) en un .xlsx."""
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    try:
        # Descartar inmediatamente archivos de Mercado Libre
        if "Publicaciones" in wb.sheetnames and "dropdown_options_hidden" in wb.sheetnames:
            return "", []

        for nombre_hoja in wb.sheetnames:
            ws = wb[nombre_hoja]
            filas_preview: List[List[Any]] = []
            encontrado = False
            for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                lista = list(row)
                filas_preview.append(lista)
                if idx <= 6 and _detectar_mapa_columnas(lista) is not None:
                    encontrado = True
                if idx >= 6 and not encontrado:
                    break
            if encontrado:
                # Re-leer toda la hoja encontrada
                filas_totales = [list(r) for r in ws.iter_rows(values_only=True)]
                return nombre_hoja, filas_totales
        return "", []
    finally:
        wb.close()


def _leer_filas_csv(ruta: Path) -> Tuple[str, str, List[List[Any]]]:
    raw = ruta.read_bytes()
    texto, enc = _decodificar_csv_bytes(raw)
    delim = _detectar_delimitador_csv(texto)
    reader = csv.reader(io.StringIO(texto, newline=""), delimiter=delim)
    filas = [list(r) for r in reader]
    return enc, delim, filas


def es_archivo_lista_nueva(ruta: Path) -> bool:
    """
    Verifica por firma de contenido si un archivo (.xlsx o .csv) corresponde
    a una tabla limpia de Lista Nueva (SKU, Producto, Precio_Neto).
    """
    ruta = Path(ruta)
    ext = ruta.suffix.lower()
    if ext == ".xlsx":
        try:
            hoja, filas = _leer_filas_xlsx(ruta)
            return bool(hoja and filas)
        except Exception:
            return False
    if ext == ".csv":
        try:
            _, _, filas = _leer_filas_csv(ruta)
            for fila in filas[:6]:
                if _detectar_mapa_columnas(fila) is not None:
                    return True
            return False
        except Exception:
            return False
    return False


def parsear_lista_nueva(ruta: Path) -> ResultadoListaNueva:
    """
    Lee y valida la Lista Nueva desde .xlsx o .csv, devolviendo todos los importes
    en Decimal exacto y registrando duplicados o filas omitidas.
    """
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(f"No existe el archivo de Lista Nueva: {ruta}")

    ext = ruta.suffix.lower()
    hoja_origen = ""
    encoding = "utf-8"
    delimitador = ""

    if ext == ".xlsx":
        hoja_origen, filas = _leer_filas_xlsx(ruta)
        if not filas:
            raise ValueError(
                f"El archivo '{ruta.name}' no contiene una tabla válida con columnas "
                f"SKU, Producto y Precio_Neto."
            )
    elif ext == ".csv":
        encoding, delimitador, filas = _leer_filas_csv(ruta)
    else:
        raise ValueError(
            f"Formato no soportado para Lista Nueva: '{ruta.name}'. Use .xlsx o .csv."
        )

    header_row_idx: Optional[int] = None
    mapa: Optional[Dict[str, int]] = None
    for idx, fila in enumerate(filas[:6]):
        m = _detectar_mapa_columnas(fila)
        if m is not None:
            header_row_idx = idx
            mapa = m
            break

    if mapa is None or header_row_idx is None:
        raise ValueError(
            f"No se encontraron las columnas obligatorias (SKU, Producto, Precio_Neto) "
            f"en '{ruta.name}'."
        )

    res = ResultadoListaNueva(
        ruta_origen=ruta,
        hoja_origen=hoja_origen,
        encoding=encoding,
        delimitador=delimitador,
    )

    def _celda(fila: List[Any], clave: str) -> Any:
        idx_c = mapa.get(clave)
        if idx_c is None or idx_c >= len(fila):
            return None
        return fila[idx_c]

    for num_fila, fila in enumerate(filas[header_row_idx + 1 :], start=header_row_idx + 2):
        if not fila or all(c is None or str(c).strip() == "" for c in fila):
            continue

        sku = normalizar_sku(_celda(fila, "sku"))
        producto = normalizar_texto(_celda(fila, "producto"))
        precio_raw = _celda(fila, "precio_neto")
        precio = parsear_decimal_seguro(precio_raw)

        if not sku:
            res.filas_omitidas.append(
                {
                    "fila": num_fila,
                    "motivo": "SKU vacío",
                    "producto": producto,
                    "precio_raw": str(precio_raw),
                }
            )
            continue

        if precio is None or precio <= Decimal("0"):
            res.filas_omitidas.append(
                {
                    "fila": num_fila,
                    "motivo": f"Precio inválido o <= 0 ({precio_raw!r})",
                    "sku": sku,
                    "producto": producto,
                }
            )
            continue

        incluye_iva = parsear_booleano_si_no(_celda(fila, "incluye_iva"), default=False)
        cant_bulto = parsear_entero_positivo(_celda(fila, "cant_bulto"))
        marca = normalizar_texto(_celda(fila, "marca"))

        item = ItemListaNueva(
            sku=sku,
            producto=producto or sku,
            precio_neto=precio,
            incluye_iva=incluye_iva,
            cant_bulto=cant_bulto,
            marca=marca,
            fila_origen=num_fila,
        )

        if sku in res.items_por_sku:
            anterior = res.items_por_sku[sku]
            res.duplicados.append(
                {
                    "sku": sku,
                    "fila_anterior": anterior.fila_origen,
                    "precio_anterior": str(anterior.precio_neto),
                    "fila_nueva": num_fila,
                    "precio_nuevo": str(precio),
                }
            )
            # Reemplaza en el índice por la última aparición y actualiza lista
            res.items = [it for it in res.items if it.sku != sku]

        res.items.append(item)
        res.items_por_sku[sku] = item

    return res


# -------------------------------------------------------------------------
# SMOKE TEST (--test)
# -------------------------------------------------------------------------


def _ejecutar_tests() -> int:
    print("=== SMOKE TEST lp_in_lista_nueva.py (B2) ===")

    # 1. Parsear la plantilla oficial .xlsx
    with tempfile.TemporaryDirectory() as tmp:
        ruta_plantilla = generar_plantilla_lista_nueva(
            ruta_destino=Path(tmp) / "_Plantilla_Lista_Nueva.xlsx", sobrescribir=True
        )
        assert es_archivo_lista_nueva(ruta_plantilla), "Plantilla debe detectarse como Lista Nueva"
        res_xlsx = parsear_lista_nueva(ruta_plantilla)
        assert len(res_xlsx.items) == 3, f"Esperados 3 ítems, hallados {len(res_xlsx.items)}"
        it1 = res_xlsx.items_por_sku["SKU-001"]
        assert isinstance(it1.precio_neto, Decimal)
        assert it1.precio_neto == Decimal("3868")
        assert it1.incluye_iva is False
        assert it1.cant_bulto == 12
        it3 = res_xlsx.items_por_sku["SKU-003"]
        assert it3.incluye_iva is True
        assert it3.cant_bulto == 6
        print(f"[OK] XLSX parseado ({len(res_xlsx.items)} SKUs en Decimal exacto)")

        # 2. Parsear CSV sintético con alias y formatos numéricos AR/US
        csv_path = Path(tmp) / "Lista_Test.csv"
        csv_path.write_text(
            "Código;Descripción;Precio;Con_IVA;Bulto\n"
            "SKU-001;Producto 500;$ 4.500,50;NO;12\n"
            "SKU-002;Suplemento;11,616.00;SI;\n"
            ";Fila sin sku;100;NO;\n",
            encoding="utf-8-sig",
        )
        assert es_archivo_lista_nueva(csv_path)
        res_csv = parsear_lista_nueva(csv_path)
        assert len(res_csv.items) == 2
        assert res_csv.items_por_sku["SKU-001"].precio_neto == Decimal("4500.50")
        assert res_csv.items_por_sku["SKU-002"].precio_neto == Decimal("11616.00")
        assert res_csv.items_por_sku["SKU-002"].incluye_iva is True
        assert len(res_csv.filas_omitidas) == 1
        print(f"[OK] CSV parseado ({len(res_csv.items)} SKUs, 1 omitida)")

    print("=== SMOKE TEST lp_in_lista_nueva.py EXITOSO ===")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Parser de tabla limpia Lista Nueva para Listas de Precios Web."
    )
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke tests.")
    parser.add_argument("--archivo", type=str, help="Ruta a archivo .xlsx/.csv para inspeccionar.")
    args = parser.parse_args()

    if args.test:
        return _ejecutar_tests()
    if args.archivo:
        res = parsear_lista_nueva(Path(args.archivo))
        print(
            f"Lista Nueva: {res.ruta_origen.name} | SKUs: {len(res.items)} | "
            f"Duplicados: {len(res.duplicados)} | Omitidas: {len(res.filas_omitidas)}"
        )
        return 0

    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
