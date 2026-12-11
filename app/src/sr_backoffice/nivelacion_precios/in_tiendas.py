"""
Autodetección de archivos en carpeta plana de lote y parsers especializados
por plataforma web (mercadolibre, tiendanube, woocommerce) según `negocio*.json`,
más serialización de snapshot_normalizado.json.

Cumple Capa 1 (aritmética Decimal exacta, sin float binario) y Capa 2 (core.paths).
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from sr_backoffice.nivelacion_precios.cfg_maestro import (  # noqa: E402
    MaestroConfig,
    cargar_maestro,
    generar_maestro_equivalencias,
    generar_plantilla_lista_nueva,
    guardar_bytes_resiliente,
    normalizar_sku,
    normalizar_texto,
    obtener_codigo_por_plataforma,
    obtener_tiendas_web_config,
    parsear_decimal_seguro,
    parsear_entero_positivo,
)
from sr_backoffice.nivelacion_precios.in_lista_nueva import (  # noqa: E402
    ResultadoListaNueva,
    es_archivo_lista_nueva,
    parsear_lista_nueva,
)

# -------------------------------------------------------------------------
# MODELOS DE FILAS DE TIENDAS (100% DECIMAL)
# -------------------------------------------------------------------------


@dataclass
class EscalonMayoristaML:
    nivel: int
    col_qty: int
    col_price: int
    cantidad: Optional[Decimal]
    precio: Optional[Decimal]

    def a_dict(self) -> Dict[str, Any]:
        return {
            "nivel": self.nivel,
            "col_qty": self.col_qty,
            "col_price": self.col_price,
            "cantidad": str(self.cantidad) if self.cantidad is not None else None,
            "precio": str(self.precio) if self.precio is not None else None,
        }


@dataclass
class FilaML:
    row_idx: int  # 1-based row index en hoja 'Publicaciones'
    family_id: str
    item_id: str
    variation_id: str
    sku_original: str
    sku: str  # resuelto (propio o desde Maestro por MLA_ID)
    titulo: str
    variantes: str
    precio_vigente: Optional[Decimal]
    precio_promo_raw: str
    moneda: str
    escalones: List[EscalonMayoristaML] = field(default_factory=list)
    es_combo_sin_sku: bool = False
    sku_resuelto_por_maestro: bool = False

    def a_dict(self) -> Dict[str, Any]:
        return {
            "row_idx": self.row_idx,
            "item_id": self.item_id,
            "variation_id": self.variation_id,
            "sku_original": self.sku_original,
            "sku": self.sku,
            "titulo": self.titulo,
            "precio_vigente": (
                str(self.precio_vigente) if self.precio_vigente is not None else None
            ),
            "precio_promo_raw": self.precio_promo_raw,
            "moneda": self.moneda,
            "escalones": [e.a_dict() for e in self.escalones],
            "es_combo_sin_sku": self.es_combo_sin_sku,
            "sku_resuelto_por_maestro": self.sku_resuelto_por_maestro,
        }


@dataclass
class DatosML:
    ruta_origen: Path
    hoja: str
    col_price: int
    col_sku: Optional[int]
    col_item_id: int
    tier_cols: List[Tuple[int, int, int]]  # [(nivel, col_qty, col_price), ...]
    filas: List[FilaML] = field(default_factory=list)
    hojas_totales: List[str] = field(default_factory=list)


@dataclass
class FilaTN:
    row_idx: int  # 0-based index dentro de data_rows (fila CSV = row_idx + 2)
    url_id: str
    nombre_propio: str
    nombre_efectivo: str
    prop1_nombre: str
    prop1_valor: str
    sku_original: str
    sku: str
    precio_raw: str
    precio_vigente: Optional[Decimal]
    precio_promo_raw: str
    precio_promo: Optional[Decimal]
    tiene_promo: bool
    tipo_fila: str  # UNIDAD | BULTO | COMBO
    cant_bulto_fila: Optional[int]
    sku_resuelto_por_maestro: bool = False

    def a_dict(self) -> Dict[str, Any]:
        return {
            "row_idx": self.row_idx,
            "url_id": self.url_id,
            "nombre": self.nombre_efectivo,
            "prop1_nombre": self.prop1_nombre,
            "prop1_valor": self.prop1_valor,
            "sku_original": self.sku_original,
            "sku": self.sku,
            "precio_vigente": (
                str(self.precio_vigente) if self.precio_vigente is not None else None
            ),
            "precio_promo": (
                str(self.precio_promo) if self.precio_promo is not None else None
            ),
            "tiene_promo": self.tiene_promo,
            "tipo_fila": self.tipo_fila,
            "cant_bulto_fila": self.cant_bulto_fila,
            "sku_resuelto_por_maestro": self.sku_resuelto_por_maestro,
        }


@dataclass
class DatosTN:
    ruta_origen: Path
    encoding: str
    delimitador: str
    lineterminator: str
    headers: List[str]
    col_precio: int
    col_promo: int
    col_sku: int
    filas: List[FilaTN] = field(default_factory=list)
    filas_crudas: List[List[str]] = field(default_factory=list)


@dataclass
class FilaDS:
    row_idx: int  # 0-based index dentro de data_rows
    id_ds: str
    sku_original: str
    sku: str
    nombre: str
    precio_raw: str
    precio_vigente: Optional[Decimal]
    precio_promo_raw: str = ""
    precio_promo: Optional[Decimal] = None
    es_combo_sin_sku: bool = False
    sku_resuelto_por_maestro: bool = False

    def a_dict(self) -> Dict[str, Any]:
        return {
            "row_idx": self.row_idx,
            "id_ds": self.id_ds,
            "sku_original": self.sku_original,
            "sku": self.sku,
            "nombre": self.nombre,
            "precio_vigente": (
                str(self.precio_vigente) if self.precio_vigente is not None else None
            ),
            "precio_promo": (
                str(self.precio_promo) if self.precio_promo is not None else None
            ),
            "es_combo_sin_sku": self.es_combo_sin_sku,
            "sku_resuelto_por_maestro": self.sku_resuelto_por_maestro,
        }


@dataclass
class DatosDS:
    ruta_origen: Path
    encoding: str
    delimitador: str
    lineterminator: str
    headers: List[str]
    col_precio: int
    col_sku: int
    col_id: int
    col_nombre: int
    col_promo: Optional[int] = None
    filas: List[FilaDS] = field(default_factory=list)
    filas_crudas: List[List[str]] = field(default_factory=list)


@dataclass
class DeteccionLote:
    dir_lote: Path
    archivos: Dict[str, Optional[Path]]
    plataformas: Dict[str, str] = field(default_factory=dict)  # {codigo_tienda: plataforma}
    ignorados: List[str] = field(default_factory=list)
    advertencias: List[str] = field(default_factory=list)

    def archivo_por_plataforma(self, plataforma: str) -> Optional[Path]:
        plat = (plataforma or "").strip().lower()
        for cod, p in self.plataformas.items():
            if p == plat:
                return self.archivos.get(cod)
        return None


# -------------------------------------------------------------------------
# UTILIDADES DE DETECCIÓN DE ENCODING Y FIRMAS DE ARCHIVO
# -------------------------------------------------------------------------


def _decodificar_csv(raw: bytes) -> Tuple[str, str, str]:
    """Detecta encoding exacto y fin de línea ('\\r\\n' vs '\\n') de un CSV."""
    lineterminator = "\r\n" if b"\r\n" in raw else "\n"
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig", lineterminator
    for enc in ("utf-8", "latin-1"):
        try:
            return raw.decode(enc), enc, lineterminator
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace"), "latin-1", lineterminator


def _es_archivo_ml(ruta: Path) -> bool:
    if ruta.suffix.lower() != ".xlsx":
        return False
    wb = None
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
        if "Publicaciones" not in wb.sheetnames:
            return False
        ws = wb["Publicaciones"]
        tokens: set[str] = set()
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if r_idx > 6:
                break
            for val in row:
                if val is not None:
                    tokens.add(str(val).strip())
        tiene_id = bool({"ITEM_ID", "Número de publicación"} & tokens)
        tiene_price = bool({"PRICE", "Precio"} & tokens)
        return tiene_id and tiene_price
    except Exception:
        return False
    finally:
        if wb is not None:
            wb.close()


def _es_archivo_tn(ruta: Path) -> bool:
    if ruta.suffix.lower() != ".csv":
        return False
    try:
        raw = ruta.read_bytes()
        texto, _, _ = _decodificar_csv(raw[:8192])
        primera_linea = texto.splitlines()[0] if texto.splitlines() else ""
        if ";" not in primera_linea:
            return False
        hdr = next(csv.reader([primera_linea], delimiter=";"), [])
        cols = {c.strip() for c in hdr}
        return {"Identificador de URL", "Nombre", "Precio", "SKU"}.issubset(cols)
    except Exception:
        return False


def _es_archivo_wc(ruta: Path) -> bool:
    if ruta.suffix.lower() != ".csv":
        return False
    try:
        raw = ruta.read_bytes()
        texto, _, _ = _decodificar_csv(raw[:4096])
        primera_linea = texto.splitlines()[0] if texto.splitlines() else ""
        if not primera_linea:
            return False
        for delim in (",", ";"):
            hdr = next(csv.reader([primera_linea], delimiter=delim), [])
            cols = {c.strip() for c in hdr}
            if {"ID", "SKU", "Nombre", "Precio normal"}.issubset(cols):
                return True
        return False
    except Exception:
        return False


_es_archivo_ds = _es_archivo_wc


def detectar_archivos_lote(
    dir_lote: Path,
    usar_mas_reciente: bool = False,
    permitir_parcial: bool = False,
) -> DeteccionLote:
    """
    Escanea la raíz plana de `dir_lote` y clasifica los insumos por firma estructural
    despachando por `plataforma` (mercadolibre, tiendanube, woocommerce) según las
    tiendas habilitadas en `core/config_negocio.py`, más `LISTA_NUEVA`.
    - Ignora temporales (~$*, .tmp, .bak, archivos ocultos).
    - Fail-Fast si hay colisión (salvo usar_mas_reciente=True).
    - Fail-Fast si falta algún rol requerido (salvo permitir_parcial=True).
    """
    dir_lote = Path(dir_lote)
    if not dir_lote.exists() or not dir_lote.is_dir():
        raise FileNotFoundError(f"La carpeta del lote no existe: {dir_lote}")

    tiendas_web = obtener_tiendas_web_config()
    plataformas: Dict[str, str] = {}
    codigo_por_plat: Dict[str, str] = {}
    for t in tiendas_web:
        cod = str(t.get("codigo", "")).strip().upper()
        plat = str(t.get("plataforma", "")).strip().lower()
        if cod and plat:
            plataformas[cod] = plat
            codigo_por_plat.setdefault(plat, cod)

    codigos_tienda = list(plataformas.keys())
    candidatos: Dict[str, List[Path]] = {cod: [] for cod in codigos_tienda}
    candidatos["LISTA_NUEVA"] = []
    ignorados: List[str] = []
    advertencias: List[str] = []

    detectores_por_plat = (
        ("mercadolibre", _es_archivo_ml),
        ("tiendanube", _es_archivo_tn),
        ("woocommerce", _es_archivo_wc),
    )

    for item in sorted(dir_lote.iterdir(), key=lambda p: p.name.lower()):
        if not item.is_file():
            continue
        nombre = item.name
        ext = item.suffix.lower()
        if (
            nombre.startswith("~$")
            or nombre.startswith(".")
            or ext in {".tmp", ".bak", ".lock"}
        ):
            ignorados.append(nombre)
            continue
        if ext not in {".xlsx", ".csv"}:
            ignorados.append(nombre)
            continue

        # Clasificación por firma de contenido -> código de tienda según plataforma
        clasificado = False
        for plat, fn_det in detectores_por_plat:
            if plat in codigo_por_plat and fn_det(item):
                candidatos[codigo_por_plat[plat]].append(item)
                clasificado = True
                break
        if clasificado:
            continue
        if es_archivo_lista_nueva(item):
            candidatos["LISTA_NUEVA"].append(item)
        else:
            ignorados.append(nombre)

    archivos: Dict[str, Optional[Path]] = {}
    for rol, lista in candidatos.items():
        if len(lista) == 1:
            archivos[rol] = lista[0]
        elif len(lista) == 0:
            archivos[rol] = None
        else:
            nombres = ", ".join(p.name for p in lista)
            if usar_mas_reciente:
                elegido = max(lista, key=lambda p: p.stat().st_mtime)
                archivos[rol] = elegido
                advertencias.append(
                    f"Colisión en {rol} ({nombres}): seleccionado el más reciente '{elegido.name}'."
                )
            else:
                raise ValueError(
                    f"[COLISIÓN EN LOTE] Se encontraron {len(lista)} archivos para el rol {rol} "
                    f"en '{dir_lote}': {nombres}. Deje solo 1 archivo por plataforma o ejecute "
                    f"con --usar-mas-reciente."
                )

    # Validar obligatorios
    if archivos["LISTA_NUEVA"] is None:
        raise FileNotFoundError(
            f"[FALTA INSUMO] No se detectó ningún archivo de LISTA_NUEVA (columnas SKU, Producto, Precio_Neto) "
            f"en '{dir_lote}'."
        )

    tiendas_faltantes = [t for t in codigos_tienda if archivos.get(t) is None]
    if tiendas_faltantes:
        if not permitir_parcial:
            raise FileNotFoundError(
                f"[FALTAN TIENDAS] No se detectaron archivos para: {', '.join(tiendas_faltantes)} "
                f"en '{dir_lote}'. Agregue las descargas faltantes o ejecute con --permitir-parcial."
            )
        if len(tiendas_faltantes) == len(codigos_tienda):
            raise FileNotFoundError(
                f"[SIN TIENDAS] Incluso con --permitir-parcial se requiere al menos 1 tienda en '{dir_lote}'."
            )
        advertencias.append(
            f"Corrida parcial autorizada: faltan archivos de {', '.join(tiendas_faltantes)}."
        )

    return DeteccionLote(
        dir_lote=dir_lote,
        archivos=archivos,
        plataformas=plataformas,
        ignorados=ignorados,
        advertencias=advertencias,
    )


# -------------------------------------------------------------------------
# PARSER MERCADO LIBRE (.xlsx)
# -------------------------------------------------------------------------


def parsear_ml(ruta: Path, maestro: MaestroConfig) -> DatosML:
    """
    Lee el export oficial de Mercado Libre (.xlsx), hoja 'Publicaciones' desde fila 7,
    preservando índices exactos de fila Excel y escalones mayoristas (1..5).
    """
    ruta = Path(ruta)
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    try:
        if "Publicaciones" not in wb.sheetnames:
            raise ValueError(f"El archivo ML '{ruta.name}' no tiene hoja 'Publicaciones'.")
        hojas_totales = list(wb.sheetnames)
        ws = wb["Publicaciones"]

        filas_iter = ws.iter_rows(values_only=True)
        encabezados_r1 = list(next(filas_iter, ()))
        _ = next(filas_iter, ())  # r2
        encabezados_r3 = list(next(filas_iter, ()))
        for _ in range(3):  # r4, r5, r6
            next(filas_iter, None)

        mapa_r1: Dict[str, int] = {}
        for idx, val in enumerate(encabezados_r1, start=1):
            if val is not None:
                mapa_r1[str(val).strip().upper()] = idx

        mapa_r3: Dict[str, int] = {}
        for idx, val in enumerate(encabezados_r3, start=1):
            if val is not None:
                mapa_r3[str(val).strip().upper()] = idx

        col_family = mapa_r1.get("FAMILY_ID")
        col_item = mapa_r1.get("ITEM_ID") or mapa_r3.get("NÚMERO DE PUBLICACIÓN", 2)
        col_var = mapa_r1.get("VARIATION_ID")
        col_sku = mapa_r1.get("SKU") or mapa_r3.get("SKU")
        col_title = mapa_r1.get("TITLE") or mapa_r3.get("TÍTULO")
        col_variations = mapa_r1.get("VARIATIONS") or mapa_r3.get("VARIANTES")
        col_price = mapa_r1.get("PRICE") or mapa_r3.get("PRECIO", 8)
        col_sale = mapa_r1.get("SALE_PRICE") or mapa_r3.get("PRECIO EN PROMOCIÓN")
        col_curr = mapa_r1.get("CURRENCY_ID") or mapa_r3.get("MONEDA")

        tier_cols: List[Tuple[int, int, int]] = []
        for nivel in range(1, 6):
            cq = mapa_r1.get(f"TIERED_PRICING_QUANTITY_{nivel}")
            cp = mapa_r1.get(f"TIERED_PRICING_PRICE_{nivel}")
            if cq and cp:
                tier_cols.append((nivel, cq, cp))

        datos = DatosML(
            ruta_origen=ruta,
            hoja="Publicaciones",
            col_price=col_price,
            col_sku=col_sku,
            col_item_id=col_item,
            tier_cols=tier_cols,
            hojas_totales=hojas_totales,
        )

        def _val(row_tuple: Tuple[Any, ...], col_1based: Optional[int]) -> Any:
            if col_1based is None:
                return None
            idx0 = col_1based - 1
            if idx0 < 0 or idx0 >= len(row_tuple):
                return None
            return row_tuple[idx0]

        for row_idx, row in enumerate(filas_iter, start=7):
            if not row or all(c is None or str(c).strip() == "" for c in row):
                continue

            item_id = normalizar_texto(_val(row, col_item)).upper()
            titulo = normalizar_texto(_val(row, col_title))
            if not item_id and not titulo:
                continue

            sku_orig = normalizar_sku(_val(row, col_sku))
            sku = sku_orig
            por_maestro = False
            if not sku and item_id and item_id in maestro.equivalencias_por_mla:
                sku = maestro.equivalencias_por_mla[item_id].sku
                por_maestro = True

            precio = parsear_decimal_seguro(_val(row, col_price))
            promo_raw = normalizar_texto(_val(row, col_sale))
            moneda = normalizar_texto(_val(row, col_curr)) or "$"

            escalones: List[EscalonMayoristaML] = []
            for nivel, cq, cp in tier_cols:
                qty_val = parsear_decimal_seguro(_val(row, cq))
                prc_val = parsear_decimal_seguro(_val(row, cp))
                if qty_val is not None or prc_val is not None:
                    escalones.append(
                        EscalonMayoristaML(
                            nivel=nivel,
                            col_qty=cq,
                            col_price=cp,
                            cantidad=qty_val,
                            precio=prc_val,
                        )
                    )

            datos.filas.append(
                FilaML(
                    row_idx=row_idx,
                    family_id=normalizar_texto(_val(row, col_family)),
                    item_id=item_id,
                    variation_id=normalizar_texto(_val(row, col_var)),
                    sku_original=sku_orig,
                    sku=sku,
                    titulo=titulo,
                    variantes=normalizar_texto(_val(row, col_variations)),
                    precio_vigente=precio,
                    precio_promo_raw=promo_raw,
                    moneda=moneda,
                    escalones=escalones,
                    es_combo_sin_sku=(sku == ""),
                    sku_resuelto_por_maestro=por_maestro,
                )
            )

        return datos
    finally:
        wb.close()


# -------------------------------------------------------------------------
# PARSER TIENDA NUBE (.csv ';')
# -------------------------------------------------------------------------

_RE_PROP_CANTIDAD = re.compile(
    r"(?:cantidad|unidades|bulto|caja|pack|presentaci[oó]n)", re.IGNORECASE
)
_RE_NUM_BULTO = re.compile(
    r"(?:(?:x|por|bulto|caja|pack)\s*(\d+)|^(\d+)\s*(?:u|un|unid|unidades)?$)",
    re.IGNORECASE,
)


def _detectar_bulto_tn(
    prop1_nombre: str,
    prop1_valor: str,
    nombre_efectivo: str,
    sku: str,
    maestro: MaestroConfig,
) -> Tuple[bool, Optional[int]]:
    """
    Determina si una fila de Tienda Nube corresponde a una variante de BULTO
    y extrae su cantidad de unidades (> 1).
    """
    p1_n = prop1_nombre.strip()
    p1_v = prop1_valor.strip()

    # 1. Regla explícita en Maestro (Variante_Bulto_TN)
    eq = maestro.equivalencias_por_sku.get(sku) if sku else None
    if eq and eq.variante_bulto_tn:
        patron = eq.variante_bulto_tn.strip().lower()
        if patron and (patron in p1_v.lower() or patron in nombre_efectivo.lower()):
            cant_v1 = parsear_entero_positivo(p1_v)
            cant = cant_v1 if (cant_v1 and cant_v1 > 1) else eq.cant_bulto
            return True, cant

    # 2. Propiedad 1 numérica / de cantidad (estándar Tienda Nube: Cantidad = '1' vs '12', '8', '6', etc.)
    if p1_v:
        cant_directa = parsear_entero_positivo(p1_v)
        if cant_directa is not None:
            if cant_directa > 1 and (not p1_n or _RE_PROP_CANTIDAD.search(p1_n)):
                return True, cant_directa
            return False, None

        if _RE_PROP_CANTIDAD.search(p1_n) or any(
            kw in p1_v.lower() for kw in ("bulto", "caja", "pack")
        ):
            m = _RE_NUM_BULTO.search(p1_v)
            if m:
                n = int(m.group(1) or m.group(2))
                if n > 1:
                    return True, n

    return False, None


def parsear_tn(ruta: Path, maestro: MaestroConfig) -> DatosTN:
    """
    Lee el CSV de Tienda Nube (delimitador ';', 31 columnas, soporte multiline y latin-1/utf-8-sig),
    clasifica cada fila en UNIDAD / BULTO / COMBO y preserva filas crudas exactas para re-exportación.
    """
    ruta = Path(ruta)
    raw = ruta.read_bytes()
    texto, encoding, lineterminator = _decodificar_csv(raw)

    reader = csv.reader(io.StringIO(texto, newline=""), delimiter=";")
    todas = [list(r) for r in reader]
    if not todas:
        raise ValueError(f"El archivo Tienda Nube '{ruta.name}' está vacío.")

    headers = todas[0]
    idx_map = {h.strip(): i for i, h in enumerate(headers)}
    for oblig in ("Identificador de URL", "Nombre", "Precio", "SKU"):
        if oblig not in idx_map:
            raise ValueError(
                f"Falta columna obligatoria '{oblig}' en archivo Tienda Nube '{ruta.name}'."
            )

    col_url = idx_map["Identificador de URL"]
    col_nombre = idx_map["Nombre"]
    col_p1_n = idx_map.get("Nombre de propiedad 1", 3)
    col_p1_v = idx_map.get("Valor de propiedad 1", 4)
    col_precio = idx_map["Precio"]
    col_promo = idx_map.get("Precio promocional", 10)
    col_sku = idx_map["SKU"]

    datos = DatosTN(
        ruta_origen=ruta,
        encoding=encoding,
        delimitador=";",
        lineterminator=lineterminator,
        headers=headers,
        col_precio=col_precio,
        col_promo=col_promo,
        col_sku=col_sku,
    )

    nombre_por_url: Dict[str, str] = {}
    sku_por_url: Dict[str, str] = {}

    def _celda(row: List[str], idx: int) -> str:
        if idx < 0 or idx >= len(row):
            return ""
        return row[idx]

    for row_idx, row in enumerate(todas[1:]):
        datos.filas_crudas.append(row)

        url_id = normalizar_texto(_celda(row, col_url))
        nombre_propio = normalizar_texto(_celda(row, col_nombre))
        if url_id and nombre_propio:
            nombre_por_url[url_id] = nombre_propio
        nombre_efectivo = nombre_propio or nombre_por_url.get(url_id, "")

        p1_n = normalizar_texto(_celda(row, col_p1_n))
        p1_v = normalizar_texto(_celda(row, col_p1_v))

        sku_orig = normalizar_sku(_celda(row, col_sku))
        sku = sku_orig
        por_maestro = False
        if not sku and url_id and url_id.lower() in maestro.equivalencias_por_id_tn:
            sku = maestro.equivalencias_por_id_tn[url_id.lower()].sku
            por_maestro = True
        elif not sku and url_id and url_id in sku_por_url:
            sku = sku_por_url[url_id]

        if url_id and sku and url_id not in sku_por_url:
            sku_por_url[url_id] = sku

        precio_raw = _celda(row, col_precio).strip()
        precio = parsear_decimal_seguro(precio_raw)

        promo_raw = _celda(row, col_promo).strip()
        promo = parsear_decimal_seguro(promo_raw)
        tiene_promo = promo is not None and promo > Decimal("0")

        if not sku:
            tipo_fila = "COMBO"
            cant_bulto_fila = None
        else:
            es_bulto, cant_bulto_fila = _detectar_bulto_tn(
                p1_n, p1_v, nombre_efectivo, sku, maestro
            )
            tipo_fila = "BULTO" if es_bulto else "UNIDAD"

        datos.filas.append(
            FilaTN(
                row_idx=row_idx,
                url_id=url_id,
                nombre_propio=nombre_propio,
                nombre_efectivo=nombre_efectivo,
                prop1_nombre=p1_n,
                prop1_valor=p1_v,
                sku_original=sku_orig,
                sku=sku,
                precio_raw=precio_raw,
                precio_vigente=precio,
                precio_promo_raw=promo_raw,
                precio_promo=promo,
                tiene_promo=tiene_promo,
                tipo_fila=tipo_fila,
                cant_bulto_fila=cant_bulto_fila,
                sku_resuelto_por_maestro=por_maestro,
            )
        )

    return datos


# -------------------------------------------------------------------------
# PARSER WOOCOMMERCE (.csv UTF-8-SIG)
# -------------------------------------------------------------------------


def parsear_wc(ruta: Path, maestro: MaestroConfig) -> DatosDS:
    """
    Lee el CSV de WooCommerce (ID, SKU, Nombre, Precio normal)
    preservando filas crudas, delimitador y encoding para exportación fiel.
    """
    ruta = Path(ruta)
    raw = ruta.read_bytes()
    texto, encoding, lineterminator = _decodificar_csv(raw)

    primera = texto.splitlines()[0] if texto.splitlines() else ""
    delim = ";" if primera.count(";") > primera.count(",") else ","

    reader = csv.reader(io.StringIO(texto, newline=""), delimiter=delim)
    todas = [list(r) for r in reader]
    if not todas:
        raise ValueError(f"El archivo WooCommerce '{ruta.name}' está vacío.")

    headers = todas[0]
    idx_map = {h.strip(): i for i, h in enumerate(headers)}
    for oblig in ("ID", "SKU", "Nombre", "Precio normal"):
        if oblig not in idx_map:
            raise ValueError(
                f"Falta columna obligatoria '{oblig}' en archivo WooCommerce '{ruta.name}'."
            )

    col_id = idx_map["ID"]
    col_sku = idx_map["SKU"]
    col_nombre = idx_map["Nombre"]
    col_precio = idx_map["Precio normal"]
    col_promo: Optional[int] = None
    for alias_promo in (
        "Precio rebajado",
        "Oferta",
        "Precio oferta",
        "Precio de oferta",
        "Precio promocional",
        "Sale price",
    ):
        if alias_promo in idx_map:
            col_promo = idx_map[alias_promo]
            break

    datos = DatosDS(
        ruta_origen=ruta,
        encoding=encoding,
        delimitador=delim,
        lineterminator=lineterminator,
        headers=headers,
        col_precio=col_precio,
        col_sku=col_sku,
        col_id=col_id,
        col_nombre=col_nombre,
        col_promo=col_promo,
    )

    def _celda(row: List[str], idx: int) -> str:
        if idx < 0 or idx >= len(row):
            return ""
        return row[idx]

    for row_idx, row in enumerate(todas[1:]):
        datos.filas_crudas.append(row)
        if not row or all(not c.strip() for c in row):
            continue

        id_ds = normalizar_texto(_celda(row, col_id))
        sku_orig = normalizar_sku(_celda(row, col_sku))
        sku = sku_orig
        por_maestro = False
        if not sku and id_ds and id_ds.upper() in maestro.equivalencias_por_id_ds:
            sku = maestro.equivalencias_por_id_ds[id_ds.upper()].sku
            por_maestro = True

        nombre = normalizar_texto(_celda(row, col_nombre))
        precio_raw = _celda(row, col_precio).strip()
        precio = parsear_decimal_seguro(precio_raw)
        promo_raw = _celda(row, col_promo).strip() if col_promo is not None else ""
        promo = parsear_decimal_seguro(promo_raw) if promo_raw else None

        datos.filas.append(
            FilaDS(
                row_idx=row_idx,
                id_ds=id_ds,
                sku_original=sku_orig,
                sku=sku,
                nombre=nombre,
                precio_raw=precio_raw,
                precio_vigente=precio,
                precio_promo_raw=promo_raw,
                precio_promo=promo,
                es_combo_sin_sku=(sku == ""),
                sku_resuelto_por_maestro=por_maestro,
            )
        )

    return datos


parsear_ds = parsear_wc


# -------------------------------------------------------------------------
# SNAPSHOT NORMALIZADO (99_Sistema_No_Tocar/_cache/nivelacion_precios/<LOTE>/)
# -------------------------------------------------------------------------


def generar_snapshot_normalizado(
    lote: str,
    deteccion: DeteccionLote,
    lista_nueva: ResultadoListaNueva,
    datos_ml: Optional[DatosML],
    datos_tn: Optional[DatosTN],
    datos_ds: Optional[DatosDS],
    ruta_destino: Path,
) -> Path:
    """
    Persiste snapshot_normalizado.json con auditoría de autodetección e insumos
    normalizados (todos los importes serializados como string Decimal exacto).
    """
    cod_ml = obtener_codigo_por_plataforma("mercadolibre", default="ML")
    cod_tn = obtener_codigo_por_plataforma("tiendanube", default="TN")
    cod_wc = obtener_codigo_por_plataforma("woocommerce", default="WC")

    payload = {
        "lote": lote,
        "generado_en": datetime.now().isoformat(timespec="seconds"),
        "autodeteccion": {
            "dir_lote": str(deteccion.dir_lote),
            "archivos": {
                k: (str(v) if v is not None else None)
                for k, v in deteccion.archivos.items()
            },
            "plataformas": dict(deteccion.plataformas),
            "ignorados": deteccion.ignorados,
            "advertencias": deteccion.advertencias,
        },
        "resumen_conteos": {
            "lista_nueva_skus": len(lista_nueva.items),
            "lista_nueva_duplicados": len(lista_nueva.duplicados),
            "lista_nueva_omitidas": len(lista_nueva.filas_omitidas),
            "ml_filas": len(datos_ml.filas) if datos_ml else 0,
            "tn_filas": len(datos_tn.filas) if datos_tn else 0,
            "tn_bultos": (
                sum(1 for f in datos_tn.filas if f.tipo_fila == "BULTO")
                if datos_tn
                else 0
            ),
            "tn_combos_sin_sku": (
                sum(1 for f in datos_tn.filas if f.tipo_fila == "COMBO")
                if datos_tn
                else 0
            ),
            "tn_con_promo": (
                sum(1 for f in datos_tn.filas if f.tiene_promo) if datos_tn else 0
            ),
            "wc_filas": len(datos_ds.filas) if datos_ds else 0,
        },
        "lista_nueva": {
            "archivo": lista_nueva.ruta_origen.name,
            "duplicados": lista_nueva.duplicados,
            "omitidas": lista_nueva.filas_omitidas,
            "items": [it.a_dict_serializable() for it in lista_nueva.items],
        },
        "tiendas": {
            cod_ml: (
                {
                    "plataforma": "mercadolibre",
                    "archivo": datos_ml.ruta_origen.name,
                    "hojas": datos_ml.hojas_totales,
                    "filas": [f.a_dict() for f in datos_ml.filas],
                }
                if datos_ml
                else None
            ),
            cod_tn: (
                {
                    "plataforma": "tiendanube",
                    "archivo": datos_tn.ruta_origen.name,
                    "encoding": datos_tn.encoding,
                    "delimitador": datos_tn.delimitador,
                    "columnas": len(datos_tn.headers),
                    "filas": [f.a_dict() for f in datos_tn.filas],
                }
                if datos_tn
                else None
            ),
            cod_wc: (
                {
                    "plataforma": "woocommerce",
                    "archivo": datos_ds.ruta_origen.name,
                    "encoding": datos_ds.encoding,
                    "delimitador": datos_ds.delimitador,
                    "columnas": len(datos_ds.headers),
                    "filas": [f.a_dict() for f in datos_ds.filas],
                }
                if datos_ds
                else None
            ),
        },
    }

    contenido = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
    return guardar_bytes_resiliente(contenido, ruta_destino)


# -------------------------------------------------------------------------
# SMOKE TEST (--test) CONTRA EXPORTS REALES DE L75 a L76
# -------------------------------------------------------------------------


def _ejecutar_tests() -> int:
    print("=== SMOKE TEST nivelacion_precios.in_tiendas ===")
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp)
        ruta_maestro = generar_maestro_equivalencias(
            ruta_destino=base / "Maestro.xlsx", sobrescribir=True, usar_semilla_l75w=False
        )
        maestro = cargar_maestro(ruta_maestro)
        tmp_lote = base / "LOTE_TEST"
        tmp_lote.mkdir()

        # Crear Lista Nueva
        generar_plantilla_lista_nueva(
            ruta_destino=tmp_lote / "Lista_Test.xlsx", sobrescribir=True
        )
        # Crear ML sintético
        wb_ml = openpyxl.Workbook()
        ws_ml = wb_ml.active
        ws_ml.title = "Publicaciones"
        ws_ml.append(["FAMILY_ID", "ITEM_ID", "VARIATION_ID", "SKU", "TITLE", "VARIATIONS", "CURRENCY_ID", "PRICE", "SALE_PRICE", "TIERED_PRICING_QUANTITY_1", "TIERED_PRICING_PRICE_1"])
        ws_ml.append([""] * 11)
        ws_ml.append(["Familia", "Número de publicación", "Variación", "SKU", "Título", "Variantes", "Moneda", "Precio", "Precio en promoción", "Cant 1", "Precio 1"])
        for _ in range(3):
            ws_ml.append([""] * 11)
        ws_ml.append(["F1", "MLA1001", "", "02015001", "Producto 1", "", "$", 5500, "", 6, 5000])
        wb_ml.save(tmp_lote / "Publicaciones_Test.xlsx")
        wb_ml.close()

        # Crear TN sintético (latin-1, ';')
        tn_csv = (
            "Identificador de URL;Nombre;Categorías;Nombre de propiedad 1;Valor de propiedad 1;"
            "Nombre de propiedad 2;Valor de propiedad 2;Nombre de propiedad 3;Valor de propiedad 3;"
            "Precio;Precio promocional;SKU\r\n"
            "prod-1;Producto 1;Cat;Cantidad;1;;;;;5,000.00;;02015001\r\n"
            "prod-1;;Cat;Cantidad;12;;;;;54,000.00;;02015001\r\n"
        )
        (tmp_lote / "tiendanube_test.csv").write_bytes(tn_csv.encode("latin-1"))

        # Crear DS sintético (utf-8-sig, ',')
        ds_csv = "ID,SKU,Nombre,Precio normal\r\n101,02015001,Producto 1,5000\r\n"
        (tmp_lote / "wc_test.csv").write_bytes(ds_csv.encode("utf-8-sig"))
        (tmp_lote / "~$Lista_Test.xlsx").write_bytes(b"temp")

        det = detectar_archivos_lote(tmp_lote)
        cod_ml = maestro.codigo_plataforma("mercadolibre")
        cod_tn = maestro.codigo_plataforma("tiendanube")
        cod_wc = maestro.codigo_plataforma("woocommerce")
        assert det.archivos[cod_ml].name == "Publicaciones_Test.xlsx"
        assert det.archivos[cod_tn].name == "tiendanube_test.csv"
        assert det.archivos[cod_wc].name == "wc_test.csv"
        assert det.archivos["LISTA_NUEVA"].name == "Lista_Test.xlsx"
        assert "~$Lista_Test.xlsx" in det.ignorados

        ln = parsear_lista_nueva(det.archivos["LISTA_NUEVA"])
        ml = parsear_ml(det.archivos[cod_ml], maestro)
        tn = parsear_tn(det.archivos[cod_tn], maestro)
        wc = parsear_wc(det.archivos[cod_wc], maestro)
        assert len(ml.filas) == 1 and ml.filas[0].precio_vigente == Decimal("5500")
        assert len(tn.filas) == 2 and tn.filas[1].tipo_fila == "BULTO"
        assert len(wc.filas) == 1 and wc.filas[0].precio_vigente == Decimal("5000")

        snap_path = base / "snapshot_normalizado.json"
        generar_snapshot_normalizado("LOTE_TEST", det, ln, ml, tn, wc, snap_path)
        assert snap_path.exists()
        print(f"[OK] Autodetección, parsers {cod_ml}/{cod_tn}/{cod_wc} y snapshot JSON OK")

    print("=== SMOKE TEST in_tiendas EXITOSO ===")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Autodetección y parsers de entrada de tiendas web por plataforma."
    )
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke tests reales (B2).")
    parser.add_argument("--dir-lote", type=str, help="Inspecciona autodetección en una carpeta.")
    args = parser.parse_args()

    if args.test:
        return _ejecutar_tests()
    if args.dir_lote:
        det = detectar_archivos_lote(Path(args.dir_lote), permitir_parcial=True)
        for rol, ruta in det.archivos.items():
            print(f"  {rol:12s}: {ruta.name if ruta else '(NO DETECTADO)'}")
        return 0

    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
