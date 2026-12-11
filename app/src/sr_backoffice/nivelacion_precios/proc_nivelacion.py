"""
Motor de Nivelación Unificada, Bultos, Redondeo Configurable, Escalones Mayoristas ML
y Métricas de Spread para Actualización de Listas de Precios Web (lp_).

Cumple estrictamente Capa 1:
- 100% aritmética Decimal exacta (prohibido float binario en cálculos financieros).
- Invariante anti-inflación por recargo: des-revaloriza cada tienda a base homogénea
  antes de ejecutar max() global.
"""

from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from sr_backoffice.nivelacion_precios.cfg_maestro import (  # noqa: E402
    ConfigTienda,
    MaestroConfig,
    ParametrosGlobales,
    RecetaCombo,
)
from sr_backoffice.nivelacion_precios.in_lista_nueva import ItemListaNueva, ResultadoListaNueva  # noqa: E402
from sr_backoffice.nivelacion_precios.in_tiendas import (  # noqa: E402
    DatosDS,
    DatosML,
    DatosTN,
    EscalonMayoristaML,
    FilaDS,
    FilaML,
    FilaTN,
)

D0 = Decimal("0")
D1 = Decimal("1")
D10 = Decimal("10")
D100 = Decimal("100")


# -------------------------------------------------------------------------
# FUNCIONES PURAS DE CÁLCULO (100% DECIMAL)
# -------------------------------------------------------------------------


def redondear_precio(valor: Decimal, regla: str) -> Decimal:
    """
    Aplica la regla de redondeo configurada usando ROUND_HALF_UP exacto:
    - ENTERO: al $1 más cercano
    - DECIMALES_2: a 2 decimales ($0.01)
    - MULT_10: al múltiplo de $10 más cercano
    - MULT_100: al múltiplo de $100 más cercano
    """
    r = (regla or "ENTERO").strip().upper()
    if r == "DECIMALES_2":
        return valor.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if r == "MULT_10":
        return (valor / D10).quantize(D1, rounding=ROUND_HALF_UP) * D10
    if r == "MULT_100":
        return (valor / D100).quantize(D1, rounding=ROUND_HALF_UP) * D100
    # Default: ENTERO
    return valor.quantize(D1, rounding=ROUND_HALF_UP)


def calcular_precio_lista_civa(
    precio_neto: Decimal, incluye_iva: bool, iva_default: Decimal
) -> Decimal:
    """Devuelve el precio de Lista Nueva con IVA incluido en Decimal exacto."""
    if incluye_iva:
        return precio_neto
    return precio_neto * (D1 + iva_default)


def desrevalorizar_a_base(
    precio_vigente: Optional[Decimal], recargo_pct: Decimal
) -> Optional[Decimal]:
    """
    Invariante anti-inflación: convierte el precio vigente de una tienda con recargo
    a Precio Web Base c/IVA homogéneo: Precio_Base = Precio_Vigente / (1 + Recargo).
    """
    if precio_vigente is None or precio_vigente <= D0:
        return None
    factor = D1 + recargo_pct
    if factor <= D0:
        return precio_vigente
    return precio_vigente / factor


def calcular_precio_bulto(
    precio_unitario_tienda: Decimal,
    cant_bulto: int,
    descuento_bulto_pct: Decimal,
    regla_redondeo: str,
) -> Decimal:
    """Calcula Precio_Unitario * Cant_Bulto * (1 - Descuento_Bulto) y redondea."""
    bruto = precio_unitario_tienda * Decimal(cant_bulto) * (D1 - descuento_bulto_pct)
    return redondear_precio(bruto, regla_redondeo)


def calcular_precio_receta_combo(
    receta: RecetaCombo,
    comparativa_por_sku: Dict[str, "ResultadoSKU"],
    tn_vig_por_sku: Dict[str, Decimal],
    ds_vig_por_sku: Dict[str, Decimal],
    ml_vig_por_sku: Dict[str, Decimal],
    regla_redondeo: str,
) -> Tuple[Optional[Decimal], Optional[Decimal], List[str], str]:
    """
    Calcula (precio_bruto, precio_promo, skus_faltantes, desglose_texto) de un combo/multipack
    a partir de su RecetaCombo en aritmética Decimal exacta.
    - Base_Precio='TN_DS' (default, incluso para multipacks ML -> 10% OFF natural vs ML):
      toma final_tn -> fallback tn_vig -> ds_vig.
    - Base_Precio='ML': toma final_ml -> fallback ml_vig.
    - Soporta descuento por producto, descuento total % y regla MAS_BARATO_GRATIS (4x3).
    """
    bruto_raw = D0
    sub_post_prod = D0
    precios_unitarios: List[Decimal] = []
    faltantes: List[str] = []
    partes_txt: List[str] = []

    for comp in receta.componentes:
        sku = comp.sku
        r_sku = comparativa_por_sku.get(sku)
        p_unit: Optional[Decimal] = None
        if receta.base_precio == "ML":
            if r_sku is not None:
                p_unit = r_sku.final_ml
            else:
                p_unit = ml_vig_por_sku.get(sku)
        else:
            if r_sku is not None:
                p_unit = r_sku.final_tn
            else:
                p_unit = tn_vig_por_sku.get(sku) or ds_vig_por_sku.get(sku)

        if p_unit is None or p_unit <= D0:
            faltantes.append(sku)
            continue

        precios_unitarios.append(p_unit)
        cant = Decimal(comp.cantidad)
        linea_bruto = p_unit * cant
        bruto_raw += linea_bruto
        sub_post_prod += linea_bruto * (D1 - comp.desc_producto_pct)
        desc_s = (
            f" (-{(comp.desc_producto_pct * D100).quantize(Decimal('0.1'))}%)"
            if comp.desc_producto_pct > D0
            else ""
        )
        partes_txt.append(f"{sku} x{comp.cantidad} (${p_unit:,.0f}{desc_s})")

    if faltantes or not precios_unitarios:
        return None, None, faltantes, ""

    if receta.mas_barato_gratis:
        min_p = min(precios_unitarios)
        promo_raw = sub_post_prod - min_p
        partes_txt.append(f"[Más barato gratis: -${min_p:,.0f}]")
    elif receta.desc_total_pct > D0:
        promo_raw = sub_post_prod * (D1 - receta.desc_total_pct)
        partes_txt.append(
            f"[Desc. total: -{(receta.desc_total_pct * D100).quantize(Decimal('0.1'))}%]"
        )
    else:
        promo_raw = sub_post_prod

    if promo_raw < D0:
        promo_raw = D0

    return (
        redondear_precio(bruto_raw, regla_redondeo),
        redondear_precio(promo_raw, regla_redondeo),
        [],
        " + ".join(partes_txt),
    )


def calcular_escalones_ml(
    escalones_orig: List[EscalonMayoristaML],
    precio_orig_ml: Optional[Decimal],
    precio_final_ml: Decimal,
    precio_web_base_final: Decimal,
    regla_mayorista: str,
    regla_redondeo_ml: str,
) -> Dict[int, Decimal]:
    """
    Calcula los nuevos precios para los escalones mayoristas existentes en ML
    garantizando la restricción de Mercado Libre: a mayor cantidad, menor precio unitario.
    Retorna dict {nivel: nuevo_precio_decimal}.
    """
    regla = (regla_mayorista or "BASE_WEB").strip().upper()
    activos = [
        e for e in sorted(escalones_orig, key=lambda x: x.nivel) if e.precio is not None and e.precio > D0
    ]
    if not activos or regla in {"INTACTO", "N/A"}:
        return {}

    nuevos: Dict[int, Decimal] = {}

    if regla == "PROPORCIONAL":
        if precio_orig_ml is None or precio_orig_ml <= D0:
            return {}
        prev_precio = precio_final_ml
        for esc in activos:
            ratio = esc.precio / precio_orig_ml
            nuevo = redondear_precio(precio_final_ml * ratio, regla_redondeo_ml)
            if nuevo >= prev_precio and prev_precio > D1:
                nuevo = prev_precio - D1
            nuevos[esc.nivel] = nuevo
            prev_precio = nuevo
        return nuevos

    # Default: BASE_WEB
    primero = activos[0]
    nuevo_t1 = redondear_precio(precio_web_base_final, regla_redondeo_ml)
    # Si por recargo 0% el escalón 1 quedara >= precio de venta ML, respetar relación original
    if nuevo_t1 >= precio_final_ml:
        if precio_orig_ml and precio_orig_ml > D0 and primero.precio < precio_orig_ml:
            ratio1 = primero.precio / precio_orig_ml
            nuevo_t1 = redondear_precio(precio_final_ml * ratio1, regla_redondeo_ml)
        if nuevo_t1 >= precio_final_ml and precio_final_ml > D1:
            nuevo_t1 = precio_final_ml - D1

    nuevos[primero.nivel] = nuevo_t1
    prev_precio = nuevo_t1

    for esc in activos[1:]:
        if primero.precio and primero.precio > D0:
            ratio_vs_t1 = esc.precio / primero.precio
            nuevo_k = redondear_precio(nuevo_t1 * ratio_vs_t1, regla_redondeo_ml)
        else:
            nuevo_k = prev_precio
        if nuevo_k >= prev_precio and prev_precio > D1:
            nuevo_k = prev_precio - D1
        nuevos[esc.nivel] = nuevo_k
        prev_precio = nuevo_k

    return nuevos


def _calcular_mediana(valores: List[Decimal]) -> Decimal:
    if not valores:
        return D0
    ordenados = sorted(valores)
    n = len(ordenados)
    mitad = n // 2
    if n % 2 == 1:
        return ordenados[mitad]
    return (ordenados[mitad - 1] + ordenados[mitad]) / Decimal("2")


def _delta_pct(anterior: Optional[Decimal], nuevo: Optional[Decimal]) -> Optional[Decimal]:
    if anterior is None or nuevo is None or anterior <= D0:
        return None
    return (nuevo - anterior) / anterior


# -------------------------------------------------------------------------
# MODELOS DE RESULTADO DE NIVELACIÓN Y MÉTRICAS
# -------------------------------------------------------------------------


@dataclass
class ResultadoSKU:
    sku: str
    marca: str
    producto: str
    precio_lista_neto: Decimal
    incluye_iva: bool
    precio_lista_civa: Decimal
    vigente_ml_bruto: Optional[Decimal]
    vigente_ml_base: Optional[Decimal]
    vigente_tn_base: Optional[Decimal]
    vigente_ds_base: Optional[Decimal]
    # Grupo 1: Unificación Lista Nueva c/IVA + TN + DS (aislado de ML)
    precio_web_base_final: Decimal
    origen_ganador: str  # LISTA_NUEVA | PISO_TN | PISO_DS
    spread_pesos: Decimal
    spread_pct: Decimal
    final_tn: Decimal
    cant_bulto: Optional[int]
    final_bulto_tn: Optional[Decimal]
    final_ds: Decimal
    # Grupo 2: Mercado Libre comparado contra (Base TN/DS * (1 + Recargo_ML))
    objetivo_ml: Decimal
    precio_ml_bruto_final: Decimal
    origen_ml: str  # TN_DS_MAS_RECARGO | PISO_ML
    spread_ml_pct: Decimal
    final_ml: Decimal
    presente_ml: bool
    presente_tn: bool
    presente_ds: bool
    supera_umbral_spread: bool
    observaciones: str = ""


@dataclass
class DetalleFilaML:
    row_idx: int
    item_id: str
    sku: str
    titulo: str
    precio_anterior: Optional[Decimal]
    precio_nuevo: Optional[Decimal]
    delta_pct: Optional[Decimal]
    mayorista1_anterior: Optional[Decimal]
    mayorista1_nuevo: Optional[Decimal]
    escalones_nuevos: Dict[int, Decimal]  # {nivel: nuevo_precio}
    tier_cols_map: Dict[int, int]  # {nivel: col_price}
    estado: str  # ACTUALIZADO | SIN_CAMBIO | INTACTO_COMBO_SIN_SKU | SIN_CRUCE_LISTA_NUEVA | TIENDA_INACTIVA
    modificar_en_archivo: bool


@dataclass
class DetalleFilaTN:
    row_idx: int
    url_id: str
    nombre: str
    prop1: str
    tipo_fila: str  # UNIDAD | BULTO | COMBO
    sku: str
    cant_bulto_usada: Optional[int]
    precio_anterior: Optional[Decimal]
    precio_nuevo: Optional[Decimal]
    delta_pct: Optional[Decimal]
    promo_vigente: Optional[Decimal]
    estado: str  # ACTUALIZADO | SIN_CAMBIO | AJUSTE_MANUAL | INTACTO_COMBO_SIN_SKU | INTACTO_PROMO_MANUAL | SIN_CRUCE_LISTA_NUEVA | BULTO_DESACTIVADO | TIENDA_INACTIVA
    modificar_en_archivo: bool
    promo_nueva: Optional[Decimal] = None
    modificar_promo_en_archivo: bool = False


@dataclass
class AjusteManual:
    tienda: str  # ML | TN | DS
    fila: Optional[int]  # 1-based Excel row (ML) o CSV row (TN/DS = row_idx + 2)
    identificador: str  # ITEM_ID (ML) | url_id (TN) | id_ds (DS)
    sku: str
    precio_bruto: Optional[Decimal] = None
    precio_promo: Optional[Decimal] = None
    precio_mayorista: Optional[Decimal] = None
    ignorar: bool = False
    notas: str = ""


@dataclass
class DetalleFilaDS:
    row_idx: int
    id_ds: str
    sku: str
    nombre: str
    precio_anterior: Optional[Decimal]
    precio_nuevo: Optional[Decimal]
    delta_pct: Optional[Decimal]
    estado: str
    modificar_en_archivo: bool
    promo_vigente: Optional[Decimal] = None
    promo_nueva: Optional[Decimal] = None
    modificar_promo_en_archivo: bool = False


@dataclass
class AlertaNivelacion:
    severidad: str  # ALTA | MEDIA | INFO
    tipo: str
    tienda: str
    sku: str
    identificador: str
    producto: str
    detalle: str


@dataclass
class ResumenTienda:
    tienda: str
    nombre_tienda: str
    cargada: bool
    activa: bool
    total_filas: int = 0
    actualizadas: int = 0
    sin_cambio: int = 0
    intactas_combo: int = 0
    intactas_promo: int = 0
    sin_cruce: int = 0
    variacion_pct_promedio: Decimal = D0
    spread_pct_promedio_vs_lista: Decimal = D0


@dataclass
class TramoSpread:
    etiqueta: str
    cantidad: int
    porcentaje: Decimal


@dataclass
class MetricasSpread:
    total_skus: int = 0
    skus_gana_lista: int = 0
    pct_gana_lista: Decimal = D0
    skus_piso_web: int = 0
    pct_piso_web: Decimal = D0
    skus_piso_ml: int = 0
    skus_piso_tn: int = 0
    skus_piso_ds: int = 0
    skus_sin_presencia_web: int = 0
    skus_lista_excluidos_no_web: int = 0
    spread_pct_promedio: Decimal = D0
    spread_pesos_promedio: Decimal = D0
    spread_pct_mediano: Decimal = D0
    spread_pct_maximo: Decimal = D0
    sku_spread_maximo: str = ""
    skus_sobre_umbral: int = 0
    umbral_alerta_pct: Decimal = Decimal("0.15")
    resumen_tiendas: List[ResumenTienda] = field(default_factory=list)
    distribucion_spread: List[TramoSpread] = field(default_factory=list)
    top_spreads: List[ResultadoSKU] = field(default_factory=list)


@dataclass
class DetalleComboCalculado:
    combo_id: str
    tienda: str
    fila: int
    identificador: str
    nombre_promo: str
    base_precio: str
    desglose: str
    precio_anterior: Optional[Decimal]
    bruto_calculado: Decimal
    promo_anterior: Optional[Decimal]
    promo_calculada: Decimal
    delta_pct: Optional[Decimal]
    estado: str = "COMBO_CALCULADO"


@dataclass
class ResultadoNivelacion:
    lote: str
    cod_ml: str = "ML"
    cod_tn: str = "TN"
    cod_wc: str = "WC"
    nombre_ml: str = "Mercado Libre"
    nombre_tn: str = "Tienda Nube"
    nombre_wc: str = "WooCommerce"
    comparativa: List[ResultadoSKU] = field(default_factory=list)
    comparativa_por_sku: Dict[str, ResultadoSKU] = field(default_factory=dict)
    detalle_ml: List[DetalleFilaML] = field(default_factory=list)
    detalle_tn: List[DetalleFilaTN] = field(default_factory=list)
    detalle_ds: List[DetalleFilaDS] = field(default_factory=list)
    combos_calculados: List[DetalleComboCalculado] = field(default_factory=list)
    alertas: List[AlertaNivelacion] = field(default_factory=list)
    metricas: MetricasSpread = field(default_factory=MetricasSpread)


# -------------------------------------------------------------------------
# MOTOR PRINCIPAL DE NIVELACIÓN UNIFICADA
# -------------------------------------------------------------------------


def ejecutar_nivelacion(
    lote: str,
    maestro: MaestroConfig,
    lista_nueva: ResultadoListaNueva,
    datos_ml: Optional[DatosML] = None,
    datos_tn: Optional[DatosTN] = None,
    datos_ds: Optional[DatosDS] = None,
) -> ResultadoNivelacion:
    """
    Ejecuta la nivelación unificada de precios en 3 etapas:
    1) Indexación de precios vigentes por SKU en las 3 tiendas (des-revalorizados a base web).
    2) Cálculo por SKU: max(Lista_cIVA, Base_ML, Base_TN, Base_DS) -> bajada por tienda + bultos + spread.
    3) Proyección fila a fila sobre ML, TN y DS + consolidación de alertas y métricas ejecutivas.
    """
    params = maestro.parametros
    cfg_ml = maestro.obtener_tienda_por_plataforma("mercadolibre")
    cfg_tn = maestro.obtener_tienda_por_plataforma("tiendanube")
    cfg_wc = maestro.obtener_tienda_por_plataforma("woocommerce")

    cod_ml = cfg_ml.tienda or "ML"
    cod_tn = cfg_tn.tienda or "TN"
    cod_wc = cfg_wc.tienda or "WC"
    nom_ml = cfg_ml.nombre or "Mercado Libre"
    nom_tn = cfg_tn.nombre or "Tienda Nube"
    nom_wc = cfg_wc.nombre or cod_wc

    res = ResultadoNivelacion(
        lote=lote,
        cod_ml=cod_ml,
        cod_tn=cod_tn,
        cod_wc=cod_wc,
        nombre_ml=nom_ml,
        nombre_tn=nom_tn,
        nombre_wc=nom_wc,
    )

    red_ml = maestro.resolver_redondeo_plataforma("mercadolibre")
    red_tn = maestro.resolver_redondeo_plataforma("tiendanube")
    red_wc = maestro.resolver_redondeo_plataforma("woocommerce")
    desc_bulto_tn = maestro.resolver_descuento_bulto_plataforma("tiendanube")

    # 1. Indexar precios vigentes unitarios por SKU desde cada tienda
    #    En ML: detectar posibles publicaciones multipack que comparten el SKU unitario
    #    (precio >= 1.8x del mínimo precio vigente de ese mismo SKU) para no contaminar
    #    el piso unitario ni pisar un pack con el precio de 1 unidad.
    ml_precios_por_sku: Dict[str, List[Decimal]] = {}
    ml_skus_presentes: set[str] = set()
    if datos_ml and cfg_ml.activa:
        for f in datos_ml.filas:
            if f.sku:
                ml_skus_presentes.add(f.sku)
                if f.precio_vigente is not None and f.precio_vigente > D0:
                    ml_precios_por_sku.setdefault(f.sku, []).append(f.precio_vigente)

    ml_min_por_sku: Dict[str, Decimal] = {
        sku: min(precios) for sku, precios in ml_precios_por_sku.items()
    }
    umbral_multipack_ml = Decimal("1.80")
    ml_multipack_rows: set[int] = set()
    ml_vig_por_sku: Dict[str, Decimal] = {}
    if datos_ml and cfg_ml.activa:
        for f in datos_ml.filas:
            if not f.sku or f.precio_vigente is None or f.precio_vigente <= D0:
                continue
            min_p = ml_min_por_sku[f.sku]
            if f.precio_vigente >= min_p * umbral_multipack_ml:
                ml_multipack_rows.add(f.row_idx)
                continue
            prev = ml_vig_por_sku.get(f.sku)
            if prev is None or f.precio_vigente > prev:
                ml_vig_por_sku[f.sku] = f.precio_vigente

    tn_vig_por_sku: Dict[str, Decimal] = {}
    tn_bulto_cant_por_sku: Dict[str, int] = {}
    tn_skus_presentes: set[str] = set()
    if datos_tn and cfg_tn.activa:
        for f in datos_tn.filas:
            if not f.sku:
                continue
            tn_skus_presentes.add(f.sku)
            if f.tipo_fila == "UNIDAD" and f.precio_vigente is not None and f.precio_vigente > D0:
                prev = tn_vig_por_sku.get(f.sku)
                if prev is None or f.precio_vigente > prev:
                    tn_vig_por_sku[f.sku] = f.precio_vigente
            elif f.tipo_fila == "BULTO" and f.cant_bulto_fila and f.cant_bulto_fila > 1:
                if f.sku not in tn_bulto_cant_por_sku:
                    tn_bulto_cant_por_sku[f.sku] = f.cant_bulto_fila

    ds_vig_por_sku: Dict[str, Decimal] = {}
    ds_skus_presentes: set[str] = set()
    if datos_ds and cfg_wc.activa:
        for f in datos_ds.filas:
            if f.sku:
                ds_skus_presentes.add(f.sku)
                if f.precio_vigente is not None and f.precio_vigente > D0:
                    prev = ds_vig_por_sku.get(f.sku)
                    if prev is None or f.precio_vigente > prev:
                        ds_vig_por_sku[f.sku] = f.precio_vigente

    hay_alguna_tienda = any([datos_ml is not None, datos_tn is not None, datos_ds is not None])
    skus_excluidos_no_web = 0

    # 2. Nivelación unificada por cada SKU de Lista Nueva (filtrado a Universo Web si está activo)
    for item in lista_nueva.items:
        sku = item.sku
        presente_ml = sku in ml_skus_presentes
        presente_tn = sku in tn_skus_presentes
        presente_ds = sku in ds_skus_presentes

        if params.filtrar_solo_universo_web and hay_alguna_tienda and not (
            presente_ml or presente_tn or presente_ds
        ):
            skus_excluidos_no_web += 1
            continue
        eq = maestro.equivalencias_por_sku.get(sku)
        marca = item.marca or (eq.marca if eq else "")
        producto = item.producto or (eq.producto_ref if eq else sku)

        precio_lista_civa = calcular_precio_lista_civa(
            item.precio_neto, item.incluye_iva, params.iva_default
        )

        vig_ml_bruto = ml_vig_por_sku.get(sku)
        vig_ml_base = desrevalorizar_a_base(vig_ml_bruto, cfg_ml.recargo_pct)

        vig_tn_bruto = tn_vig_por_sku.get(sku)
        vig_tn_base = desrevalorizar_a_base(vig_tn_bruto, cfg_tn.recargo_pct)

        vig_ds_bruto = ds_vig_por_sku.get(sku)
        vig_ds_base = desrevalorizar_a_base(vig_ds_bruto, cfg_wc.recargo_pct)

        # ------------------------------------------------------------------
        # ETAPA 1 (Grupo Web Base: Lista Nueva c/IVA + TN + WooCommerce — aislado de ML)
        # ------------------------------------------------------------------
        candidatos_tnds: List[Tuple[str, Decimal]] = [("LISTA_NUEVA", precio_lista_civa)]
        if vig_tn_base is not None:
            candidatos_tnds.append((f"PISO_{cod_tn}", vig_tn_base))
        if vig_ds_base is not None:
            candidatos_tnds.append((f"PISO_{cod_wc}", vig_ds_base))

        precio_web_base_final = precio_lista_civa
        origen_ganador = "LISTA_NUEVA"
        empates_piso: List[str] = []

        for origen, valor in candidatos_tnds[1:]:
            if valor > precio_web_base_final:
                precio_web_base_final = valor
                origen_ganador = origen
                empates_piso = []
            elif valor == precio_web_base_final and origen_ganador != "LISTA_NUEVA":
                empates_piso.append(origen)

        spread_pesos = precio_web_base_final - precio_lista_civa
        spread_pct = (
            spread_pesos / precio_lista_civa if precio_lista_civa > D0 else D0
        )
        supera_umbral = abs(spread_pct) >= params.umbral_alerta_spread_pct

        # Bajada a Grupo 1 (Tienda Nube y WooCommerce)
        final_tn = redondear_precio(
            precio_web_base_final * (D1 + cfg_tn.recargo_pct), red_tn
        )
        final_ds = redondear_precio(
            precio_web_base_final * (D1 + cfg_wc.recargo_pct), red_wc
        )

        # ------------------------------------------------------------------
        # ETAPA 2 (Grupo Mercado Libre = Base Web + Recargo ML SIEMPRE)
        # Si Base Web + recargo < Vigente ML, baja ML a Base Web + recargo y emite alerta ALTA.
        # ------------------------------------------------------------------
        objetivo_ml = precio_web_base_final * (D1 + cfg_ml.recargo_pct)
        precio_ml_bruto_final = objetivo_ml
        final_ml = redondear_precio(precio_ml_bruto_final, red_ml)

        ml_baja_vs_vigente = (
            vig_ml_bruto is not None
            and objetivo_ml < vig_ml_bruto
            and final_ml < vig_ml_bruto
        )
        etiqueta_base = f"{cod_tn}_{cod_wc}_MAS_RECARGO"
        if ml_baja_vs_vigente:
            origen_ml = "BAJA_ML_VS_VIGENTE"
            spread_ml_pct = (final_ml - vig_ml_bruto) / vig_ml_bruto
        elif vig_ml_bruto is not None and vig_ml_bruto > D0:
            origen_ml = etiqueta_base
            spread_ml_pct = (final_ml - vig_ml_bruto) / vig_ml_bruto
        else:
            origen_ml = etiqueta_base
            spread_ml_pct = D0

        # Resolución de cantidad por bulto (Lista Nueva > Maestro > TN detectado)
        cant_bulto = item.cant_bulto
        if cant_bulto is None and eq and eq.cant_bulto:
            cant_bulto = eq.cant_bulto
        if cant_bulto is None and sku in tn_bulto_cant_por_sku:
            cant_bulto = tn_bulto_cant_por_sku[sku]

        final_bulto_tn: Optional[Decimal] = None
        if cfg_tn.aplica_bulto and cant_bulto and cant_bulto > 1:
            final_bulto_tn = calcular_precio_bulto(
                final_tn, cant_bulto, desc_bulto_tn, red_tn
            )

        obs_list: List[str] = []
        if item.incluye_iva:
            obs_list.append("Lista ya incluye IVA")
        if empates_piso:
            obs_list.append(f"Empate piso con {', '.join(empates_piso)}")
        if not (presente_ml or presente_tn or presente_ds):
            obs_list.append("SKU sin presencia en ninguna tienda cargada")
            res.alertas.append(
                AlertaNivelacion(
                    severidad="INFO",
                    tipo="SKU_LISTA_SIN_TIENDA",
                    tienda="TODAS",
                    sku=sku,
                    identificador=sku,
                    producto=producto,
                    detalle=f"El SKU figura en Lista Nueva pero no aparece en {cod_ml}, {cod_tn} ni {cod_wc}.",
                )
            )
        if supera_umbral:
            obs_list.append(
                f"Spread >= umbral ({(params.umbral_alerta_spread_pct * D100).quantize(Decimal('0.1'))}%)"
            )
            res.alertas.append(
                AlertaNivelacion(
                    severidad="ALTA",
                    tipo="SPREAD_SUPERIOR_UMBRAL",
                    tienda=origen_ganador.replace("PISO_", ""),
                    sku=sku,
                    identificador=sku,
                    producto=producto,
                    detalle=(
                        f"Spread de {(spread_pct * D100).quantize(Decimal('0.01'))}% "
                        f"(${spread_pesos.quantize(Decimal('0.01'))}) sostenido por {origen_ganador}."
                    ),
                )
            )

        if origen_ml == "BAJA_ML_VS_VIGENTE" and vig_ml_bruto is not None:
            pct_baja = (spread_ml_pct * D100).quantize(Decimal("0.01"))
            obs_list.append(
                f"ALERTA ML baja vs vigente ({pct_baja}%: ${vig_ml_bruto} -> ${final_ml})"
            )
            res.alertas.append(
                AlertaNivelacion(
                    severidad="ALTA",
                    tipo="ML_BAJA_VS_VIGENTE",
                    tienda=cod_ml,
                    sku=sku,
                    identificador=sku,
                    producto=producto,
                    detalle=(
                        f"{cod_tn}/{cod_wc} + recargo (${final_ml}) es menor al precio actual de {cod_ml} "
                        f"(${vig_ml_bruto}, {pct_baja}%). {cod_ml} se ajustó a ${final_ml}; revisar."
                    ),
                )
            )

        r_sku = ResultadoSKU(
            sku=sku,
            marca=marca,
            producto=producto,
            precio_lista_neto=item.precio_neto,
            incluye_iva=item.incluye_iva,
            precio_lista_civa=precio_lista_civa,
            vigente_ml_bruto=vig_ml_bruto,
            vigente_ml_base=vig_ml_base,
            vigente_tn_base=vig_tn_base,
            vigente_ds_base=vig_ds_base,
            precio_web_base_final=precio_web_base_final,
            origen_ganador=origen_ganador,
            spread_pesos=spread_pesos,
            spread_pct=spread_pct,
            final_tn=final_tn,
            cant_bulto=cant_bulto,
            final_bulto_tn=final_bulto_tn,
            final_ds=final_ds,
            objetivo_ml=objetivo_ml,
            precio_ml_bruto_final=precio_ml_bruto_final,
            origen_ml=origen_ml,
            spread_ml_pct=spread_ml_pct,
            final_ml=final_ml,
            presente_ml=presente_ml,
            presente_tn=presente_tn,
            presente_ds=presente_ds,
            supera_umbral_spread=supera_umbral,
            observaciones="; ".join(obs_list),
        )
        res.comparativa.append(r_sku)
        res.comparativa_por_sku[sku] = r_sku

    # Alertar duplicados detectados en Lista Nueva
    for dup in lista_nueva.duplicados:
        res.alertas.append(
            AlertaNivelacion(
                severidad="MEDIA",
                tipo="SKU_DUPLICADO_LISTA_NUEVA",
                tienda="LISTA_NUEVA",
                sku=dup["sku"],
                identificador=f"Fila {dup['fila_nueva']}",
                producto="",
                detalle=(
                    f"SKU repetido en Lista Nueva (fila {dup['fila_anterior']} precio {dup['precio_anterior']} "
                    f"reemplazado por fila {dup['fila_nueva']} precio {dup['precio_nuevo']})."
                ),
            )
        )

    # 3. Proyección fila a fila por plataforma (incluyendo evaluación de Recetas_Combos)
    _proyectar_ml(
        res,
        maestro,
        datos_ml,
        cfg_ml,
        red_ml,
        ml_multipack_rows,
        ml_min_por_sku,
        tn_vig_por_sku,
        ds_vig_por_sku,
        ml_vig_por_sku,
    )
    _proyectar_tn(
        res,
        maestro,
        datos_tn,
        cfg_tn,
        red_tn,
        desc_bulto_tn,
        tn_vig_por_sku,
        ds_vig_por_sku,
        ml_vig_por_sku,
    )
    _proyectar_ds(
        res,
        maestro,
        datos_ds,
        cfg_wc,
        red_wc,
        tn_vig_por_sku,
        ds_vig_por_sku,
        ml_vig_por_sku,
    )

    # 4. Calcular métricas consolidadas de spread y resumen por tienda
    res.metricas = _calcular_metricas(
        res,
        params,
        datos_ml is not None,
        datos_tn is not None,
        datos_ds is not None,
        cfg_ml,
        cfg_tn,
        cfg_wc,
        skus_excluidos_no_web=skus_excluidos_no_web,
    )
    return res


def _proyectar_ml(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    datos_ml: Optional[DatosML],
    cfg_ml: ConfigTienda,
    red_ml: str,
    ml_multipack_rows: Optional[set[int]] = None,
    ml_min_por_sku: Optional[Dict[str, Decimal]] = None,
    tn_vig_por_sku: Optional[Dict[str, Decimal]] = None,
    ds_vig_por_sku: Optional[Dict[str, Decimal]] = None,
    ml_vig_por_sku: Optional[Dict[str, Decimal]] = None,
) -> None:
    if not datos_ml:
        return
    ml_multipack_rows = ml_multipack_rows or set()
    ml_min_por_sku = ml_min_por_sku or {}
    tn_vig_por_sku = tn_vig_por_sku or {}
    ds_vig_por_sku = ds_vig_por_sku or {}
    ml_vig_por_sku = ml_vig_por_sku or {}
    tier_cols_map = {nivel: col_price for nivel, _cq, col_price in datos_ml.tier_cols}
    alertar_combos = maestro.parametros.manejo_combos_sin_sku == "INTACTO_CON_ALERTA"

    cod_ml = cfg_ml.tienda or res.cod_ml
    for f in datos_ml.filas:
        m1_ant = next((e.precio for e in f.escalones if e.nivel == 1), None)

        if not cfg_ml.activa:
            res.detalle_ml.append(
                DetalleFilaML(
                    row_idx=f.row_idx,
                    item_id=f.item_id,
                    sku=f.sku,
                    titulo=f.titulo,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    mayorista1_anterior=m1_ant,
                    mayorista1_nuevo=m1_ant,
                    escalones_nuevos={},
                    tier_cols_map=tier_cols_map,
                    estado="TIENDA_INACTIVA",
                    modificar_en_archivo=False,
                )
            )
            continue

        # Prioridad: si tiene receta en Recetas_Combos (combo o multipack ML), calcular automáticamente
        receta = maestro.buscar_receta_combo(cod_ml, f.item_id, f.titulo)
        if receta is not None:
            p_bruto, p_promo, faltantes, desglose = calcular_precio_receta_combo(
                receta,
                res.comparativa_por_sku,
                tn_vig_por_sku,
                ds_vig_por_sku,
                ml_vig_por_sku,
                red_ml,
            )
            if p_bruto is not None and p_promo is not None and not faltantes:
                delta_c = _delta_pct(f.precio_vigente, p_promo)
                res.combos_calculados.append(
                    DetalleComboCalculado(
                        combo_id=receta.combo_id,
                        tienda="ML",
                        fila=f.row_idx,
                        identificador=f.item_id,
                        nombre_promo=f.titulo,
                        base_precio=receta.base_precio,
                        desglose=desglose,
                        precio_anterior=f.precio_vigente,
                        bruto_calculado=p_bruto,
                        promo_anterior=None,
                        promo_calculada=p_promo,
                        delta_pct=delta_c,
                    )
                )
                res.detalle_ml.append(
                    DetalleFilaML(
                        row_idx=f.row_idx,
                        item_id=f.item_id,
                        sku=f.sku,
                        titulo=f.titulo,
                        precio_anterior=f.precio_vigente,
                        precio_nuevo=p_promo,
                        delta_pct=delta_c,
                        mayorista1_anterior=m1_ant,
                        mayorista1_nuevo=m1_ant,
                        escalones_nuevos={},
                        tier_cols_map=tier_cols_map,
                        estado="COMBO_CALCULADO",
                        modificar_en_archivo=(f.precio_vigente != p_promo),
                    )
                )
                continue
            res.alertas.append(
                AlertaNivelacion(
                    severidad="ALTA",
                    tipo="COMBO_COMPONENTE_SIN_PRECIO",
                    tienda="ML",
                    sku=f.sku,
                    identificador=f.item_id,
                    producto=f.titulo,
                    detalle=f"Receta #{receta.combo_id} sin precio para SKUs: {', '.join(faltantes)}. Dejado intacto.",
                )
            )

        if f.es_combo_sin_sku:
            if alertar_combos:
                res.alertas.append(
                    AlertaNivelacion(
                        severidad="MEDIA",
                        tipo="COMBO_SIN_SKU",
                        tienda="ML",
                        sku="",
                        identificador=f.item_id,
                        producto=f.titulo,
                        detalle="Publicación ML sin SKU (posible combo/pack). Precio dejado intacto.",
                    )
                )
            res.detalle_ml.append(
                DetalleFilaML(
                    row_idx=f.row_idx,
                    item_id=f.item_id,
                    sku="",
                    titulo=f.titulo,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    mayorista1_anterior=m1_ant,
                    mayorista1_nuevo=m1_ant,
                    escalones_nuevos={},
                    tier_cols_map=tier_cols_map,
                    estado="INTACTO_COMBO_SIN_SKU",
                    modificar_en_archivo=False,
                )
            )
            continue

        if f.row_idx in ml_multipack_rows:
            min_ref = ml_min_por_sku.get(f.sku, D0)
            res.alertas.append(
                AlertaNivelacion(
                    severidad="MEDIA",
                    tipo="MULTIPACK_ML_MISMO_SKU",
                    tienda="ML",
                    sku=f.sku,
                    identificador=f.item_id,
                    producto=f.titulo,
                    detalle=(
                        f"Publicación ML comparte SKU '{f.sku}' pero su precio (${f.precio_vigente}) "
                        f"supera 1.8x el precio unitario de referencia (${min_ref}). "
                        f"Posible pack/combo; dejada intacta."
                    ),
                )
            )
            res.detalle_ml.append(
                DetalleFilaML(
                    row_idx=f.row_idx,
                    item_id=f.item_id,
                    sku=f.sku,
                    titulo=f.titulo,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    mayorista1_anterior=m1_ant,
                    mayorista1_nuevo=m1_ant,
                    escalones_nuevos={},
                    tier_cols_map=tier_cols_map,
                    estado="INTACTO_MULTIPACK_ML",
                    modificar_en_archivo=False,
                )
            )
            continue

        r_sku = res.comparativa_por_sku.get(f.sku)
        if r_sku is None:
            res.alertas.append(
                AlertaNivelacion(
                    severidad="INFO",
                    tipo="PRODUCTO_TIENDA_SIN_LISTA",
                    tienda="ML",
                    sku=f.sku,
                    identificador=f.item_id,
                    producto=f.titulo,
                    detalle="SKU presente en ML pero ausente en Lista Nueva. Precio dejado intacto.",
                )
            )
            res.detalle_ml.append(
                DetalleFilaML(
                    row_idx=f.row_idx,
                    item_id=f.item_id,
                    sku=f.sku,
                    titulo=f.titulo,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    mayorista1_anterior=m1_ant,
                    mayorista1_nuevo=m1_ant,
                    escalones_nuevos={},
                    tier_cols_map=tier_cols_map,
                    estado="SIN_CRUCE_LISTA_NUEVA",
                    modificar_en_archivo=False,
                )
            )
            continue

        nuevo_precio = r_sku.final_ml
        # Mayorista 1 (BASE_WEB) coincide exactamente con Base TN/DS (= Precio_ML / (1 + Recargo_ML))
        escalones_nuevos = calcular_escalones_ml(
            f.escalones,
            f.precio_vigente,
            nuevo_precio,
            r_sku.precio_web_base_final,
            cfg_ml.ml_mayorista_regla,
            red_ml,
        )
        m1_nvo = escalones_nuevos.get(1, m1_ant)

        cambio_precio = f.precio_vigente != nuevo_precio
        cambio_tier = any(
            escalones_nuevos.get(e.nivel) != e.precio
            for e in f.escalones
            if e.nivel in escalones_nuevos
        )
        modificar = cambio_precio or cambio_tier
        estado = "ACTUALIZADO" if modificar else "SIN_CAMBIO"

        res.detalle_ml.append(
            DetalleFilaML(
                row_idx=f.row_idx,
                item_id=f.item_id,
                sku=f.sku,
                titulo=f.titulo,
                precio_anterior=f.precio_vigente,
                precio_nuevo=nuevo_precio,
                delta_pct=_delta_pct(f.precio_vigente, nuevo_precio),
                mayorista1_anterior=m1_ant,
                mayorista1_nuevo=m1_nvo,
                escalones_nuevos=escalones_nuevos,
                tier_cols_map=tier_cols_map,
                estado=estado,
                modificar_en_archivo=modificar,
            )
        )


def _proyectar_tn(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    datos_tn: Optional[DatosTN],
    cfg_tn: ConfigTienda,
    red_tn: str,
    desc_bulto_tn: Decimal,
    tn_vig_por_sku: Optional[Dict[str, Decimal]] = None,
    ds_vig_por_sku: Optional[Dict[str, Decimal]] = None,
    ml_vig_por_sku: Optional[Dict[str, Decimal]] = None,
) -> None:
    if not datos_tn:
        return
    tn_vig_por_sku = tn_vig_por_sku or {}
    ds_vig_por_sku = ds_vig_por_sku or {}
    ml_vig_por_sku = ml_vig_por_sku or {}
    alertar_combos = maestro.parametros.manejo_combos_sin_sku == "INTACTO_CON_ALERTA"
    alertar_promos = maestro.parametros.manejo_promo_tn == "INTACTO_CON_ALERTA"

    cod_tn = cfg_tn.tienda or res.cod_tn
    for f in datos_tn.filas:
        prop_txt = f"{f.prop1_nombre}: {f.prop1_valor}".strip(": ") if (f.prop1_nombre or f.prop1_valor) else ""

        if not cfg_tn.activa:
            res.detalle_tn.append(
                DetalleFilaTN(
                    row_idx=f.row_idx,
                    url_id=f.url_id,
                    nombre=f.nombre_efectivo,
                    prop1=prop_txt,
                    tipo_fila=f.tipo_fila,
                    sku=f.sku,
                    cant_bulto_usada=f.cant_bulto_fila,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    promo_vigente=f.precio_promo,
                    estado="TIENDA_INACTIVA",
                    modificar_en_archivo=False,
                )
            )
            continue

        # Prioridad: si tiene receta en Recetas_Combos, calcular Bruto (Precio) y Promo (Precio promocional)
        receta = maestro.buscar_receta_combo(cod_tn, f.url_id, f.nombre_efectivo)
        if receta is not None:
            p_bruto, p_promo, faltantes, desglose = calcular_precio_receta_combo(
                receta,
                res.comparativa_por_sku,
                tn_vig_por_sku,
                ds_vig_por_sku,
                ml_vig_por_sku,
                red_tn,
            )
            if p_bruto is not None and p_promo is not None and not faltantes:
                tiene_desc = p_promo < p_bruto
                promo_final = p_promo if tiene_desc else f.precio_promo
                modif_promo = tiene_desc and (f.precio_promo != p_promo)
                modif = (f.precio_vigente != p_bruto) or modif_promo
                delta_c = _delta_pct(f.precio_promo or f.precio_vigente, p_promo)
                res.combos_calculados.append(
                    DetalleComboCalculado(
                        combo_id=receta.combo_id,
                        tienda="TN",
                        fila=f.row_idx + 2,
                        identificador=f.url_id,
                        nombre_promo=f.nombre_efectivo,
                        base_precio=receta.base_precio,
                        desglose=desglose,
                        precio_anterior=f.precio_vigente,
                        bruto_calculado=p_bruto,
                        promo_anterior=f.precio_promo,
                        promo_calculada=p_promo,
                        delta_pct=delta_c,
                    )
                )
                res.detalle_tn.append(
                    DetalleFilaTN(
                        row_idx=f.row_idx,
                        url_id=f.url_id,
                        nombre=f.nombre_efectivo,
                        prop1=prop_txt,
                        tipo_fila="COMBO",
                        sku=f.sku,
                        cant_bulto_usada=None,
                        precio_anterior=f.precio_vigente,
                        precio_nuevo=p_bruto,
                        delta_pct=_delta_pct(f.precio_vigente, p_bruto),
                        promo_vigente=f.precio_promo,
                        estado="COMBO_CALCULADO",
                        modificar_en_archivo=modif,
                        promo_nueva=(p_promo if tiene_desc else None),
                        modificar_promo_en_archivo=tiene_desc,
                    )
                )
                continue
            res.alertas.append(
                AlertaNivelacion(
                    severidad="ALTA",
                    tipo="COMBO_COMPONENTE_SIN_PRECIO",
                    tienda="TN",
                    sku=f.sku,
                    identificador=f.url_id,
                    producto=f.nombre_efectivo,
                    detalle=f"Receta #{receta.combo_id} sin precio para SKUs: {', '.join(faltantes)}. Dejado intacto.",
                )
            )

        if f.tipo_fila == "COMBO" or not f.sku:
            if alertar_combos:
                res.alertas.append(
                    AlertaNivelacion(
                        severidad="MEDIA",
                        tipo="COMBO_SIN_SKU",
                        tienda="TN",
                        sku="",
                        identificador=f.url_id,
                        producto=f.nombre_efectivo,
                        detalle="Fila Tienda Nube sin SKU (combo/kit). Precio dejado intacto.",
                    )
                )
            res.detalle_tn.append(
                DetalleFilaTN(
                    row_idx=f.row_idx,
                    url_id=f.url_id,
                    nombre=f.nombre_efectivo,
                    prop1=prop_txt,
                    tipo_fila="COMBO",
                    sku="",
                    cant_bulto_usada=None,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    promo_vigente=f.precio_promo,
                    estado="INTACTO_COMBO_SIN_SKU",
                    modificar_en_archivo=False,
                )
            )
            continue

        if f.tiene_promo:
            if alertar_promos:
                res.alertas.append(
                    AlertaNivelacion(
                        severidad="MEDIA",
                        tipo="PROMO_MANUAL_TN",
                        tienda="TN",
                        sku=f.sku,
                        identificador=f.url_id,
                        producto=f.nombre_efectivo,
                        detalle=(
                            f"Fila TN con precio promocional vigente (${f.precio_promo}). "
                            f"Dejada intacta según MANEJO_PROMO_TN."
                        ),
                    )
                )
            res.detalle_tn.append(
                DetalleFilaTN(
                    row_idx=f.row_idx,
                    url_id=f.url_id,
                    nombre=f.nombre_efectivo,
                    prop1=prop_txt,
                    tipo_fila=f.tipo_fila,
                    sku=f.sku,
                    cant_bulto_usada=f.cant_bulto_fila,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    promo_vigente=f.precio_promo,
                    estado="INTACTO_PROMO_MANUAL",
                    modificar_en_archivo=False,
                )
            )
            continue

        r_sku = res.comparativa_por_sku.get(f.sku)
        if r_sku is None:
            res.alertas.append(
                AlertaNivelacion(
                    severidad="INFO",
                    tipo="PRODUCTO_TIENDA_SIN_LISTA",
                    tienda="TN",
                    sku=f.sku,
                    identificador=f.url_id,
                    producto=f.nombre_efectivo,
                    detalle=f"SKU presente en TN ({f.tipo_fila}) pero ausente en Lista Nueva. Precio dejado intacto.",
                )
            )
            res.detalle_tn.append(
                DetalleFilaTN(
                    row_idx=f.row_idx,
                    url_id=f.url_id,
                    nombre=f.nombre_efectivo,
                    prop1=prop_txt,
                    tipo_fila=f.tipo_fila,
                    sku=f.sku,
                    cant_bulto_usada=f.cant_bulto_fila,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    promo_vigente=f.precio_promo,
                    estado="SIN_CRUCE_LISTA_NUEVA",
                    modificar_en_archivo=False,
                )
            )
            continue

        if f.tipo_fila == "BULTO":
            cant_usar = f.cant_bulto_fila or r_sku.cant_bulto
            if not cfg_tn.aplica_bulto or not cant_usar or cant_usar <= 1:
                res.detalle_tn.append(
                    DetalleFilaTN(
                        row_idx=f.row_idx,
                        url_id=f.url_id,
                        nombre=f.nombre_efectivo,
                        prop1=prop_txt,
                        tipo_fila="BULTO",
                        sku=f.sku,
                        cant_bulto_usada=cant_usar,
                        precio_anterior=f.precio_vigente,
                        precio_nuevo=f.precio_vigente,
                        delta_pct=D0,
                        promo_vigente=f.precio_promo,
                        estado="BULTO_DESACTIVADO",
                        modificar_en_archivo=False,
                    )
                )
                continue
            nuevo_precio = calcular_precio_bulto(
                r_sku.final_tn, cant_usar, desc_bulto_tn, red_tn
            )
        else:
            cant_usar = 1
            nuevo_precio = r_sku.final_tn

        modificar = f.precio_vigente != nuevo_precio
        estado = "ACTUALIZADO" if modificar else "SIN_CAMBIO"

        res.detalle_tn.append(
            DetalleFilaTN(
                row_idx=f.row_idx,
                url_id=f.url_id,
                nombre=f.nombre_efectivo,
                prop1=prop_txt,
                tipo_fila=f.tipo_fila,
                sku=f.sku,
                cant_bulto_usada=cant_usar if f.tipo_fila == "BULTO" else None,
                precio_anterior=f.precio_vigente,
                precio_nuevo=nuevo_precio,
                delta_pct=_delta_pct(f.precio_vigente, nuevo_precio),
                promo_vigente=f.precio_promo,
                estado=estado,
                modificar_en_archivo=modificar,
            )
        )


def _proyectar_ds(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    datos_ds: Optional[DatosDS],
    cfg_ds: ConfigTienda,
    red_ds: str = "ENTERO",
    tn_vig_por_sku: Optional[Dict[str, Decimal]] = None,
    ds_vig_por_sku: Optional[Dict[str, Decimal]] = None,
    ml_vig_por_sku: Optional[Dict[str, Decimal]] = None,
) -> None:
    if not datos_ds:
        return
    tn_vig_por_sku = tn_vig_por_sku or {}
    ds_vig_por_sku = ds_vig_por_sku or {}
    ml_vig_por_sku = ml_vig_por_sku or {}
    alertar_combos = maestro.parametros.manejo_combos_sin_sku == "INTACTO_CON_ALERTA"

    cod_wc = cfg_ds.tienda or res.cod_wc
    nom_wc = cfg_ds.nombre or res.nombre_wc or cod_wc

    for f in datos_ds.filas:
        if not cfg_ds.activa:
            res.detalle_ds.append(
                DetalleFilaDS(
                    row_idx=f.row_idx,
                    id_ds=f.id_ds,
                    sku=f.sku,
                    nombre=f.nombre,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    estado="TIENDA_INACTIVA",
                    modificar_en_archivo=False,
                    promo_vigente=f.precio_promo,
                )
            )
            continue

        receta = maestro.buscar_receta_combo(cod_wc, f.id_ds, f.nombre)
        if receta is not None:
            p_bruto, p_promo, faltantes, desglose = calcular_precio_receta_combo(
                receta,
                res.comparativa_por_sku,
                tn_vig_por_sku,
                ds_vig_por_sku,
                ml_vig_por_sku,
                red_ds,
            )
            if p_bruto is not None and p_promo is not None and not faltantes:
                tiene_desc = p_promo < p_bruto
                promo_final = p_promo if tiene_desc else f.precio_promo
                modif = (f.precio_vigente != p_bruto) or (tiene_desc and f.precio_promo != p_promo)
                delta_c = _delta_pct(f.precio_promo or f.precio_vigente, p_promo)
                res.combos_calculados.append(
                    DetalleComboCalculado(
                        combo_id=receta.combo_id,
                        tienda=cod_wc,
                        fila=f.row_idx + 2,
                        identificador=f.id_ds,
                        nombre_promo=f.nombre,
                        base_precio=receta.base_precio,
                        desglose=desglose,
                        precio_anterior=f.precio_vigente,
                        bruto_calculado=p_bruto,
                        promo_anterior=f.precio_promo,
                        promo_calculada=p_promo,
                        delta_pct=delta_c,
                    )
                )
                res.detalle_ds.append(
                    DetalleFilaDS(
                        row_idx=f.row_idx,
                        id_ds=f.id_ds,
                        sku=f.sku,
                        nombre=f.nombre,
                        precio_anterior=f.precio_vigente,
                        precio_nuevo=p_bruto,
                        delta_pct=_delta_pct(f.precio_vigente, p_bruto),
                        estado="COMBO_CALCULADO",
                        modificar_en_archivo=modif,
                        promo_vigente=f.precio_promo,
                        promo_nueva=(p_promo if tiene_desc else None),
                        modificar_promo_en_archivo=tiene_desc,
                    )
                )
                continue
            res.alertas.append(
                AlertaNivelacion(
                    severidad="ALTA",
                    tipo="COMBO_COMPONENTE_SIN_PRECIO",
                    tienda=cod_wc,
                    sku=f.sku,
                    identificador=f.id_ds,
                    producto=f.nombre,
                    detalle=f"Receta #{receta.combo_id} sin precio para SKUs: {', '.join(faltantes)}. Dejado intacto.",
                )
            )

        if f.es_combo_sin_sku or not f.sku:
            if alertar_combos:
                res.alertas.append(
                    AlertaNivelacion(
                        severidad="MEDIA",
                        tipo="COMBO_SIN_SKU",
                        tienda=cod_wc,
                        sku="",
                        identificador=f.id_ds,
                        producto=f.nombre,
                        detalle=f"Producto {nom_wc} sin SKU. Precio dejado intacto.",
                    )
                )
            res.detalle_ds.append(
                DetalleFilaDS(
                    row_idx=f.row_idx,
                    id_ds=f.id_ds,
                    sku="",
                    nombre=f.nombre,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    estado="INTACTO_COMBO_SIN_SKU",
                    modificar_en_archivo=False,
                    promo_vigente=f.precio_promo,
                )
            )
            continue

        r_sku = res.comparativa_por_sku.get(f.sku)
        if r_sku is None:
            res.alertas.append(
                AlertaNivelacion(
                    severidad="INFO",
                    tipo="PRODUCTO_TIENDA_SIN_LISTA",
                    tienda=cod_wc,
                    sku=f.sku,
                    identificador=f.id_ds,
                    producto=f.nombre,
                    detalle=f"SKU presente en {nom_wc} pero ausente en Lista Nueva. Precio dejado intacto.",
                )
            )
            res.detalle_ds.append(
                DetalleFilaDS(
                    row_idx=f.row_idx,
                    id_ds=f.id_ds,
                    sku=f.sku,
                    nombre=f.nombre,
                    precio_anterior=f.precio_vigente,
                    precio_nuevo=f.precio_vigente,
                    delta_pct=D0,
                    estado="SIN_CRUCE_LISTA_NUEVA",
                    modificar_en_archivo=False,
                )
            )
            continue

        nuevo_precio = r_sku.final_ds
        modificar = f.precio_vigente != nuevo_precio
        estado = "ACTUALIZADO" if modificar else "SIN_CAMBIO"

        res.detalle_ds.append(
            DetalleFilaDS(
                row_idx=f.row_idx,
                id_ds=f.id_ds,
                sku=f.sku,
                nombre=f.nombre,
                precio_anterior=f.precio_vigente,
                precio_nuevo=nuevo_precio,
                delta_pct=_delta_pct(f.precio_vigente, nuevo_precio),
                estado=estado,
                modificar_en_archivo=modificar,
            )
        )


# -------------------------------------------------------------------------
# MÉTRICAS Y KPIs DE SPREAD (100% DECIMAL)
# -------------------------------------------------------------------------


def _resumen_de_tienda(
    codigo: str,
    nombre: str,
    cargada: bool,
    activa: bool,
    filas: List[Any],
    comparativa_por_sku: Dict[str, ResultadoSKU],
) -> ResumenTienda:
    rt = ResumenTienda(
        tienda=codigo, nombre_tienda=nombre, cargada=cargada, activa=activa
    )
    if not cargada:
        return rt

    rt.total_filas = len(filas)
    deltas: List[Decimal] = []
    spreads: List[Decimal] = []
    skus_vistos: set[str] = set()

    for f in filas:
        est = f.estado
        if est in {"ACTUALIZADO", "AJUSTE_MANUAL", "COMBO_CALCULADO"}:
            rt.actualizadas += 1
        elif est == "SIN_CAMBIO":
            rt.sin_cambio += 1
        elif est in {"INTACTO_COMBO_SIN_SKU", "INTACTO_MULTIPACK_ML"}:
            rt.intactas_combo += 1
        elif est == "INTACTO_PROMO_MANUAL":
            rt.intactas_promo += 1
        elif est == "SIN_CRUCE_LISTA_NUEVA":
            rt.sin_cruce += 1

        if est in {"ACTUALIZADO", "SIN_CAMBIO"} and f.delta_pct is not None:
            deltas.append(f.delta_pct)
        if f.sku and f.sku in comparativa_por_sku and f.sku not in skus_vistos:
            skus_vistos.add(f.sku)
            spreads.append(comparativa_por_sku[f.sku].spread_pct)

    if deltas:
        rt.variacion_pct_promedio = sum(deltas, D0) / Decimal(len(deltas))
    if spreads:
        rt.spread_pct_promedio_vs_lista = sum(spreads, D0) / Decimal(len(spreads))
    return rt


def _calcular_metricas(
    res: ResultadoNivelacion,
    params: ParametrosGlobales,
    ml_cargada: bool,
    tn_cargada: bool,
    ds_cargada: bool,
    cfg_ml: ConfigTienda,
    cfg_tn: ConfigTienda,
    cfg_ds: ConfigTienda,
    skus_excluidos_no_web: int = 0,
) -> MetricasSpread:
    m = MetricasSpread(
        umbral_alerta_pct=params.umbral_alerta_spread_pct,
        skus_lista_excluidos_no_web=skus_excluidos_no_web,
    )
    comp = res.comparativa
    total = len(comp)
    m.total_skus = total

    if total > 0:
        d_total = Decimal(total)
        m.skus_gana_lista = sum(1 for r in comp if r.origen_ganador == "LISTA_NUEVA")
        m.skus_piso_tn = sum(1 for r in comp if r.origen_ganador == f"PISO_{res.cod_tn}")
        m.skus_piso_ds = sum(1 for r in comp if r.origen_ganador == f"PISO_{res.cod_wc}")
        m.skus_piso_web = total - m.skus_gana_lista
        # En el modelo de 2 grupos, skus_piso_ml contabiliza los SKUs donde TN/DS + recargo
        # resultó menor al vigente de ML (ML bajó con alerta ML_BAJA_VS_VIGENTE).
        m.skus_piso_ml = sum(1 for r in comp if r.origen_ml == "BAJA_ML_VS_VIGENTE")
        m.pct_gana_lista = Decimal(m.skus_gana_lista) / d_total
        m.pct_piso_web = Decimal(m.skus_piso_web) / d_total
        m.skus_sin_presencia_web = sum(
            1 for r in comp if not (r.presente_ml or r.presente_tn or r.presente_ds)
        )

        spreads_pct = [r.spread_pct for r in comp]
        spreads_pesos = [r.spread_pesos for r in comp]
        m.spread_pct_promedio = sum(spreads_pct, D0) / d_total
        m.spread_pesos_promedio = sum(spreads_pesos, D0) / d_total
        m.spread_pct_mediano = _calcular_mediana(spreads_pct)

        peor = max(comp, key=lambda r: (r.spread_pct, r.spread_pesos))
        m.spread_pct_maximo = peor.spread_pct
        m.sku_spread_maximo = peor.sku
        m.skus_sobre_umbral = sum(1 for r in comp if r.supera_umbral_spread)

        # Distribución por rangos de spread
        c0 = sum(1 for r in comp if r.spread_pct <= D0)
        c1 = sum(1 for r in comp if D0 < r.spread_pct <= Decimal("0.05"))
        c2 = sum(1 for r in comp if Decimal("0.05") < r.spread_pct <= Decimal("0.15"))
        c3 = sum(1 for r in comp if Decimal("0.15") < r.spread_pct <= Decimal("0.30"))
        c4 = sum(1 for r in comp if r.spread_pct > Decimal("0.30"))

        tramos_raw = [
            ("0% Exacto (Lista Nueva)", c0),
            ("0.01% - 5%", c1),
            ("5.01% - 15%", c2),
            ("15.01% - 30%", c3),
            ("> 30%", c4),
        ]
        m.distribucion_spread = [
            TramoSpread(etiqueta=et, cantidad=cnt, porcentaje=Decimal(cnt) / d_total)
            for et, cnt in tramos_raw
        ]

        # Top 15 SKUs con mayor spread (> 0 primero, o top general)
        ordenados = sorted(
            comp, key=lambda r: (r.spread_pct, r.spread_pesos), reverse=True
        )
        m.top_spreads = ordenados[:15]

    m.resumen_tiendas = [
        _resumen_de_tienda(
            res.cod_ml,
            cfg_ml.nombre or res.nombre_ml,
            ml_cargada,
            cfg_ml.activa,
            res.detalle_ml,
            res.comparativa_por_sku,
        ),
        _resumen_de_tienda(
            res.cod_tn,
            cfg_tn.nombre or res.nombre_tn,
            tn_cargada,
            cfg_tn.activa,
            res.detalle_tn,
            res.comparativa_por_sku,
        ),
        _resumen_de_tienda(
            res.cod_wc,
            cfg_ds.nombre or res.nombre_wc,
            ds_cargada,
            cfg_ds.activa,
            res.detalle_ds,
            res.comparativa_por_sku,
        ),
    ]
    return m


def aplicar_ajustes_manuales(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    ajustes: List[AjusteManual],
    ml_cargada: bool,
    tn_cargada: bool,
    ds_cargada: bool,
) -> int:
    """
    Aplica overrides manuales (combos, multipacks, promos o alertas revisadas) sobre
    detalle_ml, detalle_tn y detalle_ds con prioridad absoluta y actualiza los resúmenes
    por tienda. Retorna la cantidad total de filas modificadas manualmente.
    """
    if not ajustes:
        return 0

    # Indexar ajustes por (tienda, fila) y fallback por (tienda, identificador)
    por_fila: Dict[Tuple[str, int], AjusteManual] = {}
    por_id: Dict[Tuple[str, str], AjusteManual] = {}
    for aj in ajustes:
        t = aj.tienda.strip().upper()
        if aj.fila is not None:
            por_fila[(t, aj.fila)] = aj
        if aj.identificador:
            por_id[(t, aj.identificador.strip().lower())] = aj

    cod_ml = res.cod_ml or maestro.codigo_plataforma("mercadolibre")
    cod_tn = res.cod_tn or maestro.codigo_plataforma("tiendanube")
    cod_wc = res.cod_wc or maestro.codigo_plataforma("woocommerce")

    aplicados = 0

    # 1. Mercado Libre: si ignorar=True deja la fila intacta; si no, Precio <- Precio Promo (o Bruto)
    #    y Mayorista 1 <- Precio Mayorista.
    for det in res.detalle_ml:
        aj = por_fila.get((cod_ml, det.row_idx)) or por_id.get((cod_ml, det.item_id.strip().lower()))
        if not aj:
            continue
        if aj.ignorar:
            det.precio_nuevo = det.precio_anterior
            det.delta_pct = D0
            det.mayorista1_nuevo = det.mayorista1_anterior
            det.escalones_nuevos = {}
            det.estado = "IGNORADO_MANUAL"
            det.modificar_en_archivo = False
            aplicados += 1
            continue
        cambio = False
        precio_ml_obj = (
            aj.precio_promo
            if (aj.precio_promo is not None and aj.precio_promo > D0)
            else aj.precio_bruto
        )
        if precio_ml_obj is not None and precio_ml_obj > D0:
            det.precio_nuevo = precio_ml_obj
            det.delta_pct = _delta_pct(det.precio_anterior, det.precio_nuevo)
            cambio = True
        if aj.precio_mayorista is not None and aj.precio_mayorista > D0:
            det.mayorista1_nuevo = aj.precio_mayorista
            det.escalones_nuevos[1] = aj.precio_mayorista
            cambio = True
        if cambio:
            det.estado = "AJUSTE_MANUAL"
            det.modificar_en_archivo = True
            aplicados += 1

    # 2. Tienda Nube (Fila = row_idx + 2): si ignorar=True deja intacta; si no, Precio <- Bruto, Promo <- Promo.
    for det in res.detalle_tn:
        aj = por_fila.get((cod_tn, det.row_idx + 2))
        if not aj and det.tipo_fila != "BULTO":
            aj = por_id.get((cod_tn, det.url_id.strip().lower()))
        if not aj:
            continue
        if aj.ignorar:
            det.precio_nuevo = det.precio_anterior
            det.delta_pct = D0
            det.promo_nueva = None
            det.modificar_promo_en_archivo = False
            det.estado = "IGNORADO_MANUAL"
            det.modificar_en_archivo = False
            aplicados += 1
            continue
        cambio = False
        if aj.precio_bruto is not None and aj.precio_bruto > D0:
            det.precio_nuevo = aj.precio_bruto
            det.delta_pct = _delta_pct(det.precio_anterior, det.precio_nuevo)
            cambio = True
        if aj.precio_promo is not None and aj.precio_promo > D0:
            det.promo_nueva = aj.precio_promo
            det.modificar_promo_en_archivo = True
            cambio = True
        if cambio:
            det.estado = "AJUSTE_MANUAL"
            det.modificar_en_archivo = True
            aplicados += 1

    # 3. WooCommerce (Fila = row_idx + 2): si ignorar=True deja intacta; si no, Precio normal <- Bruto, Rebajado <- Promo.
    for det in res.detalle_ds:
        aj = por_fila.get((cod_wc, det.row_idx + 2)) or por_id.get((cod_wc, det.id_ds.strip().lower()))
        if not aj:
            continue
        if aj.ignorar:
            det.precio_nuevo = det.precio_anterior
            det.delta_pct = D0
            det.promo_nueva = None
            det.modificar_promo_en_archivo = False
            det.estado = "IGNORADO_MANUAL"
            det.modificar_en_archivo = False
            aplicados += 1
            continue
        cambio = False
        if aj.precio_bruto is not None and aj.precio_bruto > D0:
            det.precio_nuevo = aj.precio_bruto
            det.delta_pct = _delta_pct(det.precio_anterior, det.precio_nuevo)
            cambio = True
        if aj.precio_promo is not None and aj.precio_promo > D0:
            det.promo_nueva = aj.precio_promo
            det.modificar_promo_en_archivo = True
            cambio = True
        if cambio:
            det.estado = "AJUSTE_MANUAL"
            det.modificar_en_archivo = True
            aplicados += 1

    if aplicados > 0:
        cfg_ml = maestro.obtener_tienda_por_plataforma("mercadolibre")
        cfg_tn = maestro.obtener_tienda_por_plataforma("tiendanube")
        cfg_wc = maestro.obtener_tienda_por_plataforma("woocommerce")
        res.metricas.resumen_tiendas = [
            _resumen_de_tienda(
                cod_ml,
                cfg_ml.nombre or res.nombre_ml,
                ml_cargada,
                cfg_ml.activa,
                res.detalle_ml,
                res.comparativa_por_sku,
            ),
            _resumen_de_tienda(
                cod_tn,
                cfg_tn.nombre or res.nombre_tn,
                tn_cargada,
                cfg_tn.activa,
                res.detalle_tn,
                res.comparativa_por_sku,
            ),
            _resumen_de_tienda(
                cod_wc,
                cfg_wc.nombre or res.nombre_wc,
                ds_cargada,
                cfg_wc.activa,
                res.detalle_ds,
                res.comparativa_por_sku,
            ),
        ]

    return aplicados


# -------------------------------------------------------------------------
# SUITE DETERMINISTA (--test) PARA VALIDAR INVARIANTES DE B3
# -------------------------------------------------------------------------


def _ejecutar_tests() -> int:
    print("=== SMOKE TEST lp_proc_nivelacion.py (B3) ===")

    # 1. Redondeos exactos Decimal
    assert redondear_precio(Decimal("1234.50"), "ENTERO") == Decimal("1235")
    assert redondear_precio(Decimal("1234.49"), "ENTERO") == Decimal("1234")
    assert redondear_precio(Decimal("1234.567"), "DECIMALES_2") == Decimal("1234.57")
    assert redondear_precio(Decimal("1234.50"), "MULT_10") == Decimal("1230")
    assert redondear_precio(Decimal("1235.00"), "MULT_10") == Decimal("1240")
    assert redondear_precio(Decimal("1250.00"), "MULT_100") == Decimal("1300")
    print("[OK] Redondeos ENTERO / DECIMALES_2 / MULT_10 / MULT_100 verificados")

    # 2. Invariante Anti-Inflación ML +10% y Nivelación Unificada
    maestro = MaestroConfig(
        ruta_origen=Path("virtual_maestro.xlsx"),
        parametros=ParametrosGlobales(
            iva_default=Decimal("0.21"),
            descuento_bulto_default=Decimal("0.10"),
            redondeo_default="ENTERO",
            manejo_combos_sin_sku="INTACTO_CON_ALERTA",
            manejo_promo_tn="INTACTO_CON_ALERTA",
            umbral_alerta_spread_pct=Decimal("0.15"),
        ),
        tiendas={
            "ML": ConfigTienda(
                tienda="ML",
                nombre="Mercado Libre",
                plataforma="mercadolibre",
                activa=True,
                recargo_pct=Decimal("0.10"),
                aplica_bulto=False,
                descuento_bulto_pct=Decimal("0.10"),
                redondeo="DEFAULT",
                ml_mayorista_regla="BASE_WEB",
            ),
            "TN": ConfigTienda(
                tienda="TN",
                nombre="Tienda Nube",
                plataforma="tiendanube",
                activa=True,
                recargo_pct=Decimal("0.00"),
                aplica_bulto=True,
                descuento_bulto_pct=Decimal("0.10"),
                redondeo="DEFAULT",
                ml_mayorista_regla="N/A",
            ),
            "WC": ConfigTienda(
                tienda="WC",
                nombre="Tienda Web Demo",
                plataforma="woocommerce",
                activa=True,
                recargo_pct=Decimal("0.00"),
                aplica_bulto=False,
                descuento_bulto_pct=Decimal("0.10"),
                redondeo="DEFAULT",
                ml_mayorista_regla="N/A",
            ),
        },
        orden_tiendas=["ML", "TN", "WC"],
    )

    # Caso A: SKU_CREA -> Lista Nueva 9000 + IVA = 10890. WC vigente = 11616 -> Grupo 1 gana PISO_WC=11616
    # Caso B: SKU_POTE -> Lista Nueva 5000 + IVA = 6050. Vigente TN = 5051, ML = 5556.1 (base 5051). Gana LISTA_NUEVA (Spread 0%)
    #   Bulto TN x 12 con -10% = 6050 * 12 * 0.90 = 65340
    # Caso C: SKU_ALTO -> Lista Nueva 1000 + IVA = 1210. Vigente TN = 2000 (Spread = +65.29% > 15% umbral!)
    lista = ResultadoListaNueva(
        ruta_origen=Path("virtual_lista.xlsx"),
        items=[
            ItemListaNueva("SKU_CREA", "Suplemento Demo", Decimal("9000"), False, None, "MARCA_DEMO", 2),
            ItemListaNueva("SKU_POTE", "Pote 500", Decimal("5000"), False, 12, "MARCA_DEMO", 3),
            ItemListaNueva("SKU_ALTO", "Producto Caro", Decimal("1000"), False, None, "MARCA_DEMO", 4),
        ],
    )
    lista.items_por_sku = {i.sku: i for i in lista.items}

    datos_ml = DatosML(
        ruta_origen=Path("ml.xlsx"),
        hoja="Publicaciones",
        col_price=8,
        col_sku=5,
        col_item_id=2,
        tier_cols=[(1, 11, 12), (2, 13, 14)],
        filas=[
            FilaML(
                row_idx=7, family_id="1", item_id="MLA_COMBO", variation_id="",
                sku_original="", sku="", titulo="Combo 3x2 Sin SKU", variantes="",
                precio_vigente=Decimal("15000"), precio_promo_raw="-", moneda="$",
                escalones=[], es_combo_sin_sku=True,
            ),
            FilaML(
                row_idx=8, family_id="2", item_id="MLA_CREA", variation_id="",
                sku_original="SKU_CREA", sku="SKU_CREA", titulo="Suplemento Demo", variantes="",
                precio_vigente=Decimal("12777.6"), precio_promo_raw="-", moneda="$",
                escalones=[
                    EscalonMayoristaML(1, 11, 12, Decimal("5"), Decimal("11616")),
                    EscalonMayoristaML(2, 13, 14, Decimal("10"), Decimal("10454.4")),
                ],
                es_combo_sin_sku=False,
            ),
            FilaML(
                row_idx=9, family_id="3", item_id="MLA_POTE", variation_id="",
                sku_original="SKU_POTE", sku="SKU_POTE", titulo="Pote 500", variantes="",
                precio_vigente=Decimal("5556.1"), precio_promo_raw="-", moneda="$",
                escalones=[EscalonMayoristaML(1, 11, 12, Decimal("5"), Decimal("5051"))],
                es_combo_sin_sku=False,
            ),
        ],
    )

    datos_tn = DatosTN(
        ruta_origen=Path("tn.csv"),
        encoding="latin-1",
        delimitador=";",
        lineterminator="\n",
        headers=["Identificador de URL"] * 31,
        col_precio=9,
        col_promo=10,
        col_sku=16,
        filas=[
            FilaTN(
                row_idx=0, url_id="pote-500", nombre_propio="Pote 500", nombre_efectivo="Pote 500",
                prop1_nombre="Cantidad", prop1_valor="1", sku_original="SKU_POTE", sku="SKU_POTE",
                precio_raw="5,051.00", precio_vigente=Decimal("5051.00"),
                precio_promo_raw="", precio_promo=None, tiene_promo=False,
                tipo_fila="UNIDAD", cant_bulto_fila=None,
            ),
            FilaTN(
                row_idx=1, url_id="pote-500", nombre_propio="", nombre_efectivo="Pote 500",
                prop1_nombre="Cantidad", prop1_valor="12", sku_original="SKU_POTE", sku="SKU_POTE",
                precio_raw="54,550.80", precio_vigente=Decimal("54550.80"),
                precio_promo_raw="", precio_promo=None, tiene_promo=False,
                tipo_fila="BULTO", cant_bulto_fila=12,
            ),
            FilaTN(
                row_idx=2, url_id="prod-caro", nombre_propio="Prod Caro", nombre_efectivo="Prod Caro",
                prop1_nombre="", prop1_valor="", sku_original="SKU_ALTO", sku="SKU_ALTO",
                precio_raw="2,000.00", precio_vigente=Decimal("2000.00"),
                precio_promo_raw="", precio_promo=None, tiene_promo=False,
                tipo_fila="UNIDAD", cant_bulto_fila=None,
            ),
            FilaTN(
                row_idx=3, url_id="combo-x", nombre_propio="Combo X", nombre_efectivo="Combo X",
                prop1_nombre="", prop1_valor="", sku_original="", sku="",
                precio_raw="20,000.00", precio_vigente=Decimal("20000.00"),
                precio_promo_raw="16,000.00", precio_promo=Decimal("16000.00"), tiene_promo=True,
                tipo_fila="COMBO", cant_bulto_fila=None,
            ),
            FilaTN(
                row_idx=4, url_id="pote-promo", nombre_propio="Pote Promo", nombre_efectivo="Pote Promo",
                prop1_nombre="", prop1_valor="", sku_original="SKU_POTE", sku="SKU_POTE",
                precio_raw="5,051.00", precio_vigente=Decimal("5051.00"),
                precio_promo_raw="4,500.00", precio_promo=Decimal("4500.00"), tiene_promo=True,
                tipo_fila="UNIDAD", cant_bulto_fila=None,
            ),
        ],
    )

    datos_ds = DatosDS(
        ruta_origen=Path("wc.csv"),
        encoding="utf-8-sig",
        delimitador=",",
        lineterminator="\n",
        headers=["ID", "SKU", "Nombre", "Precio normal"],
        col_precio=3,
        col_sku=1,
        col_id=0,
        col_nombre=2,
        filas=[
            FilaDS(
                row_idx=0, id_ds="1548", sku_original="SKU_CREA", sku="SKU_CREA",
                nombre="Suplemento Demo", precio_raw="11616", precio_vigente=Decimal("11616"),
            )
        ],
    )

    out = ejecutar_nivelacion("TEST_B3", maestro, lista, datos_ml, datos_tn, datos_ds)

    # Verificar Caso A (2 grupos: SKU_CREA tiene WC=11616 -> Grupo 1 gana PISO_WC=11616;
    #   Grupo 2: Objetivo ML = 11616 * 1.10 = 12777.6 == Vigente ML 12777.6 -> ML final 12778)
    r_crea = out.comparativa_por_sku["SKU_CREA"]
    assert r_crea.vigente_ml_base == Decimal("11616"), f"Base ML esperada 11616, fue {r_crea.vigente_ml_base}"
    assert r_crea.precio_web_base_final == Decimal("11616")
    assert r_crea.origen_ganador == "PISO_WC"
    assert r_crea.final_ds == Decimal("11616")
    assert r_crea.final_tn == Decimal("11616")
    assert r_crea.objetivo_ml == Decimal("12777.60")
    assert r_crea.origen_ml == "TN_WC_MAS_RECARGO"
    assert r_crea.final_ml == Decimal("12778")  # 11616 * 1.10 = 12777.6 -> 12778
    # Escalones ML: t1 = 11616 (BASE_WEB), t2 conserva 0.90 de t1 = 10454
    d_ml_crea = next(d for d in out.detalle_ml if d.item_id == "MLA_CREA")
    assert d_ml_crea.mayorista1_nuevo == Decimal("11616")
    assert d_ml_crea.escalones_nuevos[2] == Decimal("10454")
    assert d_ml_crea.escalones_nuevos[2] < d_ml_crea.escalones_nuevos[1] < d_ml_crea.precio_nuevo

    # Verificar caso ML vigente mayor a TN/WC + 10%:
    #   TN/WC queda en 1210 (no se arrastra), ML baja a 1331 (TN/WC + 10%) y dispara alerta ALTA ML_BAJA_VS_VIGENTE.
    lista_ais = ResultadoListaNueva(
        ruta_origen=Path("virtual_ais.xlsx"),
        items=[ItemListaNueva("SKU_ML_CARO", "Prod ML Bloqueado", Decimal("1000"), False, None, "MARCA_DEMO", 2)],
    )
    lista_ais.items_por_sku = {"SKU_ML_CARO": lista_ais.items[0]}
    ml_ais = DatosML(
        ruta_origen=Path("ml_ais.xlsx"), hoja="Publicaciones", col_price=8, col_sku=5, col_item_id=2, tier_cols=[],
        filas=[
            FilaML(
                row_idx=7, family_id="1", item_id="MLA_BLOQ", variation_id="",
                sku_original="SKU_ML_CARO", sku="SKU_ML_CARO", titulo="Prod Bloqueado", variantes="",
                precio_vigente=Decimal("5000"), precio_promo_raw="-", moneda="$",
                escalones=[], es_combo_sin_sku=False,
            )
        ],
    )
    out_ais = ejecutar_nivelacion("TEST_AIS", maestro, lista_ais, ml_ais, None, None)
    r_ais = out_ais.comparativa_por_sku["SKU_ML_CARO"]
    assert r_ais.precio_web_base_final == Decimal("1210.00"), "ML NO debe arrastrar a TN/WC"
    assert r_ais.origen_ganador == "LISTA_NUEVA"
    assert r_ais.final_tn == Decimal("1210")
    assert r_ais.final_ds == Decimal("1210")
    assert r_ais.objetivo_ml == Decimal("1331.000")
    assert r_ais.origen_ml == "BAJA_ML_VS_VIGENTE"
    assert r_ais.final_ml == Decimal("1331")
    assert any(a.tipo == "ML_BAJA_VS_VIGENTE" and a.severidad == "ALTA" for a in out_ais.alertas)

    # Verificar Caso B (Lista Nueva gana + Bulto TN x12 -10% + Promo intacta)
    r_pote = out.comparativa_por_sku["SKU_POTE"]
    assert r_pote.precio_lista_civa == Decimal("6050.00")
    assert r_pote.origen_ganador == "LISTA_NUEVA"
    assert r_pote.spread_pesos == D0
    assert r_pote.spread_pct == D0
    assert r_pote.final_tn == Decimal("6050")
    assert r_pote.final_bulto_tn == Decimal("65340")  # 6050 * 12 * 0.90
    assert r_pote.final_ml == Decimal("6655")  # 6050 * 1.10
    d_tn_bulto = next(d for d in out.detalle_tn if d.row_idx == 1)
    assert d_tn_bulto.precio_nuevo == Decimal("65340")
    d_tn_promo = next(d for d in out.detalle_tn if d.row_idx == 4)
    assert d_tn_promo.estado == "INTACTO_PROMO_MANUAL"
    assert d_tn_promo.modificar_en_archivo is False
    d_tn_combo = next(d for d in out.detalle_tn if d.row_idx == 3)
    assert d_tn_combo.estado == "INTACTO_COMBO_SIN_SKU"
    assert d_tn_combo.modificar_en_archivo is False

    # Verificar Caso C (Spread sobre umbral y alertas)
    r_alto = out.comparativa_por_sku["SKU_ALTO"]
    assert r_alto.origen_ganador == "PISO_TN"
    assert r_alto.supera_umbral_spread is True

    # Verificar métricas globales en Decimal
    assert out.metricas.total_skus == 3
    assert out.metricas.skus_gana_lista == 1
    assert out.metricas.skus_piso_web == 2
    assert out.metricas.skus_sobre_umbral == 1
    assert out.metricas.sku_spread_maximo == "SKU_ALTO"
    assert isinstance(out.metricas.spread_pct_promedio, Decimal)
    assert isinstance(out.metricas.spread_pct_mediano, Decimal)
    assert sum(t.cantidad for t in out.metricas.distribucion_spread) == 3

    # Verificar que combo ML quedó intacto y generó alerta
    d_ml_combo = next(d for d in out.detalle_ml if d.item_id == "MLA_COMBO")
    assert d_ml_combo.estado == "INTACTO_COMBO_SIN_SKU"
    assert d_ml_combo.modificar_en_archivo is False
    assert any(a.tipo == "COMBO_SIN_SKU" and a.tienda == "ML" for a in out.alertas)
    assert any(a.tipo == "PROMO_MANUAL_TN" for a in out.alertas)
    assert any(a.tipo == "SPREAD_SUPERIOR_UMBRAL" and a.sku == "SKU_ALTO" for a in out.alertas)

    print(
        f"[OK] Nivelación unificada exacta -> SKUs={out.metricas.total_skus}, "
        f"Lista={out.metricas.skus_gana_lista}, PisoWeb={out.metricas.skus_piso_web}, "
        f"SpreadProm={(out.metricas.spread_pct_promedio * D100).quantize(Decimal('0.01'))}%, "
        f"Alertas={len(out.alertas)}"
    )
    print("=== B3 VALIDACION DETERMINISTA EXITOSA ===")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Motor de Nivelación Unificada de Precios Web (lp_proc_nivelacion)."
    )
    parser.add_argument("--test", action="store_true", help="Ejecuta suite determinista de B3.")
    args = parser.parse_args()
    if args.test:
        return _ejecutar_tests()
    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
