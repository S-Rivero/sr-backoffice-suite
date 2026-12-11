"""
Gestión del Maestro Configurable (Maestro_Equivalencias_Web.xlsx),
Plantilla de Lista Nueva (_Plantilla_Lista_Nueva.xlsx) y utilidades Decimal/resilientes
para el módulo de Actualización de Listas de Precios Web (lp_).
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from sr_backoffice.core.config_negocio import get_tiendas  # noqa: E402
from sr_backoffice.core.paths import get_path, recargar_paths  # noqa: E402
from sr_backoffice.core.excel_writer import (  # noqa: E402
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    BORDER_THIN_BOTTOM,
    COLOR_LIGHT_BLUE,
    COLOR_LIGHT_GRAY,
    COLOR_NAVY,
    FILL_HEADER,
    FILL_SUBHEADER,
    FONT_BOLD,
    FONT_HEADER,
    FONT_NORMAL,
    aplicar_estilo_cabecera,
    autoajustar_columnas,
)

# -------------------------------------------------------------------------
# RUTAS DINÁMICAS DEL MÓDULO (vía core.paths -> modulos.json)
# -------------------------------------------------------------------------

SLUG_MODULO = "nivelacion_precios"
_RE_LOTE_VALIDO = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,79}$")


def dir_maestro() -> Path:
    return get_path(SLUG_MODULO, "3_Maestro")


def dir_lotes() -> Path:
    return get_path(SLUG_MODULO, "1_Entrada_Lotes")


def dir_resultados() -> Path:
    return get_path(SLUG_MODULO, "2_Resultados")


def dir_cache() -> Path:
    return get_path(SLUG_MODULO, "_cache")


def path_maestro() -> Path:
    return dir_maestro() / "Maestro_Equivalencias_Web.xlsx"


def path_plantilla_lista() -> Path:
    return dir_maestro() / "_Plantilla_Lista_Nueva.xlsx"


def validar_nombre_lote(nombre: str) -> str:
    """Normaliza y valida el identificador de un lote (sin barras ni caracteres inválidos)."""
    limpio = (nombre or "").strip()
    if not limpio:
        raise ValueError("El nombre del lote no puede estar vacío.")
    if limpio.startswith("_") or limpio.startswith("."):
        raise ValueError(
            f"Nombre de lote inválido '{limpio}': no puede comenzar con '_' ni '.'."
        )
    if not _RE_LOTE_VALIDO.match(limpio):
        raise ValueError(
            f"Nombre de lote inválido '{limpio}': use solo letras, números, '-', '_' o '.'."
        )
    return limpio


def asegurar_directorios() -> List[Path]:
    """Crea físicamente los directorios base del módulo nivelacion_precios."""
    directorios = [dir_maestro(), dir_lotes(), dir_resultados(), dir_cache()]
    for d in directorios:
        d.mkdir(parents=True, exist_ok=True)
    return directorios


def obtener_rutas_lote(nombre: str) -> Dict[str, Path]:
    """
    Devuelve todas las rutas planas (1_Entrada_Lotes, _cache, 2_Resultados y outputs)
    correspondientes a un identificador de lote dado, usando códigos de tienda
    declarados en `config_negocio.get_tiendas()`.
    """
    lote = validar_nombre_lote(nombre)
    dir_ent = dir_lotes() / lote
    dir_int = dir_cache() / lote
    dir_res = dir_resultados() / lote

    cod_ml = obtener_codigo_por_plataforma("mercadolibre", default="ML")
    cod_tn = obtener_codigo_por_plataforma("tiendanube", default="TN")
    cod_wc = obtener_codigo_por_plataforma("woocommerce", default="WC")

    ruta_imp_ml = dir_res / f"Importar_{cod_ml}_{lote}.xlsx"
    ruta_imp_tn = dir_res / f"Importar_{cod_tn}_{lote}.csv"
    ruta_imp_wc = dir_res / f"Importar_{cod_wc}_{lote}.csv"

    rutas: Dict[str, Path] = {
        "lote": Path(lote),
        "entrada": dir_ent,
        "intermedio": dir_int,
        "resultados": dir_res,
        "snapshot": dir_int / "snapshot_normalizado.json",
        "comparativa": dir_res / f"Comparativa_Spread_Web_{lote}.xlsx",
        "tabla_conciliadora": dir_res / f"Tabla_Conciliadora_{lote}.xlsx",
        "lista_web_sin_iva": dir_res / f"Lista_Web_Sin_IVA_{lote}.xlsx",
        "ajustes_manuales": dir_res / f"Ajustes_Manuales_{lote}.xlsx",
        "import_ml": ruta_imp_ml,
        "import_tn": ruta_imp_tn,
        "import_wc": ruta_imp_wc,
        f"import_{cod_ml.lower()}": ruta_imp_ml,
        f"import_{cod_tn.lower()}": ruta_imp_tn,
        f"import_{cod_wc.lower()}": ruta_imp_wc,
    }
    return rutas


def crear_lote(nombre: str) -> Dict[str, Path]:
    """Crea las carpetas físicas planas de un lote en lotes/, _cache/ y resultados/."""
    asegurar_directorios()
    rutas = obtener_rutas_lote(nombre)
    rutas["entrada"].mkdir(parents=True, exist_ok=True)
    rutas["intermedio"].mkdir(parents=True, exist_ok=True)
    rutas["resultados"].mkdir(parents=True, exist_ok=True)
    return rutas


def listar_lotes() -> List[str]:
    """Lista los lotes disponibles en lotes/ excluyendo carpetas ocultas o de sistema."""
    raiz = dir_lotes()
    if not raiz.exists():
        return []
    return sorted(
        item.name
        for item in raiz.iterdir()
        if item.is_dir() and not item.name.startswith(("_", "."))
    )


def obtener_ultimo_lote() -> Optional[str]:
    """Resuelve el último lote disponible por fecha de modificación más reciente."""
    lotes = listar_lotes()
    if not lotes:
        return None
    raiz = dir_lotes()
    lotes_ordenados = sorted(
        lotes,
        key=lambda n: ((raiz / n).stat().st_mtime, n),
        reverse=True,
    )
    return lotes_ordenados[0]

# -------------------------------------------------------------------------
# CONSTANTES DE DOMINIO Y VALORES VÁLIDOS
# -------------------------------------------------------------------------

REGLAS_REDONDEO_VALIDAS = {"ENTERO", "DECIMALES_2", "MULT_10", "MULT_100"}
REGLAS_REDONDEO_TIENDA_VALIDAS = REGLAS_REDONDEO_VALIDAS | {"DEFAULT"}
REGLAS_ML_MAYORISTA_VALIDAS = {"BASE_WEB", "PROPORCIONAL", "INTACTO", "N/A"}
MODOS_MANEJO_VALIDOS = {"INTACTO_CON_ALERTA", "INTACTO_SILENCIOSO"}
PLATAFORMAS_WEB_SOPORTADAS = ("mercadolibre", "tiendanube", "woocommerce")

_TIENDAS_WEB_FALLBACK: List[Dict[str, Any]] = [
    {
        "codigo": "ML",
        "nombre": "Mercado Libre",
        "plataforma": "mercadolibre",
        "orden": 1,
        "habilitada": True,
        "precios_web": {"habilitado": True, "recargo_pct": 10.0, "regla_redondeo": "DEFAULT"},
    },
    {
        "codigo": "TN",
        "nombre": "Tienda Nube",
        "plataforma": "tiendanube",
        "orden": 2,
        "habilitada": True,
        "precios_web": {"habilitado": True, "recargo_pct": 0.0, "regla_redondeo": "DEFAULT"},
    },
    {
        "codigo": "WC",
        "nombre": "Tienda Web Demo",
        "plataforma": "woocommerce",
        "orden": 3,
        "habilitada": True,
        "precios_web": {"habilitado": True, "recargo_pct": 0.0, "regla_redondeo": "DEFAULT"},
    },
]


def obtener_tiendas_web_config() -> List[Dict[str, Any]]:
    """
    Retorna las tiendas web habilitadas para nivelación desde `core/config_negocio.get_tiendas()`
    filtrando aquellas con `precios_web.habilitado == True`.
    """
    try:
        tiendas = get_tiendas(solo_habilitadas=True)
    except Exception:
        tiendas = []

    habilitadas: List[Dict[str, Any]] = []
    for t in tiendas:
        pw = t.get("precios_web") or {}
        if not bool(pw.get("habilitado", False)):
            continue
        plat = str(t.get("plataforma", "")).strip().lower()
        cod = str(t.get("codigo", "")).strip().upper()
        if not cod or plat not in PLATAFORMAS_WEB_SOPORTADAS:
            continue
        habilitadas.append(t)

    return habilitadas if habilitadas else list(_TIENDAS_WEB_FALLBACK)


def obtener_codigo_por_plataforma(plataforma: str, default: str = "") -> str:
    """Devuelve el código de tienda configurado para una `plataforma` dada."""
    plat_obj = (plataforma or "").strip().lower()
    for t in obtener_tiendas_web_config():
        if str(t.get("plataforma", "")).strip().lower() == plat_obj:
            return str(t.get("codigo", "")).strip().upper()
    return default


def obtener_tiendas_default() -> List[Dict[str, Any]]:
    """Construye dinámicamente las filas default de `Config_Tiendas` desde `negocio*.json`."""
    filas: List[Dict[str, Any]] = []
    for t in obtener_tiendas_web_config():
        cod = str(t.get("codigo", "")).strip().upper()
        nombre = str(t.get("nombre", cod)).strip() or cod
        plat = str(t.get("plataforma", "")).strip().lower()
        pw = t.get("precios_web") or {}

        raw_rec = pw.get("recargo_pct", 0.0)
        rec_dec = parsear_decimal_seguro(raw_rec)
        if rec_dec is None:
            rec_dec = Decimal("0.00")
        else:
            rec_dec = (rec_dec / Decimal("100")).quantize(Decimal("0.0001"))

        red_raw = str(pw.get("regla_redondeo", "DEFAULT")).strip().upper() or "DEFAULT"
        redondeo = red_raw if red_raw in REGLAS_REDONDEO_TIENDA_VALIDAS else "DEFAULT"

        aplica_bulto = "SI" if plat == "tiendanube" else "NO"
        ml_regla = "BASE_WEB" if plat == "mercadolibre" else "N/A"

        if plat == "mercadolibre":
            notas = f"{nombre}: recargo +{rec_dec * Decimal('100'):.0f}% sobre base web; mayorista 1 nivelado a base web."
        elif plat == "tiendanube":
            notas = f"{nombre}: precio base + variantes de bulto (cantidad * 0.90)."
        else:
            notas = f"{nombre} (WooCommerce): precio base sin recargo."

        filas.append(
            {
                "Tienda": cod,
                "Nombre": nombre,
                "Plataforma": plat,
                "Activa": "SI",
                "Recargo_Pct": rec_dec,
                "Aplica_Bulto": aplica_bulto,
                "Descuento_Bulto_Pct": Decimal("0.10"),
                "Redondeo": redondeo,
                "ML_Mayorista_Regla": ml_regla,
                "Notas": notas,
            }
        )
    return filas


PARAMETROS_DEFAULT: List[Tuple[str, Any, str]] = [
    (
        "IVA_DEFAULT",
        Decimal("0.21"),
        "Alícuota de IVA por defecto (0.21 = 21%) aplicada cuando Incluye_IVA=NO.",
    ),
    (
        "DESCUENTO_BULTO_DEFAULT",
        Decimal("0.10"),
        "Descuento por defecto sobre precio por bulto (0.10 = 10% OFF -> * 0.90).",
    ),
    (
        "REDONDEO_DEFAULT",
        "ENTERO",
        "Regla global de redondeo: ENTERO | DECIMALES_2 | MULT_10 | MULT_100.",
    ),
    (
        "MANEJO_COMBOS_SIN_SKU",
        "INTACTO_CON_ALERTA",
        "Cómo tratar combos o filas sin SKU: INTACTO_CON_ALERTA | INTACTO_SILENCIOSO.",
    ),
    (
        "MANEJO_PROMO_TN",
        "INTACTO_CON_ALERTA",
        "Cómo tratar filas de Tienda Nube con Precio promocional vigente: INTACTO_CON_ALERTA | INTACTO_SILENCIOSO.",
    ),
    (
        "UMBRAL_ALERTA_SPREAD_PCT",
        Decimal("0.15"),
        "Umbral de alerta en Comparativa si |Spread %| >= valor (0.15 = 15%).",
    ),
    (
        "FILTRAR_SOLO_UNIVERSO_WEB",
        "SI",
        "SI = evalúa solo SKUs existentes en al menos una tienda web habilitada y excluye productos no-web de la Lista Nueva.",
    ),
]

COLUMNAS_EQUIVALENCIAS = [
    "SKU",
    "Marca",
    "Producto_Ref",
    "ID_TN",
    "Variante_Bulto_TN",
    "Cant_Bulto",
    "MLA_ID",
    "ID_WC",
    "Activo",
    "Notas",
]

COLUMNAS_CONFIG_TIENDAS = [
    "Tienda",
    "Activa",
    "Recargo_Pct",
    "Aplica_Bulto",
    "Descuento_Bulto_Pct",
    "Redondeo",
    "ML_Mayorista_Regla",
    "Notas",
]

COLUMNAS_LISTA_NUEVA = [
    "SKU",
    "Producto",
    "Precio_Neto",
    "Incluye_IVA",
    "Cant_Bulto",
]

COLUMNAS_RECETAS_COMBOS = [
    "Combo_ID",
    "Tienda",
    "Identificador_Tienda",
    "Nombre_Promo",
    "Base_Precio",
    "SKU_Componente",
    "Cantidad",
    "Desc_Producto_Pct",
    "Regla_Descuento_Total",
    "Activo",
    "Notas",
]


# -------------------------------------------------------------------------
# UTILIDADES TRANSVERSALES (DECIMAL, SKU, RESILIENCIA WINDOWS)
# -------------------------------------------------------------------------


def normalizar_sku(valor: Any) -> str:
    """Normaliza un SKU a texto limpio en mayúsculas (evitando sufijo '.0' de Excel)."""
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return ""
    if isinstance(valor, int):
        return str(valor).strip().upper()
    if isinstance(valor, float):
        if valor.is_integer():
            return str(int(valor)).strip().upper()
        return str(valor).strip().upper()
    txt = str(valor).strip()
    if txt.endswith(".0") and txt[:-2].isdigit():
        txt = txt[:-2]
    return txt.upper()


def normalizar_texto(valor: Any) -> str:
    """Devuelve texto limpio sin espacios sobrantes."""
    if valor is None:
        return ""
    return str(valor).strip()


def parsear_booleano_si_no(valor: Any, default: bool = False) -> bool:
    """Interpreta SI/NO, TRUE/FALSE, 1/0 en forma tolerante."""
    if valor is None:
        return default
    if isinstance(valor, bool):
        return valor
    txt = str(valor).strip().upper()
    if not txt:
        return default
    if txt in {"SI", "SÍ", "S", "YES", "Y", "TRUE", "1", "ACTIVO", "ON"}:
        return True
    if txt in {"NO", "N", "FALSE", "0", "INACTIVO", "OFF"}:
        return False
    return default


def parsear_entero_positivo(valor: Any) -> Optional[int]:
    """Convierte a int positivo (> 0) o devuelve None si está vacío/no válido."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, int):
        return valor if valor > 0 else None
    if isinstance(valor, Decimal):
        try:
            n = int(valor)
            return n if n > 0 and Decimal(n) == valor else None
        except (ValueError, InvalidOperation):
            return None
    txt = str(valor).strip()
    if not txt:
        return None
    m = re.fullmatch(r"(\d+)(?:[.,]0+)?", txt)
    if m:
        n = int(m.group(1))
        return n if n > 0 else None
    return None


def parsear_decimal_seguro(
    valor: Any,
    permitir_porcentaje: bool = False,
    preferir_decimal_coma: bool = False,
) -> Optional[Decimal]:
    """
    Convierte valores heterogéneos (Decimal, int, float de celda Excel o str
    en formato US '5,669.00' / AR '5.669,00' / moneda '$ 1.234,50') a Decimal exacto.
    Devuelve None ante valores vacíos o marcadores como '-'.
    """
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, Decimal):
        if valor.is_nan() or valor.is_infinite():
            return None
        return valor
    if isinstance(valor, int):
        return Decimal(valor)
    if isinstance(valor, float):
        if valor != valor or valor in (float("inf"), float("-inf")):
            return None
        # Usar repr/format a 10 decimales significativos para neutralizar ruido binario
        # de floats provenientes de Excel (ej. 3313.2000000000003 -> 3313.2)
        d = Decimal(f"{valor:.10f}").normalize()
        if d == d.to_integral():
            return d.quantize(Decimal("1"))
        return d

    txt = str(valor).strip()
    if not txt or txt in {"-", "—", "N/A", "NA", "NONE", "NULL", "NAN"}:
        return None

    es_pct = False
    if permitir_porcentaje and txt.endswith("%"):
        es_pct = True
        txt = txt[:-1].strip()

    # Limpiar símbolos de moneda y espacios
    txt = txt.replace("ARS", "").replace("USD", "").replace("$", "")
    txt = txt.replace("\u00a0", "").replace(" ", "").strip()
    if not txt or txt == "-":
        return None

    # Detectar formato de separadores
    tiene_coma = "," in txt
    tiene_punto = "." in txt

    if tiene_coma and tiene_punto:
        if txt.rfind(",") > txt.rfind("."):
            # Formato argentino: 12.345,67
            txt = txt.replace(".", "").replace(",", ".")
        else:
            # Formato inglés / Tienda Nube: 12,345.67
            txt = txt.replace(",", "")
    elif tiene_coma:
        partes = txt.split(",")
        if len(partes) > 2:
            # Múltiples comas -> separador de miles (1,234,567)
            txt = txt.replace(",", "")
        else:
            entero, dec = partes[0], partes[1]
            if entero in {"0", "-0", "+0"} or len(dec) != 3 or preferir_decimal_coma:
                txt = txt.replace(",", ".")
            else:
                txt = txt.replace(",", "")
    elif tiene_punto:
        partes = txt.split(".")
        if len(partes) > 2:
            # Múltiples puntos -> separador de miles (1.234.567)
            txt = txt.replace(".", "")

    try:
        resultado = Decimal(txt)
    except InvalidOperation:
        return None

    if resultado.is_nan() or resultado.is_infinite():
        return None

    if es_pct:
        resultado = resultado / Decimal("100")
    return resultado


def decimal_a_celda_excel(valor: Optional[Decimal]) -> Optional[float | int]:
    """
    Convierte un Decimal exacto a int o float exclusivamente en la frontera de escritura
    de openpyxl (Capa 1: toda la aritmética se mantiene en Decimal).
    """
    if valor is None:
        return None
    if valor == valor.to_integral_value():
        return int(valor)
    return float(valor)


def guardar_workbook_resiliente(wb: openpyxl.Workbook, ruta_destino: Path) -> Path:
    """
    Guarda un Workbook de openpyxl protegiendo contra PermissionError (archivo abierto
    en Excel en Windows). Si falla por bloqueo, guarda con sufijo _YYYYMMDD_HHMMSS
    e imprime aviso claro por consola.
    """
    ruta_destino = Path(ruta_destino)
    ruta_destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(ruta_destino)
        return ruta_destino
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_alt = ruta_destino.with_name(
            f"{ruta_destino.stem}_{ts}{ruta_destino.suffix}"
        )
        print(
            f"[AVISO PermissionError] El archivo '{ruta_destino.name}' está abierto o bloqueado. "
            f"Guardando copia alternativa en: {ruta_alt}"
        )
        wb.save(ruta_alt)
        return ruta_alt


def guardar_bytes_resiliente(contenido: bytes, ruta_destino: Path) -> Path:
    """
    Guarda contenido binario (ej. CSV con encoding específico) protegiendo contra
    PermissionError en Windows con fallback a sufijo _YYYYMMDD_HHMMSS.
    """
    ruta_destino = Path(ruta_destino)
    ruta_destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        ruta_destino.write_bytes(contenido)
        return ruta_destino
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_alt = ruta_destino.with_name(
            f"{ruta_destino.stem}_{ts}{ruta_destino.suffix}"
        )
        print(
            f"[AVISO PermissionError] El archivo '{ruta_destino.name}' está abierto o bloqueado. "
            f"Guardando copia alternativa en: {ruta_alt}"
        )
        ruta_alt.write_bytes(contenido)
        return ruta_alt


# -------------------------------------------------------------------------
# MODELOS DE CONFIGURACIÓN TIPADOS (100% DECIMAL)
# -------------------------------------------------------------------------


@dataclass
class ParametrosGlobales:
    iva_default: Decimal = Decimal("0.21")
    descuento_bulto_default: Decimal = Decimal("0.10")
    redondeo_default: str = "ENTERO"
    manejo_combos_sin_sku: str = "INTACTO_CON_ALERTA"
    manejo_promo_tn: str = "INTACTO_CON_ALERTA"
    umbral_alerta_spread_pct: Decimal = Decimal("0.15")
    filtrar_solo_universo_web: bool = True


@dataclass
class ConfigTienda:
    tienda: str
    nombre: str = ""
    plataforma: str = ""  # mercadolibre | tiendanube | woocommerce
    activa: bool = True
    recargo_pct: Decimal = Decimal("0.00")
    aplica_bulto: bool = False
    descuento_bulto_pct: Optional[Decimal] = None
    redondeo: str = "DEFAULT"
    ml_mayorista_regla: str = "N/A"
    notas: str = ""


@dataclass
class EquivalenciaProducto:
    sku: str
    marca: str = ""
    producto_ref: str = ""
    id_tn: str = ""
    variante_bulto_tn: str = ""
    cant_bulto: Optional[int] = None
    mla_id: str = ""
    id_ds: str = ""
    activo: bool = True
    notas: str = ""


@dataclass
class ComponenteCombo:
    sku: str
    cantidad: int
    desc_producto_pct: Decimal = Decimal("0")


@dataclass
class RecetaCombo:
    combo_id: str
    tienda: str  # código de tienda configurado (ej. ML | TN | WC | DS)
    identificador_tienda: str
    nombre_promo: str
    base_precio: str = "WEB_BASE"  # WEB_BASE (o TN_DS legacy) | ML
    componentes: List[ComponenteCombo] = field(default_factory=list)
    desc_total_pct: Decimal = Decimal("0")
    mas_barato_gratis: bool = False
    activo: bool = True
    notas: str = ""


@dataclass
class MaestroConfig:
    ruta_origen: Path
    parametros: ParametrosGlobales = field(default_factory=ParametrosGlobales)
    tiendas: Dict[str, ConfigTienda] = field(default_factory=dict)
    orden_tiendas: List[str] = field(default_factory=list)
    equivalencias: List[EquivalenciaProducto] = field(default_factory=list)
    equivalencias_por_sku: Dict[str, EquivalenciaProducto] = field(default_factory=dict)
    equivalencias_por_id_tn: Dict[str, EquivalenciaProducto] = field(
        default_factory=dict
    )
    equivalencias_por_mla: Dict[str, EquivalenciaProducto] = field(default_factory=dict)
    equivalencias_por_id_ds: Dict[str, EquivalenciaProducto] = field(
        default_factory=dict
    )
    recetas_combos: List[RecetaCombo] = field(default_factory=list)
    recetas_por_id: Dict[Tuple[str, str], RecetaCombo] = field(default_factory=dict)
    recetas_por_nombre: Dict[Tuple[str, str], RecetaCombo] = field(default_factory=dict)

    def buscar_receta_combo(
        self, tienda: str, identificador: str, nombre: str = ""
    ) -> Optional[RecetaCombo]:
        t = tienda.strip().upper()
        if identificador:
            rec = self.recetas_por_id.get((t, identificador.strip().lower()))
            if rec:
                return rec
        if nombre:
            rec = self.recetas_por_nombre.get((t, " ".join(nombre.strip().lower().split())))
            if rec:
                return rec
        return None

    def obtener_tienda(self, codigo: str) -> ConfigTienda:
        cod = codigo.strip().upper()
        if cod in self.tiendas:
            return self.tiendas[cod]
        return ConfigTienda(tienda=cod, nombre=cod)

    def obtener_tienda_por_plataforma(self, plataforma: str) -> ConfigTienda:
        """Resuelve la tienda configurada para `plataforma` priorizando el orden de `negocio*.json`."""
        plat = (plataforma or "").strip().lower()
        for cod in self.orden_tiendas:
            cfg = self.tiendas.get(cod)
            if cfg and (cfg.plataforma or "").strip().lower() == plat:
                return cfg
        for cfg in self.tiendas.values():
            if (cfg.plataforma or "").strip().lower() == plat:
                return cfg
        fallback_map = {
            "mercadolibre": ("ML", "Mercado Libre"),
            "tiendanube": ("TN", "Tienda Nube"),
            "woocommerce": ("WC", "WooCommerce"),
        }
        cod_def, nom_def = fallback_map.get(plat, (plat.upper() or "WEB", plat or "Web"))
        if cod_def in self.tiendas:
            return self.tiendas[cod_def]
        return ConfigTienda(tienda=cod_def, nombre=nom_def, plataforma=plat)

    def codigo_plataforma(self, plataforma: str) -> str:
        return self.obtener_tienda_por_plataforma(plataforma).tienda

    def resolver_redondeo(self, codigo_tienda: str) -> str:
        cfg = self.obtener_tienda(codigo_tienda)
        regla = (cfg.redondeo or "DEFAULT").strip().upper()
        if regla == "DEFAULT" or regla not in REGLAS_REDONDEO_VALIDAS:
            return self.parametros.redondeo_default
        return regla

    def resolver_redondeo_plataforma(self, plataforma: str) -> str:
        cfg = self.obtener_tienda_por_plataforma(plataforma)
        regla = (cfg.redondeo or "DEFAULT").strip().upper()
        if regla == "DEFAULT" or regla not in REGLAS_REDONDEO_VALIDAS:
            return self.parametros.redondeo_default
        return regla

    def resolver_descuento_bulto(self, codigo_tienda: str) -> Decimal:
        cfg = self.obtener_tienda(codigo_tienda)
        if cfg.descuento_bulto_pct is not None:
            return cfg.descuento_bulto_pct
        return self.parametros.descuento_bulto_default

    def resolver_descuento_bulto_plataforma(self, plataforma: str) -> Decimal:
        cfg = self.obtener_tienda_por_plataforma(plataforma)
        if cfg.descuento_bulto_pct is not None:
            return cfg.descuento_bulto_pct
        return self.parametros.descuento_bulto_default


# -------------------------------------------------------------------------
# EXTRACCIÓN DE SEMILLA OPCIONAL DESDE L75W.xlsx
# -------------------------------------------------------------------------


def _extraer_semilla_l75w(ruta_semilla: Optional[Path] = None) -> List[Dict[str, Any]]:
    """
    Lee opcionalmente la hoja 'Resumen' de un archivo semilla externo para precargar
    equivalencias curadas (SKU, Marca, Producto_Ref, ID_TN, ID_DS). Si no se pasa o
    no existe, retorna [].
    """
    if not ruta_semilla:
        return []
    ruta = Path(ruta_semilla)
    if not ruta.exists():
        return []

    registros: List[Dict[str, Any]] = []
    vistos: set[str] = set()
    wb = None
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
        if "Resumen" not in wb.sheetnames:
            return []
        ws = wb["Resumen"]
        filas = ws.iter_rows(values_only=True)
        encabezados_raw = next(filas, None)
        if not encabezados_raw:
            return []

        idx_map: Dict[str, int] = {}
        for i, h in enumerate(encabezados_raw):
            if h is not None:
                idx_map[str(h).strip().upper()] = i

        idx_marca = idx_map.get("MARCA", 0)
        idx_id_wc = idx_map.get("ID_WC", idx_map.get("ID_DS", 1))
        idx_id_tn = idx_map.get("ID_TN", 2)
        idx_sku = idx_map.get("SKU", idx_map.get("CODIGO_ERP", idx_map.get("CODIGO", 3)))
        idx_nombre = idx_map.get("PRODUCTO", idx_map.get("NOMBRE_ERP", idx_map.get("NOMBRE", 4)))

        for row in filas:
            if not row or len(row) <= idx_sku:
                continue
            sku = normalizar_sku(row[idx_sku])
            if not sku or sku in vistos:
                continue
            vistos.add(sku)
            marca = normalizar_texto(row[idx_marca]) if len(row) > idx_marca else ""
            id_wc = normalizar_texto(row[idx_id_wc]) if len(row) > idx_id_wc else ""
            if id_wc.endswith(".0") and id_wc[:-2].isdigit():
                id_wc = id_wc[:-2]
            id_tn = normalizar_texto(row[idx_id_tn]) if len(row) > idx_id_tn else ""
            nombre = normalizar_texto(row[idx_nombre]) if len(row) > idx_nombre else ""
            registros.append(
                {
                    "SKU": sku,
                    "Marca": marca,
                    "Producto_Ref": nombre,
                    "ID_TN": id_tn,
                    "Variante_Bulto_TN": "",
                    "Cant_Bulto": None,
                    "MLA_ID": "",
                    "ID_WC": id_wc,
                    "Activo": "SI",
                    "Notas": "Semilla externa",
                }
            )
    except Exception as exc:
        print(f"[AVISO] No se pudo leer semilla opcional '{ruta.name}': {exc}")
        return []
    finally:
        if wb is not None:
            wb.close()

    return registros


# -------------------------------------------------------------------------
# GENERACIÓN DE MAESTRO Y PLANTILLA CON ESTILOS CORPORATIVOS
# -------------------------------------------------------------------------


def _estilizar_tabla_maestro(ws, num_cols: int, filas_datos: int) -> None:
    """Aplica estilos corporativos uniformes a una solapa de configuración."""
    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_zebra = PatternFill(
        start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid"
    )

    for r in range(2, filas_datos + 2):
        ws.row_dimensions[r].height = 20
        for c in range(1, num_cols + 1):
            cell = ws.cell(row=r, column=c)
            if not cell.font or cell.font.name != "Calibri":
                cell.font = FONT_NORMAL
            cell.border = borde
            if r % 2 == 1:
                cell.fill = fill_zebra

    autoajustar_columnas(ws, min_width=13, max_width=55)


def generar_maestro_equivalencias(
    ruta_destino: Optional[Path] = None,
    sobrescribir: bool = False,
    usar_semilla_l75w: bool = True,
    ruta_semilla: Optional[Path] = None,
) -> Path:
    """
    Crea Maestro_Equivalencias_Web.xlsx con las 3 solapas oficiales:
    1) Parametros_Globales
    2) Config_Tiendas
    3) Equivalencias_Productos (precargada opcionalmente desde L75W.xlsx).
    Si ya existe y sobrescribir=False, la conserva intacta.
    """
    asegurar_directorios()
    destino = Path(ruta_destino) if ruta_destino else path_maestro()
    if destino.exists() and not sobrescribir:
        return destino

    wb = openpyxl.Workbook()

    # 1. Parametros_Globales
    ws_param = wb.active
    ws_param.title = "Parametros_Globales"
    ws_param.append(["Clave", "Valor", "Descripcion"])
    for clave, valor, desc in PARAMETROS_DEFAULT:
        val_excel = decimal_a_celda_excel(valor) if isinstance(valor, Decimal) else valor
        ws_param.append([clave, val_excel, desc])

    _estilizar_tabla_maestro(ws_param, 3, len(PARAMETROS_DEFAULT))
    for r in range(2, len(PARAMETROS_DEFAULT) + 2):
        ws_param.cell(r, 1).font = FONT_BOLD
        ws_param.cell(r, 1).alignment = ALIGN_LEFT
        c_val = ws_param.cell(r, 2)
        if isinstance(c_val.value, (int, float)):
            c_val.number_format = "0.00%"
            c_val.alignment = ALIGN_RIGHT
        else:
            c_val.alignment = ALIGN_CENTER
        ws_param.cell(r, 3).alignment = ALIGN_LEFT

    # 2. Config_Tiendas (data-driven desde core/config_negocio.py)
    tiendas_default = obtener_tiendas_default()
    ws_tiendas = wb.create_sheet("Config_Tiendas")
    ws_tiendas.append(COLUMNAS_CONFIG_TIENDAS)
    for t in tiendas_default:
        ws_tiendas.append(
            [
                t["Tienda"],
                t["Activa"],
                decimal_a_celda_excel(t["Recargo_Pct"]),
                t["Aplica_Bulto"],
                decimal_a_celda_excel(t["Descuento_Bulto_Pct"]),
                t["Redondeo"],
                t["ML_Mayorista_Regla"],
                t["Notas"],
            ]
        )

    _estilizar_tabla_maestro(ws_tiendas, len(COLUMNAS_CONFIG_TIENDAS), len(tiendas_default))
    for r in range(2, len(tiendas_default) + 2):
        ws_tiendas.cell(r, 1).font = FONT_BOLD
        ws_tiendas.cell(r, 1).alignment = ALIGN_CENTER
        ws_tiendas.cell(r, 2).alignment = ALIGN_CENTER
        ws_tiendas.cell(r, 3).number_format = "0.00%"
        ws_tiendas.cell(r, 3).alignment = ALIGN_RIGHT
        ws_tiendas.cell(r, 4).alignment = ALIGN_CENTER
        ws_tiendas.cell(r, 5).number_format = "0.00%"
        ws_tiendas.cell(r, 5).alignment = ALIGN_RIGHT
        ws_tiendas.cell(r, 6).alignment = ALIGN_CENTER
        ws_tiendas.cell(r, 7).alignment = ALIGN_CENTER
        ws_tiendas.cell(r, 8).alignment = ALIGN_LEFT

    dv_sino = DataValidation(type="list", formula1='"SI,NO"', allow_blank=False)
    dv_red = DataValidation(
        type="list",
        formula1='"DEFAULT,ENTERO,DECIMALES_2,MULT_10,MULT_100"',
        allow_blank=False,
    )
    dv_ml = DataValidation(
        type="list", formula1='"BASE_WEB,PROPORCIONAL,INTACTO,N/A"', allow_blank=False
    )
    ws_tiendas.add_data_validation(dv_sino)
    ws_tiendas.add_data_validation(dv_red)
    ws_tiendas.add_data_validation(dv_ml)
    dv_sino.add("B2:B20")
    dv_sino.add("D2:D20")
    dv_red.add("F2:F20")
    dv_ml.add("G2:G20")

    # 3. Equivalencias_Productos
    ws_eq = wb.create_sheet("Equivalencias_Productos")
    ws_eq.append(COLUMNAS_EQUIVALENCIAS)

    semilla = _extraer_semilla_l75w(ruta_semilla) if usar_semilla_l75w else []
    for reg in semilla:
        ws_eq.append([reg[col] for col in COLUMNAS_EQUIVALENCIAS])

    _estilizar_tabla_maestro(ws_eq, len(COLUMNAS_EQUIVALENCIAS), max(len(semilla), 1))
    for r in range(2, len(semilla) + 2):
        ws_eq.cell(r, 1).font = FONT_BOLD
        ws_eq.cell(r, 1).alignment = ALIGN_LEFT
        ws_eq.cell(r, 6).alignment = ALIGN_RIGHT
        ws_eq.cell(r, 6).number_format = "#,##0"
        ws_eq.cell(r, 9).alignment = ALIGN_CENTER
    ws_eq.auto_filter.ref = f"A1:J{max(len(semilla) + 1, 2)}"

    # 4. Recetas_Combos (vacía por defecto, lista para cargar o migrar recetas)
    _escribir_hoja_recetas_combos(wb, [])

    return guardar_workbook_resiliente(wb, destino)


def _escribir_hoja_recetas_combos(
    wb: openpyxl.Workbook, filas_recetas: List[List[Any]]
) -> None:
    """Crea o reemplaza la solapa 'Recetas_Combos' en el Workbook del Maestro."""
    if "Recetas_Combos" in wb.sheetnames:
        idx = wb.sheetnames.index("Recetas_Combos")
        del wb["Recetas_Combos"]
        ws_rec = wb.create_sheet("Recetas_Combos", index=idx)
    else:
        ws_rec = wb.create_sheet("Recetas_Combos")

    ws_rec.append(COLUMNAS_RECETAS_COMBOS)
    for fila in filas_recetas:
        ws_rec.append(fila)

    _estilizar_tabla_maestro(
        ws_rec, len(COLUMNAS_RECETAS_COMBOS), max(len(filas_recetas), 1)
    )
    for r in range(2, len(filas_recetas) + 2):
        ws_rec.cell(r, 1).font = FONT_BOLD
        ws_rec.cell(r, 1).alignment = ALIGN_CENTER
        ws_rec.cell(r, 2).alignment = ALIGN_CENTER
        ws_rec.cell(r, 5).alignment = ALIGN_CENTER
        ws_rec.cell(r, 6).font = FONT_BOLD
        ws_rec.cell(r, 7).alignment = ALIGN_RIGHT
        ws_rec.cell(r, 7).number_format = "#,##0"
        c_dp = ws_rec.cell(r, 8)
        if isinstance(c_dp.value, (int, float)):
            c_dp.number_format = "0.00%"
            c_dp.alignment = ALIGN_RIGHT
        c_dt = ws_rec.cell(r, 9)
        if isinstance(c_dt.value, (int, float)):
            c_dt.number_format = "0.00%"
            c_dt.alignment = ALIGN_RIGHT
        else:
            c_dt.alignment = ALIGN_CENTER
        ws_rec.cell(r, 10).alignment = ALIGN_CENTER

    codigos_dv = ",".join(
        str(t.get("codigo", "")).strip().upper()
        for t in obtener_tiendas_web_config()
        if str(t.get("codigo", "")).strip()
    ) or "ML,TN,WC"
    dv_t = DataValidation(type="list", formula1=f'"{codigos_dv}"', allow_blank=True)
    dv_b = DataValidation(type="list", formula1='"WEB_BASE,ML"', allow_blank=True)
    dv_a = DataValidation(type="list", formula1='"SI,NO"', allow_blank=True)
    ws_rec.add_data_validation(dv_t)
    ws_rec.add_data_validation(dv_b)
    ws_rec.add_data_validation(dv_a)
    dv_t.add("B2:B2000")
    dv_b.add("E2:E2000")
    dv_a.add("J2:J2000")
    ws_rec.auto_filter.ref = f"A1:K{max(len(filas_recetas) + 1, 2)}"


def actualizar_recetas_en_maestro(
    filas_recetas: List[List[Any]], ruta_maestro: Optional[Path] = None
) -> Path:
    """
    Agrega o actualiza exclusivamente la solapa 'Recetas_Combos' dentro de
    Maestro_Equivalencias_Web.xlsx preservando intactas las otras 3 solapas.
    """
    ruta = Path(ruta_maestro) if ruta_maestro else path_maestro()
    if not ruta.exists():
        generar_maestro_equivalencias(ruta_destino=ruta, sobrescribir=False)
    wb = openpyxl.load_workbook(ruta, data_only=False)
    try:
        _escribir_hoja_recetas_combos(wb, filas_recetas)
        return guardar_workbook_resiliente(wb, ruta)
    finally:
        wb.close()


def sincronizar_mla_en_maestro(
    ruta_ml: Path,
    ruta_maestro: Optional[Path] = None,
    agregar_skus_nuevos: bool = True,
) -> Dict[str, int]:
    """
    Lee el export de Mercado Libre (.xlsx) y vincula todos los pares SKU <-> MLA_ID
    en la solapa 'Equivalencias_Productos' de Maestro_Equivalencias_Web.xlsx
    (soportando múltiples MLA_ID separados por coma por cada SKU).
    Preserva intactas las otras solapas (Parametros_Globales, Config_Tiendas, Recetas_Combos).
    """
    ruta_ml = Path(ruta_ml)
    ruta_m = Path(ruta_maestro) if ruta_maestro else path_maestro()
    if not ruta_m.exists():
        generar_maestro_equivalencias(ruta_destino=ruta_m, sobrescribir=False)

    # 1. Leer pares SKU -> [MLA_IDs] y título desde ML (hoja Publicaciones desde fila 7)
    wb_ml = openpyxl.load_workbook(ruta_ml, data_only=True, read_only=True)
    mlas_por_sku: Dict[str, List[str]] = {}
    titulo_por_sku: Dict[str, str] = {}
    try:
        ws_ml = wb_ml["Publicaciones"]
        it = ws_ml.iter_rows(values_only=True)
        r1 = list(next(it, ()))
        for _ in range(5):
            next(it, None)
        mapa_r1 = {
            str(v).strip().upper(): idx
            for idx, v in enumerate(r1)
            if v is not None and str(v).strip()
        }
        i_item = mapa_r1.get("ITEM_ID", 1)
        i_sku = mapa_r1.get("SKU", 4)
        i_title = mapa_r1.get("TITLE", 5)

        for row in it:
            if not row:
                continue
            item_id = normalizar_texto(row[i_item] if i_item < len(row) else "").upper()
            sku = normalizar_sku(row[i_sku] if i_sku < len(row) else "")
            titulo = normalizar_texto(row[i_title] if i_title < len(row) else "")
            if not item_id or not sku:
                continue
            lista = mlas_por_sku.setdefault(sku, [])
            if item_id not in lista:
                lista.append(item_id)
            if sku not in titulo_por_sku and titulo:
                titulo_por_sku[sku] = titulo
    finally:
        wb_ml.close()

    # 2. Actualizar hoja Equivalencias_Productos en el Maestro preservando todo lo demás
    wb_m = openpyxl.load_workbook(ruta_m, data_only=False)
    skus_actualizados = 0
    skus_agregados = 0
    mlas_vinculados = 0
    try:
        ws_eq = wb_m["Equivalencias_Productos"]
        hdr = [ws_eq.cell(1, c).value for c in range(1, ws_eq.max_column + 1)]
        cols = {
            str(h).strip().upper(): c
            for c, h in enumerate(hdr, start=1)
            if h is not None and str(h).strip()
        }
        c_sku = cols.get("SKU", 1)
        c_mla = cols.get("MLA_ID", 7)

        skus_existentes: set[str] = set()
        for r in range(2, ws_eq.max_row + 1):
            sku_r = normalizar_sku(ws_eq.cell(r, c_sku).value)
            if not sku_r:
                continue
            skus_existentes.add(sku_r)
            if sku_r in mlas_por_sku:
                prev_raw = normalizar_texto(ws_eq.cell(r, c_mla).value)
                prev_list = [
                    tok.strip().upper()
                    for tok in re.split(r"[,;\s]+", prev_raw)
                    if tok.strip()
                ]
                combinados = list(prev_list)
                for mla in mlas_por_sku[sku_r]:
                    if mla not in combinados:
                        combinados.append(mla)
                nuevo_txt = ", ".join(combinados)
                if nuevo_txt != prev_raw:
                    ws_eq.cell(r, c_mla).value = nuevo_txt
                    skus_actualizados += 1
                mlas_vinculados += len(combinados)

        if agregar_skus_nuevos:
            thin = Side(style="thin", color="D9D9D9")
            borde = Border(left=thin, right=thin, top=thin, bottom=thin)
            for sku_n, mlas_n in mlas_por_sku.items():
                if sku_n in skus_existentes:
                    continue
                nueva_fila = [
                    sku_n,
                    "",
                    titulo_por_sku.get(sku_n, ""),
                    "",
                    "",
                    None,
                    ", ".join(mlas_n),
                    "",
                    "SI",
                    "Agregado automáticamente desde export ML",
                ]
                ws_eq.append(nueva_fila)
                r_new = ws_eq.max_row
                for c in range(1, len(COLUMNAS_EQUIVALENCIAS) + 1):
                    cell = ws_eq.cell(r_new, c)
                    cell.font = FONT_BOLD if c == 1 else FONT_NORMAL
                    cell.border = borde
                skus_agregados += 1
                mlas_vinculados += len(mlas_n)

        ws_eq.auto_filter.ref = f"A1:J{max(ws_eq.max_row, 2)}"
        autoajustar_columnas(ws_eq, min_width=13, max_width=55)
        guardar_workbook_resiliente(wb_m, ruta_m)
    finally:
        wb_m.close()

    return {
        "skus_en_ml": len(mlas_por_sku),
        "skus_actualizados": skus_actualizados,
        "skus_agregados": skus_agregados,
        "mlas_vinculados": mlas_vinculados,
    }


def generar_plantilla_lista_nueva(
    ruta_destino: Optional[Path] = None, sobrescribir: bool = False
) -> Path:
    """
    Crea _Plantilla_Lista_Nueva.xlsx con el esquema limpio esperado por in_lista_nueva.py
    y una segunda solapa de instrucciones breves.
    """
    asegurar_directorios()
    destino = Path(ruta_destino) if ruta_destino else path_plantilla_lista()
    if destino.exists() and not sobrescribir:
        return destino

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Lista_Nueva"
    ws.append(COLUMNAS_LISTA_NUEVA)

    ejemplos = [
        ["SKU-001", "PRODUCTO CLASICO 500G", 3868.00, "NO", 12],
        ["SKU-002", "SUPLEMENTO BASE 15 SOBRES", 9600.00, "NO", None],
        ["SKU-003", "PROTEINA DE SUERO 1KG", 117780.00, "SI", 6],
    ]
    for fila in ejemplos:
        ws.append(fila)

    _estilizar_tabla_maestro(ws, len(COLUMNAS_LISTA_NUEVA), len(ejemplos))
    for r in range(2, len(ejemplos) + 2):
        ws.cell(r, 1).font = FONT_BOLD
        ws.cell(r, 1).alignment = ALIGN_LEFT
        ws.cell(r, 2).alignment = ALIGN_LEFT
        ws.cell(r, 3).number_format = '"$"#,##0.00'
        ws.cell(r, 3).alignment = ALIGN_RIGHT
        ws.cell(r, 4).alignment = ALIGN_CENTER
        ws.cell(r, 5).number_format = "#,##0"
        ws.cell(r, 5).alignment = ALIGN_RIGHT

    dv_iva = DataValidation(type="list", formula1='"NO,SI"', allow_blank=True)
    ws.add_data_validation(dv_iva)
    dv_iva.add("D2:D5000")

    ws_info = wb.create_sheet("Instrucciones")
    ws_info.append(["Campo", "Obligatorio", "Descripción"])
    filas_info = [
        ("SKU", "SI", "Código único de artículo (ej. SKU-001, SKU-002). Clave de cruce."),
        ("Producto", "SI", "Descripción legible del artículo para el reporte comparativo."),
        ("Precio_Neto", "SI", "Precio unitario de lista sin IVA (si Incluye_IVA=SI, se toma tal cual)."),
        ("Incluye_IVA", "NO", "Opcional: 'NO' (por defecto, suma IVA_DEFAULT) o 'SI' (ya incluye IVA)."),
        ("Cant_Bulto", "NO", "Opcional: cantidad de unidades por bulto. Si está completo prevalece sobre el Maestro."),
    ]
    for f in filas_info:
        ws_info.append(list(f))
    _estilizar_tabla_maestro(ws_info, 3, len(filas_info))
    for r in range(2, len(filas_info) + 2):
        ws_info.cell(r, 1).font = FONT_BOLD
        ws_info.cell(r, 2).alignment = ALIGN_CENTER

    return guardar_workbook_resiliente(wb, destino)


# -------------------------------------------------------------------------
# LECTURA TIPADA DEL MAESTRO (100% DECIMAL)
# -------------------------------------------------------------------------


def _mapear_encabezados(fila: Tuple[Any, ...]) -> Dict[str, int]:
    """Genera mapa {NOMBRE_COLUMNA_UPPER: indice_0_based}."""
    mapa: Dict[str, int] = {}
    for idx, val in enumerate(fila):
        if val is not None:
            k = str(val).strip().upper()
            if k:
                mapa[k] = idx
    return mapa


def cargar_maestro(
    ruta_maestro: Optional[Path] = None, crear_si_falta: bool = True
) -> MaestroConfig:
    """
    Carga Maestro_Equivalencias_Web.xlsx y retorna un objeto MaestroConfig
    con todos los parámetros numéricos estrictamente en Decimal.
    """
    ruta = Path(ruta_maestro) if ruta_maestro else path_maestro()
    if not ruta.exists():
        if crear_si_falta:
            generar_maestro_equivalencias(ruta_destino=ruta, sobrescribir=False)
        else:
            raise FileNotFoundError(
                f"No se encontró el archivo Maestro de configuración: {ruta}"
            )

    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    try:
        # 1. Parametros_Globales
        params = ParametrosGlobales()
        if "Parametros_Globales" in wb.sheetnames:
            ws_p = wb["Parametros_Globales"]
            raw_p: Dict[str, Any] = {}
            for i, row in enumerate(ws_p.iter_rows(values_only=True), start=1):
                if i == 1 or not row or row[0] is None:
                    continue
                clave = str(row[0]).strip().upper()
                val = row[1] if len(row) > 1 else None
                if clave:
                    raw_p[clave] = val

            iva = parsear_decimal_seguro(
                raw_p.get("IVA_DEFAULT"), permitir_porcentaje=True
            )
            if iva is not None and iva >= Decimal("0"):
                params.iva_default = iva

            desc_bulto = parsear_decimal_seguro(
                raw_p.get("DESCUENTO_BULTO_DEFAULT"), permitir_porcentaje=True
            )
            if desc_bulto is not None and Decimal("0") <= desc_bulto < Decimal("1"):
                params.descuento_bulto_default = desc_bulto

            red = normalizar_texto(raw_p.get("REDONDEO_DEFAULT")).upper()
            if red in REGLAS_REDONDEO_VALIDAS:
                params.redondeo_default = red

            combos = normalizar_texto(raw_p.get("MANEJO_COMBOS_SIN_SKU")).upper()
            if combos in MODOS_MANEJO_VALIDOS:
                params.manejo_combos_sin_sku = combos

            promo = normalizar_texto(raw_p.get("MANEJO_PROMO_TN")).upper()
            if promo in MODOS_MANEJO_VALIDOS:
                params.manejo_promo_tn = promo

            umbral = parsear_decimal_seguro(
                raw_p.get("UMBRAL_ALERTA_SPREAD_PCT"), permitir_porcentaje=True
            )
            if umbral is not None and umbral >= Decimal("0"):
                params.umbral_alerta_spread_pct = umbral

            if "FILTRAR_SOLO_UNIVERSO_WEB" in raw_p:
                params.filtrar_solo_universo_web = parsear_booleano_si_no(
                    raw_p.get("FILTRAR_SOLO_UNIVERSO_WEB"), default=True
                )

        # 2. Config_Tiendas (enriquecida con plataforma y nombre desde core/config_negocio.py)
        tiendas_default = obtener_tiendas_default()
        meta_por_codigo = {t["Tienda"]: t for t in tiendas_default}
        orden_tiendas = [t["Tienda"] for t in tiendas_default]

        tiendas: Dict[str, ConfigTienda] = {}
        if "Config_Tiendas" in wb.sheetnames:
            ws_t = wb["Config_Tiendas"]
            it_t = ws_t.iter_rows(values_only=True)
            hdr_t = next(it_t, None)
            if hdr_t:
                cols = _mapear_encabezados(hdr_t)
                for row in it_t:
                    if not row:
                        continue
                    idx_t = cols.get("TIENDA", 0)
                    cod = normalizar_texto(row[idx_t]).upper() if len(row) > idx_t else ""
                    if not cod:
                        continue

                    def _get(col_name: str, default: Any = None) -> Any:
                        idx = cols.get(col_name)
                        if idx is None or idx >= len(row):
                            return default
                        return row[idx]

                    recargo = parsear_decimal_seguro(
                        _get("RECARGO_PCT"), permitir_porcentaje=True
                    )
                    if recargo is None:
                        recargo = Decimal("0")

                    desc_b = parsear_decimal_seguro(
                        _get("DESCUENTO_BULTO_PCT"), permitir_porcentaje=True
                    )

                    red_t = normalizar_texto(_get("REDONDEO", "DEFAULT")).upper() or "DEFAULT"
                    if red_t not in REGLAS_REDONDEO_TIENDA_VALIDAS:
                        red_t = "DEFAULT"

                    meta_neg = meta_por_codigo.get(cod)
                    aplica_bulto_val = parsear_booleano_si_no(
                        _get("APLICA_BULTO"),
                        default=(
                            (meta_neg["Plataforma"] == "tiendanube")
                            if meta_neg
                            else (cod == "TN")
                        ),
                    )
                    ml_regla = normalizar_texto(
                        _get("ML_MAYORISTA_REGLA", "N/A")
                    ).upper() or "N/A"

                    if meta_neg:
                        plat = meta_neg["Plataforma"]
                        nom_t = meta_neg["Nombre"]
                    else:
                        if cod == "ML" or ml_regla in {"BASE_WEB", "PROPORCIONAL", "INTACTO"}:
                            plat = "mercadolibre"
                            nom_t = "Mercado Libre"
                        elif cod == "TN" or aplica_bulto_val:
                            plat = "tiendanube"
                            nom_t = "Tienda Nube"
                        else:
                            plat = "woocommerce"
                            nom_t = cod

                    if ml_regla not in REGLAS_ML_MAYORISTA_VALIDAS:
                        ml_regla = "BASE_WEB" if plat == "mercadolibre" else "N/A"

                    tiendas[cod] = ConfigTienda(
                        tienda=cod,
                        nombre=nom_t,
                        plataforma=plat,
                        activa=parsear_booleano_si_no(_get("ACTIVA"), default=True),
                        recargo_pct=recargo,
                        aplica_bulto=aplica_bulto_val,
                        descuento_bulto_pct=desc_b,
                        redondeo=red_t,
                        ml_mayorista_regla=ml_regla,
                        notas=normalizar_texto(_get("NOTAS", "")),
                    )

        # Garantizar defaults para tiendas habilitadas en negocio*.json
        for t_def in tiendas_default:
            cod = t_def["Tienda"]
            if cod not in tiendas:
                tiendas[cod] = ConfigTienda(
                    tienda=cod,
                    nombre=t_def["Nombre"],
                    plataforma=t_def["Plataforma"],
                    activa=parsear_booleano_si_no(t_def["Activa"], True),
                    recargo_pct=t_def["Recargo_Pct"],
                    aplica_bulto=parsear_booleano_si_no(t_def["Aplica_Bulto"], False),
                    descuento_bulto_pct=t_def["Descuento_Bulto_Pct"],
                    redondeo=t_def["Redondeo"],
                    ml_mayorista_regla=t_def["ML_Mayorista_Regla"],
                    notas=t_def["Notas"],
                )

        # 3. Equivalencias_Productos
        equivalencias: List[EquivalenciaProducto] = []
        por_sku: Dict[str, EquivalenciaProducto] = {}
        por_id_tn: Dict[str, EquivalenciaProducto] = {}
        por_mla: Dict[str, EquivalenciaProducto] = {}
        por_id_ds: Dict[str, EquivalenciaProducto] = {}

        if "Equivalencias_Productos" in wb.sheetnames:
            ws_e = wb["Equivalencias_Productos"]
            it_e = ws_e.iter_rows(values_only=True)
            hdr_e = next(it_e, None)
            if hdr_e:
                cols = _mapear_encabezados(hdr_e)
                for row in it_e:
                    if not row:
                        continue

                    def _gete(col_name: str, default: Any = None) -> Any:
                        idx = cols.get(col_name)
                        if idx is None or idx >= len(row):
                            return default
                        return row[idx]

                    sku = normalizar_sku(_gete("SKU"))
                    if not sku:
                        continue
                    activo = parsear_booleano_si_no(_gete("ACTIVO"), default=True)
                    eq = EquivalenciaProducto(
                        sku=sku,
                        marca=normalizar_texto(_gete("MARCA")),
                        producto_ref=normalizar_texto(_gete("PRODUCTO_REF")),
                        id_tn=normalizar_texto(_gete("ID_TN")),
                        variante_bulto_tn=normalizar_texto(_gete("VARIANTE_BULTO_TN")),
                        cant_bulto=parsear_entero_positivo(_gete("CANT_BULTO")),
                        mla_id=normalizar_texto(_gete("MLA_ID")).upper(),
                        id_ds=normalizar_sku(_gete("ID_WC") or _gete("ID_DS")),
                        activo=activo,
                        notas=normalizar_texto(_gete("NOTAS")),
                    )
                    equivalencias.append(eq)
                    if activo:
                        por_sku[sku] = eq
                        if eq.id_tn:
                            for tok in re.split(r"[,;\s]+", eq.id_tn):
                                if tok:
                                    por_id_tn[tok.strip().lower()] = eq
                        if eq.mla_id:
                            for tok in re.split(r"[,;\s]+", eq.mla_id):
                                if tok:
                                    por_mla[tok.strip().upper()] = eq
                        if eq.id_ds:
                            for tok in re.split(r"[,;\s]+", eq.id_ds):
                                if tok:
                                    por_id_ds[tok.strip().upper()] = eq

        # 4. Recetas_Combos (opcional; agrupa filas por Combo_ID)
        recetas_combos: List[RecetaCombo] = []
        recetas_por_id: Dict[Tuple[str, str], RecetaCombo] = {}
        recetas_por_nombre: Dict[Tuple[str, str], RecetaCombo] = {}

        if "Recetas_Combos" in wb.sheetnames:
            ws_r = wb["Recetas_Combos"]
            it_r = ws_r.iter_rows(values_only=True)
            hdr_r = next(it_r, None)
            if hdr_r:
                cols_r = _mapear_encabezados(hdr_r)
                grupos: Dict[str, RecetaCombo] = {}
                orden_grupos: List[str] = []

                for row in it_r:
                    if not row or all(c is None or str(c).strip() == "" for c in row):
                        continue

                    def _getr(col_name: str, default: Any = None) -> Any:
                        idx = cols_r.get(col_name)
                        if idx is None or idx >= len(row):
                            return default
                        return row[idx]

                    cid = normalizar_texto(_getr("COMBO_ID"))
                    if cid.endswith(".0") and cid[:-2].isdigit():
                        cid = cid[:-2]
                    if not cid:
                        continue

                    tienda_r = normalizar_texto(_getr("TIENDA")).upper()
                    ident_r = normalizar_texto(_getr("IDENTIFICADOR_TIENDA"))
                    nombre_r = normalizar_texto(_getr("NOMBRE_PROMO"))
                    base_r = normalizar_texto(_getr("BASE_PRECIO")).upper() or "TN_DS"
                    if base_r not in {"TN_DS", "ML"}:
                        base_r = "TN_DS"
                    activo_r = parsear_booleano_si_no(_getr("ACTIVO"), default=True)
                    notas_r = normalizar_texto(_getr("NOTAS"))

                    if cid not in grupos:
                        grupos[cid] = RecetaCombo(
                            combo_id=cid,
                            tienda=tienda_r,
                            identificador_tienda=ident_r,
                            nombre_promo=nombre_r,
                            base_precio=base_r,
                            activo=activo_r,
                            notas=notas_r,
                        )
                        orden_grupos.append(cid)
                    else:
                        rec_cur = grupos[cid]
                        if not rec_cur.tienda and tienda_r:
                            rec_cur.tienda = tienda_r
                        if not rec_cur.identificador_tienda and ident_r:
                            rec_cur.identificador_tienda = ident_r
                        if not rec_cur.nombre_promo and nombre_r:
                            rec_cur.nombre_promo = nombre_r
                        if notas_r and not rec_cur.notas:
                            rec_cur.notas = notas_r

                    rec_cur = grupos[cid]

                    sku_comp = normalizar_sku(_getr("SKU_COMPONENTE"))
                    cant_comp = parsear_entero_positivo(_getr("CANTIDAD")) or 1
                    desc_comp = (
                        parsear_decimal_seguro(
                            _getr("DESC_PRODUCTO_PCT"), permitir_porcentaje=True
                        )
                        or Decimal("0")
                    )
                    if sku_comp:
                        rec_cur.componentes.append(
                            ComponenteCombo(
                                sku=sku_comp,
                                cantidad=cant_comp,
                                desc_producto_pct=desc_comp,
                            )
                        )

                    regla_tot_raw = _getr("REGLA_DESCUENTO_TOTAL")
                    regla_tot_txt = normalizar_texto(regla_tot_raw).upper()
                    if regla_tot_txt:
                        if "BARATO" in regla_tot_txt or regla_tot_txt == "MAS_BARATO_GRATIS":
                            rec_cur.mas_barato_gratis = True
                        else:
                            d_tot = parsear_decimal_seguro(
                                regla_tot_raw, permitir_porcentaje=True
                            )
                            if d_tot is not None and d_tot > Decimal("0"):
                                rec_cur.desc_total_pct = d_tot

                for cid in orden_grupos:
                    rec = grupos[cid]
                    if not rec.tienda or not rec.componentes:
                        continue
                    recetas_combos.append(rec)
                    if rec.activo:
                        if rec.identificador_tienda:
                            recetas_por_id[
                                (rec.tienda, rec.identificador_tienda.strip().lower())
                            ] = rec
                        if rec.nombre_promo:
                            norm_nom = " ".join(rec.nombre_promo.strip().lower().split())
                            recetas_por_nombre[(rec.tienda, norm_nom)] = rec

        return MaestroConfig(
            ruta_origen=ruta,
            parametros=params,
            tiendas=tiendas,
            orden_tiendas=orden_tiendas,
            equivalencias=equivalencias,
            equivalencias_por_sku=por_sku,
            equivalencias_por_id_tn=por_id_tn,
            equivalencias_por_mla=por_mla,
            equivalencias_por_id_ds=por_id_ds,
            recetas_combos=recetas_combos,
            recetas_por_id=recetas_por_id,
            recetas_por_nombre=recetas_por_nombre,
        )
    finally:
        wb.close()


# -------------------------------------------------------------------------
# PRUEBA DETERMINISTA (--test) Y CLI
# -------------------------------------------------------------------------


def _ejecutar_tests() -> int:
    import tempfile

    print("=== SMOKE TEST nivelacion_precios.cfg_maestro ===")

    # 1. Verificar resolución dinámica vía core.paths (Propuesta 1)
    recargar_paths()
    assert dir_maestro().name == "3_Maestro"
    assert dir_lotes().name == "1_Entrada_Lotes"
    assert dir_resultados().name == "2_Resultados"
    assert dir_cache().name == SLUG_MODULO
    print(f"[OK] core.paths integrado -> dir_maestro={dir_maestro()}")

    # 2. Crear Maestro y Plantilla en carpeta temporal (sin ensuciar datos/)
    with tempfile.TemporaryDirectory() as tmp:
        ruta_maestro = generar_maestro_equivalencias(
            ruta_destino=Path(tmp) / "Maestro_Equivalencias_Web.xlsx",
            sobrescribir=True,
            usar_semilla_l75w=False,
        )
        ruta_plantilla = generar_plantilla_lista_nueva(
            ruta_destino=Path(tmp) / "_Plantilla_Lista_Nueva.xlsx",
            sobrescribir=True,
        )
        assert ruta_maestro.exists(), "No se generó Maestro_Equivalencias_Web.xlsx"
        assert ruta_plantilla.exists(), "No se generó _Plantilla_Lista_Nueva.xlsx"

        # 3. Cargar Maestro y validar tipos estrictamente Decimal por plataforma
        cfg = cargar_maestro(ruta_maestro)
        assert isinstance(cfg.parametros.iva_default, Decimal), "iva_default debe ser Decimal"
        assert isinstance(
            cfg.parametros.descuento_bulto_default, Decimal
        ), "descuento_bulto_default debe ser Decimal"
        assert isinstance(
            cfg.parametros.umbral_alerta_spread_pct, Decimal
        ), "umbral_alerta_spread_pct debe ser Decimal"
        assert cfg.parametros.iva_default == Decimal("0.21")
        assert cfg.parametros.redondeo_default == "ENTERO"

        for plat in PLATAFORMAS_WEB_SOPORTADAS:
            t = cfg.obtener_tienda_por_plataforma(plat)
            assert isinstance(t.recargo_pct, Decimal), f"Recargo {plat} debe ser Decimal"
            assert isinstance(
                cfg.resolver_descuento_bulto_plataforma(plat), Decimal
            ), f"Descuento bulto {plat} debe ser Decimal"

        t_ml = cfg.obtener_tienda_por_plataforma("mercadolibre")
        t_tn = cfg.obtener_tienda_por_plataforma("tiendanube")
        t_wc = cfg.obtener_tienda_por_plataforma("woocommerce")
        assert t_ml.recargo_pct == Decimal("0.10")
        assert t_ml.aplica_bulto is False
        assert t_ml.ml_mayorista_regla == "BASE_WEB"
        assert t_tn.recargo_pct == Decimal("0")
        assert t_tn.aplica_bulto is True
        assert t_wc.recargo_pct == Decimal("0")
        assert t_wc.aplica_bulto is False

    # 4. Verificar parseo Decimal de casos borde
    assert parsear_decimal_seguro("5,669.00") == Decimal("5669.00")
    assert parsear_decimal_seguro("5.669,00") == Decimal("5669.00")
    assert parsear_decimal_seguro("$ 12.777,60") == Decimal("12777.60")
    assert parsear_decimal_seguro("10%", permitir_porcentaje=True) == Decimal("0.10")
    assert parsear_decimal_seguro(3313.2000000000003) == Decimal("3313.2")
    assert parsear_decimal_seguro("-") is None
    assert parsear_decimal_seguro("") is None
    assert normalizar_sku(2015001.0) == "2015001"
    assert normalizar_sku(" sku-001 ") == "SKU-001"

    print("=== SMOKE TEST cfg_maestro EXITOSO ===")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Gestión del Maestro Configurable y Plantilla de Listas de Precios Web."
    )
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke tests de B1.")
    parser.add_argument(
        "--generar-maestro",
        action="store_true",
        help="Asegura la existencia del Maestro y la Plantilla en _Maestro/.",
    )
    parser.add_argument(
        "--forzar",
        action="store_true",
        help="Sobrescribe Maestro y Plantilla al usar --generar-maestro.",
    )
    args = parser.parse_args()

    if args.test:
        return _ejecutar_tests()
    if args.generar_maestro:
        m = generar_maestro_equivalencias(sobrescribir=args.forzar)
        p = generar_plantilla_lista_nueva(sobrescribir=args.forzar)
        print(f"[OK] Maestro:   {m}")
        print(f"[OK] Plantilla: {p}")
        return 0

    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
