"""
facturas_proveedores/proc_facturas.py
Módulo normalizador y registry pattern de adaptadores de facturas de proveedores.

Integra y normaliza las salidas heterogéneas de los parsers especializados
(Andreani, LinkedStore, DLocal, MercadoLibre) al esquema canónico fiscal unificado con
aritmética Decimal de alta precisión (Capa 1).
"""

from __future__ import annotations

import importlib
import logging
import re
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from sr_backoffice.core.config_negocio import get_proveedores
from sr_backoffice.facturas_proveedores.proc_archivo_pdf import generar_nombre_canonico_iso8601

logger = logging.getLogger("sr_backoffice.facturas_proveedores.proc_facturas")


# ----------------------------------------------------------------------
# 1. Jerarquía de Excepciones de Dominio
# ----------------------------------------------------------------------
class ErrorFacturaProveedor(Exception):
    """Excepción base para errores en el procesamiento y normalización de facturas."""
    pass


class ProveedorNoSoportadoError(ErrorFacturaProveedor):
    """El proveedor especificado no se encuentra registrado en REGISTRO_PROVEEDORES."""
    pass


class ComprobanteInvalidoError(ErrorFacturaProveedor):
    """El comprobante es corrupto, ilegible o no pudo ser parseado."""
    pass


class CamposFiscalesFaltantesError(ComprobanteInvalidoError):
    """Faltan campos fiscales obligatorios para la identificación o registro contable."""
    pass


# ----------------------------------------------------------------------
# 2. Registry Pattern de Proveedores (Opción B)
# ----------------------------------------------------------------------
REGISTRO_PROVEEDORES: Dict[str, Dict[str, Any]] = {
    "Andreani": {
        "carpeta": "andreani",
        "modulo": "sr_backoffice.facturas_proveedores.in_pdf_andreani",
        "funcion": "procesar_pdf_andreani",
        "es_tupla": True,
    },
    "LinkedStore": {
        "carpeta": "linkedstore",
        "modulo": "sr_backoffice.facturas_proveedores.in_pdf_linkedstore",
        "funcion": "procesar_pdf_linkedstore",
        "es_tupla": False,
    },
    "DLocal": {
        "carpeta": "dlocal",
        "modulo": "sr_backoffice.facturas_proveedores.in_pdf_dlocal",
        "funcion": "procesar_pdf_dlocal",
        "es_tupla": False,
    },
    "MercadoLibre": {
        "carpeta": "mercadolibre",
        "modulo": "sr_backoffice.facturas_proveedores.in_pdf_mercadolibre",
        "funcion": "procesar_pdf_mercadolibre",
        "es_tupla": False,
    },
}


# ----------------------------------------------------------------------
# 2b. Helpers de Configuración de Proveedores (config_negocio)
# ----------------------------------------------------------------------
def obtener_config_proveedor(prov_id: str) -> Dict[str, Any]:
    """Busca la configuración declarativa de un proveedor por `id` o `carpeta`."""
    objetivo = str(prov_id or "").strip().lower()
    if not objetivo:
        return {}
    try:
        for prov in get_proveedores(solo_habilitados=False):
            pid = str(prov.get("id", "")).strip().lower()
            carpeta = str(prov.get("carpeta", "")).strip().lower()
            if objetivo in (pid, carpeta):
                return dict(prov)
    except Exception:
        return {}
    return {}


def obtener_cuit_fallback_proveedor(
    prov_id: str,
    campo: str = "cuit_fallback",
    usar_alternativo: bool = False,
) -> str:
    """Obtiene el CUIT fallback configurado para el proveedor en `negocio*.json`."""
    cfg = obtener_config_proveedor(prov_id)
    if not cfg:
        return ""
    if usar_alternativo:
        alternativos = cfg.get("cuit_alternativos") or []
        if isinstance(alternativos, list) and alternativos:
            val_alt = str(alternativos[0] or "").strip()
            if val_alt:
                return val_alt
    val = str(cfg.get(campo, "") or "").strip()
    if val:
        return val
    return str(cfg.get("cuit_fallback", "") or "").strip()


# ----------------------------------------------------------------------
# 3. Helpers de Dominio: Precisión Contable e Identidad Fiscal (Capa 1)
# ----------------------------------------------------------------------
def to_decimal(val: Any) -> Decimal:
    """
    Convierte cualquier valor numérico o cadena a Decimal exacto cuantizado a 0.01.
    Garantiza la invariante de Capa 1 (sin artefactos de float binario en cálculos).
    Maneja formatos monetarios argentinos ($ 1.234,56), float, int y None.
    """
    if val is None:
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if isinstance(val, (int, float)):
        s = f"{val:.4f}" if isinstance(val, float) else str(val)
        return Decimal(s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if isinstance(val, str):
        s = val.strip().replace("$", "").replace(" ", "")
        if not s:
            return Decimal("0.00")
        if "." in s and "," in s:
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "," in s:
            s = s.replace(",", ".")
        try:
            return Decimal(s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        except (InvalidOperation, ValueError):
            return Decimal("0.00")
    try:
        return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        return Decimal("0.00")


def obtener_tupla_identidad(datos: Dict[str, Any]) -> Tuple[str, ...]:
    """
    Obtiene la tupla de identidad fiscal única para deduplicación estricta:
    - Primaria (con CAE no vacío): (PtoVenta, Tipo, NroComp, CAE)
    - Fallback (sin CAE o vacío): (CUIT, PtoVenta, Tipo, NroComp)
    """
    cae = str(datos.get("CAE", "") or "").strip()
    pv = str(datos.get("PtoVenta", "") or "").strip()
    tipo = str(datos.get("Tipo", "") or "").strip()
    nro = str(datos.get("NroComp", "") or "").strip()

    if cae:
        return (pv, tipo, nro, cae)

    cuit = str(datos.get("CUIT", "") or "").strip()
    return (cuit, pv, tipo, nro)


# ----------------------------------------------------------------------
# 4. Motor de Normalización de Esquema Canónico
# ----------------------------------------------------------------------
def normalizar_esquema_factura(
    datos_raw: Dict[str, Any],
    proveedor_nombre: str,
    ops: Optional[List[Dict[str, Any]]] = None,
    path_archivo: Optional[Union[str, Path]] = None,
) -> Dict[str, Any]:
    """
    Transforma un diccionario extraído por un parser heterogéneo al esquema canónico
    unificado `datos_factura` con validación estricta de campos obligatorios.
    """
    campos_faltantes = []

    tipo_raw = str(datos_raw.get("Tipo", "") or "").strip().upper()
    tipo = re.sub(r"[^A-Z0-9]+", "", tipo_raw)
    if not tipo:
        campos_faltantes.append("Tipo")

    pv_raw = str(datos_raw.get("PtoVenta", "") or "").strip()
    pv_clean = re.sub(r"[^0-9]+", "", pv_raw)
    if not pv_clean:
        campos_faltantes.append("PtoVenta")
    else:
        pv = pv_clean.zfill(4) if len(pv_clean) < 4 else pv_clean

    nro_raw = str(datos_raw.get("NroComp", "") or "").strip()
    nro_clean = re.sub(r"[^0-9]+", "", nro_raw)
    if not nro_clean:
        campos_faltantes.append("NroComp")
    else:
        nro = nro_clean.zfill(8) if len(nro_clean) < 8 else nro_clean

    fecha_raw = str(datos_raw.get("Fecha", "") or "").strip()
    fecha_iso_raw = str(datos_raw.get("Fecha_ISO", "") or "").strip()
    if not fecha_raw and not fecha_iso_raw:
        campos_faltantes.append("Fecha")

    cae = str(datos_raw.get("CAE", "") or "").strip()
    cuit = str(datos_raw.get("CUIT", "") or "").strip()
    if not cae and not cuit:
        campos_faltantes.append("CAE o CUIT")

    if campos_faltantes:
        nombre_ref = Path(path_archivo).name if path_archivo else "datos en memoria"
        raise CamposFiscalesFaltantesError(
            f"Comprobante incompleto ({nombre_ref}). Faltan campos obligatorios: {', '.join(campos_faltantes)}"
        )

    # 2. Normalización de fechas y período contable
    fecha = ""
    fecha_iso = ""
    periodo = ""

    if fecha_iso_raw:
        f_norm = fecha_iso_raw.replace("-", "_")
        partes_iso = f_norm.split("_")
        if len(partes_iso) >= 3 and len(partes_iso[0]) == 4:
            aaaa = partes_iso[0]
            mm = partes_iso[1].zfill(2)
            dd = partes_iso[2][:2].zfill(2)
            fecha_iso = f"{aaaa}_{mm}_{dd}"
            periodo = f"{aaaa}_{mm}"
            fecha = f"{dd}/{mm}/{aaaa}"

    if (not fecha or not fecha_iso) and fecha_raw:
        m = re.search(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", fecha_raw)
        if m:
            dd = m.group(1).zfill(2)
            mm = m.group(2).zfill(2)
            aaaa = m.group(3)
            fecha = f"{dd}/{mm}/{aaaa}"
            fecha_iso = f"{aaaa}_{mm}_{dd}"
            if not periodo:
                periodo = f"{aaaa}_{mm}"
        else:
            fecha = fecha_raw

    per_explicit = str(datos_raw.get("Periodo", "") or "").strip().replace("-", "_")
    if per_explicit and per_explicit != "SIN_FECHA":
        partes_per = per_explicit.split("_")
        if len(partes_per) >= 2 and len(partes_per[0]) == 4:
            periodo = f"{partes_per[0]}_{partes_per[1].zfill(2)}"

    if not periodo:
        periodo = "0000_00"

    # 3. Vencimiento y CAE
    vencimiento = str(datos_raw.get("Vencimiento", "") or "").strip()
    venc_cae = str(datos_raw.get("VencCAE", "") or "").strip()
    if not vencimiento:
        vencimiento = venc_cae if venc_cae else fecha

    # 4. Formato de Comprobante ERP
    comp_erp = str(datos_raw.get("Comprobante", "") or "").strip()
    if not comp_erp:
        comp_erp = f"{tipo} {pv}-{nro}"

    # 5. Normalización de Proveedor y CUIT
    proveedor_oficial = str(datos_raw.get("Proveedor", "") or "").strip()
    p_upper = proveedor_nombre.strip().upper()

    if not proveedor_oficial:
        if "ANDREANI" in p_upper:
            proveedor_oficial = "CORREO ANDREANI S.A."
        elif "LINKED" in p_upper:
            proveedor_oficial = "LINKEDSTORE ARGENTINA SRL"
        elif "DLOCAL" in p_upper:
            proveedor_oficial = "DEMERGE BRASIL FACILITADORA DE PAGAMENTOS INTERNACIONAIS LTDA"
        elif "MERCADO" in p_upper or "MELI" in p_upper:
            proveedor_oficial = "MercadoLibre S.R.L."
        else:
            proveedor_oficial = proveedor_nombre.strip()

    if not cuit:
        if "ANDREANI" in p_upper:
            cuit = obtener_cuit_fallback_proveedor("andreani")
        elif "LINKED" in p_upper:
            cuit = obtener_cuit_fallback_proveedor("linkedstore")
        elif "DLOCAL" in p_upper:
            cuit = obtener_cuit_fallback_proveedor("dlocal", usar_alternativo=True)
        elif "MERCADO" in p_upper or "MELI" in p_upper:
            cuit = obtener_cuit_fallback_proveedor("mercadolibre")

    # 6. Importes con Aritmética Decimal Exacta (Invariante Capa 1)
    neto = to_decimal(datos_raw.get("NetoGravado"))
    iva21 = to_decimal(datos_raw.get("IVA21"))
    percep_iibb = to_decimal(datos_raw.get("PercepIIBB"))
    percep_iva = to_decimal(datos_raw.get("PercepIVA"))
    no_gravado = to_decimal(datos_raw.get("NoGravado"))
    total = to_decimal(datos_raw.get("Total"))

    if total == Decimal("0.00") and neto > Decimal("0.00"):
        total = (neto + iva21 + percep_iibb + percep_iva + no_gravado).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )

    # 7. Nombres de archivo y rutas canónicas
    if path_archivo:
        archivo_original = Path(path_archivo).name
    else:
        archivo_original = str(datos_raw.get("ArchivoOriginal") or datos_raw.get("Archivo") or "")

    datos_canonico_input = {
        "Fecha_ISO": fecha_iso,
        "Fecha": fecha,
        "Periodo": periodo,
        "Proveedor": proveedor_oficial,
        "Proveedor_Canonico": proveedor_nombre,
        "Tipo": tipo,
        "PtoVenta": pv,
        "NroComp": nro,
    }
    archivo_canonico = generar_nombre_canonico_iso8601(datos_canonico_input)

    partes_canonico = archivo_canonico.split("-")[0].split("_")
    aaaa_canonico = partes_canonico[0] if len(partes_canonico) >= 1 else "0000"
    mm_canonico = partes_canonico[1] if len(partes_canonico) >= 2 else "00"
    ruta_relativa = f"{aaaa_canonico}/{aaaa_canonico}-{mm_canonico}/{archivo_canonico}"

    # 8. Consolidación de Conceptos de Servicio y Trazabilidad
    if "ANDREANI" in p_upper:
        nro_mp = str(datos_raw.get("NroMP", "") or "").strip()
        nro_int = str(datos_raw.get("NroInterno", "") or "").strip()
        cant_ops = len(ops) if ops is not None else int(datos_raw.get("CantEnvios") or 0)
        concepto_servicio = (
            f"Servicio de Envíos Andreani ({cant_ops} envíos)"
            if cant_ops > 0
            else "Servicio de Logística Andreani"
        )
        trazabilidad_ref = nro_mp if nro_mp else nro_int
    elif "LINKED" in p_upper:
        det = str(datos_raw.get("DetalleServicio", "") or "").strip()
        tipo_s = str(datos_raw.get("TipoServicio", "") or "").strip()
        per_s = str(datos_raw.get("PeriodoServicio", "") or "").strip()
        concepto_servicio = det or tipo_s or "Servicio Tiendanube"
        trazabilidad_ref = per_s
    elif "DLOCAL" in p_upper:
        det = str(datos_raw.get("DetalleServicio", "") or "").strip()
        tipo_s = str(datos_raw.get("TipoServicio", "") or "").strip()
        per_s = str(datos_raw.get("PeriodoServicio", "") or "").strip()
        concepto_servicio = det or tipo_s or "Comisiones y Servicios DLocal"
        trazabilidad_ref = per_s
    else:
        concepto_servicio = str(
            datos_raw.get("ConceptoServicio")
            or datos_raw.get("DetalleServicio")
            or "Servicios Proveedor"
        )
        trazabilidad_ref = str(
            datos_raw.get("TrazabilidadRef")
            or datos_raw.get("PeriodoServicio")
            or ""
        )

    # 9. Construcción final del esquema canónico
    datos_norm: Dict[str, Any] = {
        "Periodo": periodo,
        "Fecha": fecha,
        "Fecha_ISO": fecha_iso,
        "Vencimiento": vencimiento,
        "Tipo": tipo,
        "PtoVenta": pv,
        "NroComp": nro,
        "Comprobante": comp_erp,
        "Proveedor": proveedor_oficial,
        "CUIT": cuit,
        "NetoGravado": neto,
        "IVA21": iva21,
        "PercepIIBB": percep_iibb,
        "PercepIVA": percep_iva,
        "NoGravado": no_gravado,
        "Total": total,
        "CAE": cae,
        "VencCAE": venc_cae,
        "ArchivoOriginal": archivo_original,
        "ArchivoCanonico": archivo_canonico,
        "RutaRelativa": ruta_relativa,
        "ConceptoServicio": concepto_servicio,
        "TrazabilidadRef": trazabilidad_ref,
    }

    if path_archivo:
        datos_norm["RutaArchivo"] = str(Path(path_archivo).resolve())

    if ops is not None:
        datos_norm["Ops"] = ops
        datos_norm["CantEnvios"] = len(ops)
    elif "CantEnvios" in datos_raw:
        datos_norm["CantEnvios"] = datos_raw["CantEnvios"]

    campos_auxiliares = [
        "NroMP",
        "NroInterno",
        "TipoServicio",
        "DetalleServicio",
        "PeriodoServicio",
        "ServicioDesde",
        "ServicioHasta",
        "NroIIBB",
        "Neto_Normal",
        "Neto_ADS",
        "JurisdiccionIIBB",
        "DesgloseIIBB",
        "IIBB_CABA",
        "IIBB_BsAs",
        "IIBB_Interior",
        "IIBB_Interior_Detalle",
        "PercepIVA_5319",
        "PercepIVA_2408",
        "DocRef",
    ]
    for k in campos_auxiliares:
        if k in datos_raw and k not in datos_norm:
            datos_norm[k] = datos_raw[k]

    return datos_norm


# ----------------------------------------------------------------------
# 5. Adaptador Central: procesar_factura_proveedor
# ----------------------------------------------------------------------
def procesar_factura_proveedor(
    filepath: Union[str, Path],
    proveedor: str,
) -> Dict[str, Any]:
    """
    Despacha el archivo PDF al parser especializado correspondiente según REGISTRO_PROVEEDORES,
    captura el resultado heterogéneo y lo unifica al esquema canónico normalizado.
    """
    path_obj = Path(filepath).resolve()
    if not path_obj.exists():
        raise FileNotFoundError(f"No existe el archivo de comprobante: {path_obj}")
    if not path_obj.is_file():
        raise ComprobanteInvalidoError(f"La ruta no corresponde a un archivo regular: {path_obj}")

    prov_key = None
    prov_buscado = proveedor.strip().lower()
    for k in REGISTRO_PROVEEDORES:
        if k.lower() == prov_buscado:
            prov_key = k
            break

    if not prov_key:
        raise ProveedorNoSoportadoError(
            f"Proveedor '{proveedor}' no soportado. Registrados: {list(REGISTRO_PROVEEDORES.keys())}"
        )

    cfg = REGISTRO_PROVEEDORES[prov_key]
    mod_name = cfg["modulo"]
    func_name = cfg["funcion"]
    es_tupla = cfg.get("es_tupla", False)

    try:
        modulo = importlib.import_module(mod_name)
    except ModuleNotFoundError as e:
        raise ImportError(
            f"No se pudo cargar el módulo parser '{mod_name}' para el proveedor '{prov_key}': {e}"
        ) from e

    func = getattr(modulo, func_name, None)
    if not func or not callable(func):
        raise AttributeError(f"El módulo '{mod_name}' no exporta la función requerida '{func_name}'")

    try:
        resultado = func(str(path_obj))
    except Exception as e:
        raise ComprobanteInvalidoError(
            f"Fallo al ejecutar parser '{func_name}' en comprobante '{path_obj.name}': {e}"
        ) from e

    if es_tupla:
        if not isinstance(resultado, tuple) or len(resultado) < 2:
            raise ComprobanteInvalidoError(
                f"El parser '{func_name}' debía retornar tupla (datos, ops) pero retornó: {type(resultado)}"
            )
        datos_raw, ops = resultado
    else:
        if not isinstance(resultado, dict):
            raise ComprobanteInvalidoError(
                f"El parser '{func_name}' debía retornar un dict pero retornó: {type(resultado)}"
            )
        datos_raw = resultado
        ops = None

    return normalizar_esquema_factura(
        datos_raw=datos_raw,
        proveedor_nombre=prov_key,
        ops=ops,
        path_archivo=path_obj,
    )
