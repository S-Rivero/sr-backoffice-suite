"""
facturas_proveedores/proc_archivo_pdf.py
Módulo de normalización de nombres ISO invertidos y archivado cronológico de comprobantes PDF.
"""

from __future__ import annotations

import hashlib
import logging
import re
import shutil
import sys
import time
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Optional, Union

from sr_backoffice.core.comprobantes import tipo_archivo_desde_comprobante

logger = logging.getLogger("sr_backoffice.facturas_proveedores.proc_archivo_pdf")


def calcular_sha256(path_archivo: Union[str, Path]) -> str:
    """Calcula el hash SHA-256 de un archivo en bloques para garantizar integridad."""
    path = Path(path_archivo)
    sha256 = hashlib.sha256()
    with open(path, "rb") as f:
        while chunk := f.read(65536):
            sha256.update(chunk)
    return sha256.hexdigest()


def sanitizar_nombre_windows(nombre: str) -> str:
    """Elimina o reemplaza caracteres no válidos en sistemas de archivos Windows (< > : " / \\ | ? *)."""
    caracteres_invalidos = '<>:"/\\|?*'
    for c in caracteres_invalidos:
        nombre = nombre.replace(c, "_")
    nombre = "".join(c for c in nombre if ord(c) >= 32)
    return nombre.strip(". ")


def normalizar_proveedor(proveedor: Optional[str]) -> str:
    """
    Normaliza y sanitiza el nombre o razón social del proveedor para su uso en nombres
    de archivo canónicos y estructuras de directorios.
    """
    if not proveedor:
        return "PROVEEDOR"

    p = str(proveedor).strip().upper()

    if "ANDREANI" in p:
        return "ANDREANI"
    if "LINKEDSTORE" in p or "LINKED" in p:
        return "LINKEDSTORE"
    if "DLOCAL" in p:
        return "DLOCAL"
    if "TELECOM" in p:
        return "TELECOM"

    p_norm = "".join(
        c for c in unicodedata.normalize("NFD", p)
        if unicodedata.category(c) != "Mn"
    )
    p_clean = re.sub(r"[^A-Z0-9]+", "_", p_norm).strip("_")
    return p_clean if p_clean else "PROVEEDOR"


def asegurar_archivo_cerrado(path_archivo: Path, max_intentos: int = 5, demora: float = 0.3) -> bool:
    """
    Verifica defensivamente que el archivo no esté bloqueado por otra aplicación
    (ej. lectores de PDF, Excel o procesos concurrentes) en entorno Windows.
    """
    if not path_archivo.exists():
        return True

    for _ in range(max_intentos):
        try:
            with open(path_archivo, "r+b"):
                pass
            return True
        except (PermissionError, IOError):
            time.sleep(demora)

    logger.warning("Archivo bloqueado tras múltiples intentos: %s", path_archivo.name)
    return False


def generar_nombre_canonico_iso8601(datos: dict) -> str:
    """
    Genera el nombre canónico de archivo PDF bajo formato ISO invertido con guiones bajos:
    {AAAA}_{MM}_{DD}-{PROVEEDOR}-{TIPO}-{PV}_{NUMERO}.pdf
    """
    fecha_iso_raw = datos.get("Fecha_ISO")
    fecha_final = ""

    if fecha_iso_raw:
        s = str(fecha_iso_raw).strip().replace("-", "_")
        partes = s.split("_")
        if len(partes) >= 3 and len(partes[0]) == 4:
            aaaa = partes[0]
            mm = partes[1].zfill(2)
            dd = partes[2][:2].zfill(2)
            fecha_final = f"{aaaa}_{mm}_{dd}"

    if not fecha_final and datos.get("Fecha"):
        s = str(datos.get("Fecha")).strip()
        m = re.search(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", s)
        if m:
            dd = m.group(1).zfill(2)
            mm = m.group(2).zfill(2)
            aaaa = m.group(3)
            fecha_final = f"{aaaa}_{mm}_{dd}"

    if not fecha_final and datos.get("Periodo"):
        s = str(datos.get("Periodo")).strip().replace("-", "_")
        partes = s.split("_")
        if len(partes) >= 2 and len(partes[0]) == 4:
            fecha_final = f"{partes[0]}_{partes[1].zfill(2)}_01"

    if not fecha_final:
        fecha_final = "0000_00_00"

    proveedor_raw = datos.get("Proveedor") or datos.get("Proveedor_Canonico")
    proveedor = normalizar_proveedor(proveedor_raw)

    tipo_raw = datos.get("Tipo") or datos.get("TipoCanonico") or datos.get("Tipo_Canonico") or "COMP"
    tipo = tipo_archivo_desde_comprobante(tipo_raw)

    pv_raw = str(datos.get("PtoVenta", "0001")).strip()
    pv_clean = re.sub(r"[^0-9]+", "", pv_raw)
    if not pv_clean:
        pv_clean = "0001"
    pv = pv_clean.zfill(4) if len(pv_clean) < 4 else pv_clean

    nro_raw = str(datos.get("NroComp", "00000001")).strip()
    nro_clean = re.sub(r"[^0-9]+", "", nro_raw)
    if not nro_clean:
        nro_clean = "00000001"
    nro = nro_clean.zfill(8) if len(nro_clean) < 8 else nro_clean

    nombre = f"{fecha_final}-{proveedor}-{tipo}-{pv}_{nro}.pdf"
    return sanitizar_nombre_windows(nombre)


def _mover_archivo_seguro(path_origen: Path, path_destino: Path) -> Path:
    """Mueve defensivamente un archivo verificando integridad SHA-256 y resiliencia Windows."""
    asegurar_archivo_cerrado(path_origen)
    if path_destino.exists():
        asegurar_archivo_cerrado(path_destino)

    hash_origen = calcular_sha256(path_origen)
    shutil.copy2(path_origen, path_destino)

    hash_dest = calcular_sha256(path_destino)
    if hash_origen != hash_dest:
        if path_destino.exists():
            try:
                path_destino.unlink()
            except Exception:
                pass
        raise IOError(
            f"Falla de integridad al mover archivo: hash SHA-256 no coincide ({path_origen} -> {path_destino})"
        )

    try:
        path_origen.unlink()
    except PermissionError:
        logger.warning(
            "No se pudo eliminar el archivo original tras archivar: %s (posible bloqueo temporal)",
            path_origen.name,
        )

    return path_destino


def archivar_pdf_cronologico(
    path_pdf_origen: Union[str, Path],
    dir_archivo_base: Union[str, Path],
    datos: dict,
) -> Path:
    """
    Mueve el PDF renombrado al directorio cronológico:
    {dir_archivo_base}/{AAAA}/{AAAA-MM}/{nombre_canonico_iso8601}
    """
    path_origen = Path(path_pdf_origen).resolve()
    dir_base = Path(dir_archivo_base).resolve()

    if not path_origen.exists():
        raise FileNotFoundError(f"No se encontró el archivo de origen a archivar: {path_origen}")

    nombre_canonico = generar_nombre_canonico_iso8601(datos)

    fecha_parte = nombre_canonico.split("-")[0]
    partes_fecha = fecha_parte.split("_")
    aaaa = partes_fecha[0] if len(partes_fecha) >= 1 else "0000"
    mm = partes_fecha[1] if len(partes_fecha) >= 2 else "00"
    aaaa_mm = f"{aaaa}-{mm}"

    dir_destino = dir_base / aaaa / aaaa_mm
    dir_destino.mkdir(parents=True, exist_ok=True)

    path_destino = dir_destino / nombre_canonico

    hash_origen = calcular_sha256(path_origen)

    if path_destino.exists():
        hash_existente = calcular_sha256(path_destino)
        if hash_origen == hash_existente:
            logger.info("El archivo ya existe con idéntico SHA-256 en destino: %s", path_destino)
            if path_origen != path_destino:
                try:
                    path_origen.unlink()
                except PermissionError:
                    pass
            return path_destino

        stem = path_destino.stem
        sufijo = path_destino.suffix
        contador = 1
        while path_destino.exists():
            path_destino = dir_destino / f"{stem}_col_{contador}{sufijo}"
            contador += 1

    return _mover_archivo_seguro(path_origen, path_destino)


def mover_a_duplicados(
    path_pdf_origen: Union[str, Path],
    dir_duplicados: Union[str, Path],
    proveedor: str,
) -> Path:
    """
    Mueve un comprobante descartado por duplicación a:
    {dir_duplicados}/{nombre_archivo} (plano)
    """
    path_origen = Path(path_pdf_origen).resolve()
    dir_base = Path(dir_duplicados).resolve()

    if not path_origen.exists():
        raise FileNotFoundError(f"No se encontró el archivo origen para duplicados: {path_origen}")

    dir_destino = dir_base
    dir_destino.mkdir(parents=True, exist_ok=True)

    path_destino = dir_destino / path_origen.name
    hash_origen = calcular_sha256(path_origen)

    if path_destino.exists():
        hash_existente = calcular_sha256(path_destino)
        if hash_origen == hash_existente:
            logger.info("El archivo duplicado ya se encuentra archivado: %s", path_destino)
            if path_origen != path_destino:
                try:
                    path_origen.unlink()
                except PermissionError:
                    pass
            return path_destino

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path_destino = dir_destino / f"{path_origen.stem}_{timestamp}{path_origen.suffix}"

    return _mover_archivo_seguro(path_origen, path_destino)


def mover_a_error(
    path_pdf_origen: Union[str, Path],
    dir_error: Union[str, Path],
    proveedor: str,
) -> Path:
    """
    Mueve un comprobante con fallas estructurales o fiscales a:
    {dir_error}/{nombre_archivo} (plano)
    """
    path_origen = Path(path_pdf_origen).resolve()
    dir_base = Path(dir_error).resolve()

    if not path_origen.exists():
        raise FileNotFoundError(f"No se encontró el archivo origen para error: {path_origen}")

    dir_destino = dir_base
    dir_destino.mkdir(parents=True, exist_ok=True)

    path_destino = dir_destino / path_origen.name
    hash_origen = calcular_sha256(path_origen)

    if path_destino.exists():
        hash_existente = calcular_sha256(path_destino)
        if hash_origen == hash_existente:
            if path_origen != path_destino:
                try:
                    path_origen.unlink()
                except PermissionError:
                    pass
            return path_destino

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path_destino = dir_destino / f"{path_origen.stem}_{timestamp}{path_origen.suffix}"

    return _mover_archivo_seguro(path_origen, path_destino)
