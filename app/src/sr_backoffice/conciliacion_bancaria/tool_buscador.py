"""
Módulo de búsqueda y detección flexible de insumos para Conciliaciones Bancarias.
Módulo: conciliacion_bancaria/tool_buscador.py
Heurística flexible según Opción A (por subcarpetas de banco en `1_Entrada/<banco>`)
y tolerancia a nombres/separadores usando prefijos ERP configurables.
"""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import List, Optional, Tuple

from sr_backoffice.core.config_negocio import get_banco_entidad, get_erp_config
from sr_backoffice.core.paths import get_path

# Meses en español a formato numérico MM
MESES_ES = {
    "enero": "01", "ene": "01",
    "febrero": "02", "feb": "02",
    "marzo": "03", "mar": "03",
    "abril": "04", "abr": "04",
    "mayo": "05", "may": "05",
    "junio": "06", "jun": "06",
    "julio": "07", "jul": "07",
    "agosto": "08", "ago": "08",
    "septiembre": "09", "setiembre": "09", "sep": "09", "set": "09",
    "octubre": "10", "oct": "10",
    "noviembre": "11", "nov": "11",
    "diciembre": "12", "dic": "12",
}

PALABRAS_CLAVE_ERP_BASE = ["erp", "cartera", "sistema"]
PALABRAS_CLAVE_BANCO = ["extracto", "banco", "movimientos", "cuenta"]


def _normalizar_texto(texto: str) -> str:
    """Elimina tildes, convierte a minúsculas y sustituye separadores por espacios."""
    nfkd = unicodedata.normalize("NFKD", texto)
    limpio = "".join(c for c in nfkd if not unicodedata.combining(c)).lower()
    limpio = re.sub(r"[\-_\.\s]+", " ", limpio)
    return limpio.strip()


def _nombre_erp() -> str:
    """Retorna el nombre configurable del ERP contable (default: 'ERP')."""
    try:
        nombre = str(get_erp_config().get("nombre", "ERP")).strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def obtener_palabras_clave_erp() -> List[str]:
    """Combina `erp.prefijos_archivo` de `negocio*.json` con palabras clave neutras."""
    palabras: List[str] = []
    try:
        erp_cfg = get_erp_config()
        for pref in erp_cfg.get("prefijos_archivo", []):
            p_norm = _normalizar_texto(str(pref))
            if p_norm and p_norm not in palabras:
                palabras.append(p_norm)
        nom_norm = _normalizar_texto(str(erp_cfg.get("nombre", "")))
        if nom_norm and nom_norm not in palabras:
            palabras.append(nom_norm)
    except Exception:
        pass

    for base in PALABRAS_CLAVE_ERP_BASE:
        if base not in palabras:
            palabras.append(base)
    return palabras


def _obtener_extensiones_validas(nombre_banco: str) -> Tuple[str, ...]:
    """Consulta dinámicamente las extensiones aceptadas para un banco en `registry_bancos`."""
    from sr_backoffice.conciliacion_bancaria.registry_bancos import obtener_extensiones_banco

    return obtener_extensiones_banco(nombre_banco)


def _resolver_slug_banco(banco: str) -> str:
    ent = get_banco_entidad(banco)
    if ent and ent.get("slug"):
        return str(ent["slug"]).strip().lower()
    return _normalizar_texto(banco).replace(" ", "_")


def _resolver_directorios_busqueda(banco: str) -> List[Path]:
    """
    Resuelve y deduplica (case-insensitive) los directorios de búsqueda del banco
    bajo el módulo `conciliacion_bancaria` configurado en `core.paths` (Propuesta 1).
    """
    slug = _resolver_slug_banco(banco)
    dir_entrada = get_path("conciliacion_bancaria", "1_Entrada")
    candidatos = [
        get_path("conciliacion_bancaria", f"1_Entrada/{slug}"),
        dir_entrada / banco.lower(),
        dir_entrada / banco,
        dir_entrada,
    ]
    validos: List[Path] = []
    vistos = set()
    for d in candidatos:
        if d.exists():
            clave = str(d.resolve()).lower()
            if clave not in vistos:
                vistos.add(clave)
                validos.append(d)
    return validos


def extraer_periodo_de_nombre(nombre: str) -> Optional[str]:
    """
    Intenta extraer el período en formato YYYY-MM a partir del nombre del archivo.
    Soporta '2026-08', '2026_08', '202608', o 'agosto' con año o año por defecto.
    """
    nom_norm = _normalizar_texto(nombre)

    # 1. Patrón YYYY MM (ej. 2026 08)
    m = re.search(r"\b(20\d\d)\s*(0[1-9]|1[0-2])\b", nom_norm)
    if m:
        return f"{m.group(1)}-{m.group(2)}"

    # 2. Patrón MM YYYY (ej. 08 2026)
    m = re.search(r"\b(0[1-9]|1[0-2])\s*(20\d\d)\b", nom_norm)
    if m:
        return f"{m.group(2)}-{m.group(1)}"

    # 3. Mes en texto y año de 4 dígitos (ej. agosto 2026 o 2026 agosto)
    for mes_nombre, mm in MESES_ES.items():
        if re.search(rf"\b{mes_nombre}\b", nom_norm):
            m_anio = re.search(r"\b(20\d\d)\b", nom_norm)
            anio = m_anio.group(1) if m_anio else "2026"
            return f"{anio}-{mm}"

    return None


def es_archivo_erp(path: Path) -> bool:
    """Determina si un archivo corresponde al extracto/mayor del ERP."""
    if path.name.startswith("~$") or path.suffix.lower() not in [".xlsx", ".xls", ".ods", ".csv"]:
        return False
    nom_norm = _normalizar_texto(path.name)
    palabras_erp = obtener_palabras_clave_erp()
    return any(re.search(rf"\b{re.escape(kw)}\b", nom_norm) for kw in palabras_erp)


def es_archivo_banco(path: Path, nombre_banco: str) -> bool:
    """Determina si un archivo corresponde al extracto bancario oficial."""
    if path.name.startswith("~$"):
        return False

    extensiones = _obtener_extensiones_validas(nombre_banco)
    if path.suffix.lower() not in extensiones:
        return False

    banco_norm = _normalizar_texto(nombre_banco)
    slug_norm = _normalizar_texto(_resolver_slug_banco(nombre_banco))
    nom_norm = _normalizar_texto(path.name)

    # Si contiene palabras clave del ERP, no es extracto de banco
    palabras_erp = obtener_palabras_clave_erp()
    if any(re.search(rf"\b{re.escape(kw)}\b", nom_norm) for kw in palabras_erp):
        return False

    # Palabras clave de banco (genéricas + nombre + slug)
    palabras = list(dict.fromkeys(PALABRAS_CLAVE_BANCO + [banco_norm, slug_norm]))
    return any(kw and re.search(rf"\b{re.escape(kw)}\b", nom_norm) for kw in palabras)


def buscar_archivos_conciliacion(
    banco: str = "Galicia",
    periodo_solicitado: Optional[str] = None,
) -> Tuple[Path, Path, str]:
    """
    Busca los insumos del ERP y del Banco aplicando heurística flexible.

    Args:
        banco: Nombre del banco (ej. 'Galicia', 'Comafi', 'Macro', 'Nacion').
        periodo_solicitado: Período esperado en formato 'YYYY-MM' o nombre de mes (opcional).

    Returns:
        Tupla con (path_erp, path_banco, periodo_detectado).

    Raises:
        FileNotFoundError: Si no se localiza alguno de los dos insumos requeridos.
    """
    erp_nom = _nombre_erp()
    directorios_validos = _resolver_directorios_busqueda(banco)
    if not directorios_validos:
        esperada = get_path("conciliacion_bancaria", f"1_Entrada/{banco.lower()}")
        raise FileNotFoundError(
            f"[ERROR] No existe ninguna carpeta de entrada para '{banco}'. "
            f"Se esperaba '{esperada}'."
        )

    # Normalizar período solicitado si vino especificado
    periodo_filtro = None
    if periodo_solicitado:
        periodo_filtro = extraer_periodo_de_nombre(periodo_solicitado) or periodo_solicitado.strip().replace("_", "-")

    archivos_erp: List[Path] = []
    archivos_banco: List[Path] = []
    todos_los_archivos: List[Path] = []

    for d in directorios_validos:
        for f in d.iterdir():
            if f.is_file() and not f.name.startswith("~$") and f.suffix.lower() in [".xlsx", ".xls", ".ods", ".csv"]:
                todos_los_archivos.append(f)
                if es_archivo_erp(f):
                    archivos_erp.append(f)
                elif es_archivo_banco(f, banco):
                    archivos_banco.append(f)

    # Deduplicar preservando orden
    archivos_erp = list(dict.fromkeys(archivos_erp))
    archivos_banco = list(dict.fromkeys(archivos_banco))

    # Fallback inteligente: si hay 2 o 3 archivos y uno es del ERP, pero banco no matcheó por palabra clave
    extensiones_banco = _obtener_extensiones_validas(banco)
    if archivos_erp and not archivos_banco:
        for f in todos_los_archivos:
            if f not in archivos_erp and f.suffix.lower() in extensiones_banco:
                archivos_banco.append(f)

    # Filtrar por período si se especificó
    if periodo_filtro:
        erp_filtrados = [f for f in archivos_erp if extraer_periodo_de_nombre(f.name) == periodo_filtro]
        banco_filtrados = [f for f in archivos_banco if extraer_periodo_de_nombre(f.name) == periodo_filtro]
        if erp_filtrados:
            archivos_erp = erp_filtrados
        if banco_filtrados:
            archivos_banco = banco_filtrados

    if not archivos_erp and not archivos_banco:
        archivos_disp = [f.name for f in todos_los_archivos]
        raise FileNotFoundError(
            f"[ERROR] No se encontraron archivos para {banco} (Período: {periodo_solicitado or 'cualquiera'}).\n"
            f"Archivos encontrados en la carpeta: {archivos_disp}"
        )

    if not archivos_erp:
        archivos_disp = [f.name for f in todos_los_archivos]
        raise FileNotFoundError(
            f"[ERROR] No se encontró el archivo de {erp_nom.upper()} para {banco}.\n"
            f"Archivos disponibles: {archivos_disp}"
        )

    if not archivos_banco:
        archivos_disp = [f.name for f in todos_los_archivos]
        exts_txt = ", ".join(extensiones_banco)
        raise FileNotFoundError(
            f"[ERROR] No se encontró el archivo de BANCO oficial ({exts_txt}) para {banco}.\n"
            f"Archivos disponibles: {archivos_disp}"
        )

    path_erp = archivos_erp[0]
    path_banco = archivos_banco[0]

    # Determinar período resultante
    periodo_det = (
        extraer_periodo_de_nombre(path_erp.name)
        or extraer_periodo_de_nombre(path_banco.name)
        or periodo_filtro
        or "2026-08"
    )

    return path_erp, path_banco, periodo_det


def buscar_pdf_resumen(
    banco: str = "Galicia",
    periodo_solicitado: Optional[str] = None,
) -> Optional[Path]:
    """
    Busca si existe un archivo PDF de resumen oficial de cuenta para el banco y período especificados.

    Returns:
        Path al archivo PDF si se encuentra, o None si no existe.
    """
    directorios_validos = _resolver_directorios_busqueda(banco)
    if not directorios_validos:
        return None

    periodo_filtro = None
    if periodo_solicitado:
        periodo_filtro = extraer_periodo_de_nombre(periodo_solicitado) or periodo_solicitado.strip().replace("_", "-")

    banco_norm = _normalizar_texto(banco)
    candidatos_pdf: List[Path] = []

    for d in directorios_validos:
        for f in d.iterdir():
            if f.is_file() and not f.name.startswith("~$") and f.suffix.lower() == ".pdf":
                nom_norm = _normalizar_texto(f.name)
                # Coincide si el nombre contiene el banco o si está en la subcarpeta del banco
                if banco_norm in nom_norm or d.name.lower() == banco_norm:
                    candidatos_pdf.append(f)

    if not candidatos_pdf:
        return None

    # Deduplicar preservando orden
    candidatos_pdf = list(dict.fromkeys(candidatos_pdf))

    # Filtrar por período si vino especificado
    if periodo_filtro:
        cands_per = [f for f in candidatos_pdf if extraer_periodo_de_nombre(f.name) == periodo_filtro]
        if cands_per:
            return cands_per[0]

    return candidatos_pdf[0]


if __name__ == "__main__":
    print("Probando conciliacion_bancaria.tool_buscador...")
    try:
        erp_path, banco_path, per = buscar_archivos_conciliacion("Galicia")
        print(f"{_nombre_erp().upper()} detectado: {erp_path.name} ({erp_path})")
        print(f"BANCO detectado: {banco_path.name} ({banco_path})")
        print(f"Periodo detectado: {per}")
    except Exception as e:
        print(f"Error: {e}")
