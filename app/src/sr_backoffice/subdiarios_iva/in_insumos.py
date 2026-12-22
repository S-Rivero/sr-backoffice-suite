"""
subdiarios_iva/in_insumos.py
Capa unificada de descubrimiento y lectura de insumos (ARCA y ERP) para
Conciliación de Subdiarios IVA (Compras y Ventas).

Características:
- Búsqueda recursiva (`rglob`) en `1_Entrada/erp/` y `1_Entrada/arca/` (soporta raíz y subcarpetas por año).
- Soporte nativo para `.xlsx`, `.xls` y `.csv` (autodetección de delimitador y encoding).
- Tolerancia a formatos históricos de período (`2026 07`, `2026_07`, `2026-07`, `07_2026`, `202607`, `<Emisor>_<Tipo>_AAAA_MM`).
- Precisión contable exacta en `Decimal` (`ROUND_HALF_UP` al centavo vía `core.decimal_utils`).
- Conversión automática de moneda extranjera usando `Tipo Cambio` de ARCA como fuente de verdad.
- Deducción automática de `otros_tributos = total - (neto + no_grav + exento + iva)`.
"""

from __future__ import annotations

import csv
import re
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Sequence, Tuple, Union

import openpyxl

from sr_backoffice.core.comprobantes import (
    familia_comprobante,
    normalizar_tipo_arca,
    normalizar_tipo_erp,
)
from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.decimal_utils import parse_decimal, redondear_moneda
from sr_backoffice.core.erp_compras import clean_cuit, leer_erp as leer_erp_compras_base, parse_erp_comp

TipoLibro = Literal["compras", "ventas"]
TipoFuente = Literal["erp", "arca"]

EXTENSIONES_SOPORTADAS = (".xlsx", ".xls", ".csv")
MONEDAS_ARS = {"", "$", "ARS", "PES", "PESO", "PESOS", "AR$"}
CERO = Decimal("0.00")


def erp_nombre_y_prefijos() -> Tuple[str, List[str]]:
    """Retorna `(nombre_erp, prefijos_upper)` desde la configuración declarativa de negocio."""
    erp_cfg = get_erp_config()
    nombre = str(erp_cfg.get("nombre") or "ERP").strip() or "ERP"
    raw_prefijos = erp_cfg.get("prefijos_archivo") or ["erp"]
    prefijos = [str(p).strip().upper() for p in raw_prefijos if str(p).strip()]
    if not prefijos:
        prefijos = ["ERP"]
    return nombre, prefijos


def _dec(valor: Any) -> Decimal:
    """Convierte a `Decimal` redondeado al centavo (`ROUND_HALF_UP`)."""
    return redondear_moneda(parse_decimal(valor, default=CERO))


def _norm_header(texto: Any) -> str:
    """Normaliza encabezados eliminando tildes, espacios redundantes y pasando a minúsculas."""
    s = str(texto or "").strip().lower()
    return (
        s.replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
        .replace("ü", "u")
    )


def extraer_periodo_de_nombre(nombre: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Extrae `(anio, mes)` del nombre de un archivo.
    Soporta: `AAAA MM`, `AAAA-MM`, `AAAA_MM`, `MM-AAAA`, `MM_AAAA`, `MM AAAA`,
    `AAAAMM` y `<Emisor>_<Compras/Ventas>_AAAA_MM`.
    """
    s = str(nombre or "")
    # 1. AAAA[-_ ]MM
    m = re.search(r"(?<!\d)(20\d{2})[\s_\-](0[1-9]|1[0-2])(?!\d)", s)
    if m:
        return m.group(1), m.group(2)
    # 2. MM[-_ ]AAAA
    m2 = re.search(r"(?<!\d)(0[1-9]|1[0-2])[\s_\-](20\d{2})(?!\d)", s)
    if m2:
        return m2.group(2), m2.group(1)
    # 3. AAAAMM compacto
    m3 = re.search(r"(?<!\d)(20\d{2})(0[1-9]|1[0-2])(?!\d)", s)
    if m3:
        return m3.group(1), m3.group(2)
    return None, None


def listar_periodos_en_rango(
    mes_desde: Union[str, int],
    anio_desde: Union[str, int],
    mes_hasta: Union[str, int],
    anio_hasta: Union[str, int],
) -> List[Tuple[str, str]]:
    """Retorna la lista cronológica de tuplas `(mes_zz, anio_str)` dentro del rango inclusive."""
    m_ini, a_ini = int(str(mes_desde)), int(str(anio_desde))
    m_fin, a_fin = int(str(mes_hasta)), int(str(anio_hasta))
    ini_idx = a_ini * 12 + (m_ini - 1)
    fin_idx = a_fin * 12 + (m_fin - 1)
    if ini_idx > fin_idx:
        return []
    salida: List[Tuple[str, str]] = []
    for idx in range(ini_idx, fin_idx + 1):
        anio_i, mes_0 = divmod(idx, 12)
        salida.append((str(mes_0 + 1).zfill(2), str(anio_i)))
    return salida


def _tags_periodo(mes: str, anio: str) -> Tuple[str, ...]:
    m = str(mes).zfill(2)
    a = str(anio).strip()
    return (
        f"{a} {m}",
        f"{a}-{m}",
        f"{a}_{m}",
        f"{m}-{a}",
        f"{m}_{a}",
        f"{m} {a}",
        f"{a}{m}",
    )


def _es_candidato_valido(
    f: Path,
    tipo: TipoLibro,
    fuente: TipoFuente,
    exclusiones_arca: Sequence[str],
) -> bool:
    if not f.is_file():
        return False
    if f.suffix.lower() not in EXTENSIONES_SOPORTADAS:
        return False
    name = f.name
    if name.startswith("~$") or name.startswith(".") or name.lower().startswith("resultado"):
        return False

    name_u = name.upper()

    if fuente == "erp":
        if "ARCA" in name_u:
            return False
        if tipo == "compras":
            return "COMPRA" in name_u and "VENTA" not in name_u
        return "COMPRA" not in name_u and ("VENTA" in name_u or "SUB" in name_u)

    # fuente == "arca"
    if any(p in name_u for p in exclusiones_arca) and "ARCA" not in name_u:
        return False
    if tipo == "compras":
        return ("COMPRA" in name_u or "RECIBID" in name_u) and "VENTA" not in name_u and "EMITID" not in name_u
    return ("VENTA" in name_u or "EMITID" in name_u) and "COMPRA" not in name_u and "RECIBID" not in name_u


def _ordenar_candidatos(
    archivos: List[Path],
    tipo: TipoLibro,
    fuente: TipoFuente,
    prefijos_erp: Sequence[str],
) -> List[Path]:
    ext_prioridad = {".xlsx": 0, ".csv": 1, ".xls": 2}

    def _key(f: Path) -> Tuple[Any, ...]:
        name_l = f.name.lower()
        name_u = f.name.upper()
        es_orig = "orig" in name_l
        ext_rank = ext_prioridad.get(f.suffix.lower(), 9)
        if fuente == "erp":
            no_prefijo = not any(p in name_u for p in prefijos_erp)
            if tipo == "ventas":
                if "libro" in name_l:
                    tipo_score = 0
                elif "subdiario" in name_l:
                    tipo_score = 2
                else:
                    tipo_score = 1
            else:
                tipo_score = 0
            return (es_orig, no_prefijo, tipo_score, ext_rank, name_l)
        return (es_orig, ext_rank, name_l)

    return sorted(archivos, key=_key)


def _coincide_periodo(f: Path, mes: str, anio: str) -> bool:
    tags = _tags_periodo(mes, anio)
    if any(t in f.name for t in tags):
        return True
    a_det, m_det = extraer_periodo_de_nombre(f.name)
    return a_det == str(anio).strip() and m_det == str(mes).zfill(2)


def buscar_archivo_individual(
    carpeta: Union[str, Path],
    tipo: TipoLibro,
    fuente: TipoFuente,
    mes: str,
    anio: str,
) -> Optional[Path]:
    """
    Busca recursivamente en `carpeta` el mejor archivo para `(tipo, fuente, mes, anio)`.
    Útil para el checklist vivo de la GUI sin duplicar reglas de descubrimiento.
    """
    raiz = Path(carpeta)
    if not raiz.exists() or not raiz.is_dir():
        return None
    erp_nombre, prefijos_erp = erp_nombre_y_prefijos()
    exclusiones_arca = list(set(prefijos_erp) | {erp_nombre.upper()})
    candidatos = [
        f for f in raiz.rglob("*")
        if _es_candidato_valido(f, tipo, fuente, exclusiones_arca)
        and _coincide_periodo(f, mes, anio)
    ]
    if not candidatos:
        return None
    return _ordenar_candidatos(candidatos, tipo, fuente, prefijos_erp)[0]


def buscar_insumos_subdiario(
    tipo: TipoLibro,
    dir_erp: Union[str, Path],
    dir_arca: Union[str, Path],
    mes: Optional[str] = None,
    anio: Optional[str] = None,
) -> Tuple[Optional[Path], Optional[Path], Optional[str], Optional[str]]:
    """
    Busca recursivamente los insumos de ERP y ARCA para Compras o Ventas.
    Retorna `(file_erp, file_arca, mes_str, anio_str)`.
    """
    erp_nombre, prefijos_erp = erp_nombre_y_prefijos()
    path_erp = Path(dir_erp)
    path_arca = Path(dir_arca)

    if not path_erp.exists():
        raise FileNotFoundError(f"No existe el directorio de {erp_nombre}: {path_erp}")
    if not path_arca.exists():
        raise FileNotFoundError(f"No existe el directorio de ARCA: {path_arca}")

    exclusiones_arca = list(set(prefijos_erp) | {erp_nombre.upper()})

    archivos_erp = _ordenar_candidatos(
        [f for f in path_erp.rglob("*") if _es_candidato_valido(f, tipo, "erp", exclusiones_arca)],
        tipo,
        "erp",
        prefijos_erp,
    )
    archivos_arca = _ordenar_candidatos(
        [f for f in path_arca.rglob("*") if _es_candidato_valido(f, tipo, "arca", exclusiones_arca)],
        tipo,
        "arca",
        prefijos_erp,
    )

    if not archivos_erp:
        print(f"[ERROR CRÍTICO] No se encontró ningún archivo de {tipo.title()} en {erp_nombre}: {path_erp}")
        return None, None, None, None
    if not archivos_arca:
        print(f"[ERROR CRÍTICO] No se encontró ningún archivo de {tipo.title()} en ARCA: {path_arca}")
        return None, None, None, None

    mes_str = str(mes).zfill(2) if mes else None
    anio_str = str(anio).strip() if anio else None

    if mes_str and anio_str:
        file_erp = next((f for f in archivos_erp if _coincide_periodo(f, mes_str, anio_str)), None)
        file_arca = next((f for f in archivos_arca if _coincide_periodo(f, mes_str, anio_str)), None)
        if not file_erp or not file_arca:
            print(f"\n[ERROR DE PERÍODO] No se encontraron ambos archivos ({tipo}) para el período {mes_str}/{anio_str}.")
            print(f"  - {erp_nombre}: {'ENCONTRADO (' + file_erp.name + ')' if file_erp else 'NO ENCONTRADO'}")
            print(f"  - ARCA: {'ENCONTRADO (' + file_arca.name + ')' if file_arca else 'NO ENCONTRADO'}")
            return None, None, mes_str, anio_str
        return file_erp, file_arca, mes_str, anio_str

    # Auto-detección del período común más reciente
    periodos_erp: Dict[Tuple[str, str], Path] = {}
    for f in archivos_erp:
        a, m = extraer_periodo_de_nombre(f.name)
        if a and m and (a, m) not in periodos_erp:
            periodos_erp[(a, m)] = f

    periodos_arca: Dict[Tuple[str, str], Path] = {}
    for f in archivos_arca:
        a, m = extraer_periodo_de_nombre(f.name)
        if a and m and (a, m) not in periodos_arca:
            periodos_arca[(a, m)] = f

    comunes = sorted(set(periodos_erp.keys()).intersection(periodos_arca.keys()), reverse=True)
    if comunes:
        anio_det, mes_det = comunes[0]
        return periodos_erp[(anio_det, mes_det)], periodos_arca[(anio_det, mes_det)], mes_det, anio_det

    file_erp = archivos_erp[0]
    file_arca = archivos_arca[0]
    a_er, m_er = extraer_periodo_de_nombre(file_erp.name)
    a_ar, m_ar = extraer_periodo_de_nombre(file_arca.name)
    return file_erp, file_arca, m_er or m_ar, a_er or a_ar


# ==============================================================================
# PARSEO DE FECHAS Y LECTURA MULTIFORMATO (.xlsx / .xls / .csv)
# ==============================================================================


def parsear_fecha(val: Any) -> Tuple[str, Optional[date], str]:
    """
    Normaliza una fecha a `(fecha_str 'DD/MM/YYYY', fecha_date, periodo 'YYYY-MM')`.
    Soporta `date`, `datetime`, serial numérico Excel y strings `DD/MM/YYYY`, `YYYY-MM-DD`, `DD-MM-YYYY`.
    """
    if val is None or val == "":
        return "", None, ""

    if isinstance(val, datetime):
        d = val.date()
        return d.strftime("%d/%m/%Y"), d, d.strftime("%Y-%m")
    if isinstance(val, date):
        return val.strftime("%d/%m/%Y"), val, val.strftime("%Y-%m")
    if isinstance(val, (int, float)) and not isinstance(val, bool) and val > 30000:
        d = (datetime(1899, 12, 30) + timedelta(days=int(val))).date()
        return d.strftime("%d/%m/%Y"), d, d.strftime("%Y-%m")

    texto = str(val).strip()
    if not texto:
        return "", None, ""
    token = texto.split(" ")[0].strip()

    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%y"):
        try:
            d = datetime.strptime(token, fmt).date()
            return d.strftime("%d/%m/%Y"), d, d.strftime("%Y-%m")
        except ValueError:
            continue

    return texto, None, ""


def _leer_csv_filas(file_path: Path) -> List[Tuple[Any, ...]]:
    """Lee un `.csv` detectando automáticamente encoding y delimitador (`;`, `,`, `\t`)."""
    raw_text: Optional[str] = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            raw_text = file_path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    if raw_text is None:
        raw_text = file_path.read_text(encoding="latin1", errors="replace")

    lineas = [ln for ln in raw_text.splitlines() if ln.strip()]
    if not lineas:
        return []

    muestra = "\n".join(lineas[:10])
    delimiter = ","
    try:
        dialect = csv.Sniffer().sniff(muestra, delimiters=";,\t")
        delimiter = dialect.delimiter
    except csv.Error:
        counts = {sep: sum(ln.count(sep) for ln in lineas[:5]) for sep in (";", ",", "\t")}
        delimiter = max(counts, key=lambda k: counts[k]) if max(counts.values()) > 0 else ","

    reader = csv.reader(raw_text.splitlines(), delimiter=delimiter)
    return [tuple(c.strip() if isinstance(c, str) else c for c in row) for row in reader]


def _leer_tabla_generica(file_path: Union[str, Path]) -> List[Tuple[Any, ...]]:
    """Lee filas brutas de un archivo `.xlsx`, `.xls` o `.csv`."""
    p = Path(file_path)
    ext = p.suffix.lower()
    if ext == ".csv":
        return _leer_csv_filas(p)
    if ext == ".xls":
        import pandas as pd

        try:
            df = pd.read_excel(p, engine="calamine", header=None).dropna(how="all")
        except Exception:
            df = pd.read_excel(p, header=None).dropna(how="all")
        return [tuple(None if pd.isna(v) else v for v in r) for r in df.values]

    wb = openpyxl.load_workbook(p, data_only=True)
    try:
        sheet = wb.active
        return list(sheet.iter_rows(values_only=True))
    finally:
        wb.close()


def _parse_int_seguro(val: Any) -> int:
    if val is None or val == "":
        return 0
    if isinstance(val, int) and not isinstance(val, bool):
        return val
    if isinstance(val, float):
        return int(val)
    digs = re.sub(r"\D", "", str(val).strip())
    return int(digs) if digs else 0


# ==============================================================================
# LECTORES UNIFICADOS ARCA Y ERP (100% DECIMAL)
# ==============================================================================


def leer_arca_unificado(
    file_path: Union[str, Path],
    tipo_libro: TipoLibro = "compras",
) -> List[Dict[str, Any]]:
    """
    Lector unificado de exportaciones ARCA (*Mis Comprobantes Recibidos / Emitidos*).
    Soporta `.xlsx`, `.xls` y `.csv`, conversión automática de moneda extranjera
    mediante `Tipo Cambio` de ARCA y cálculo exacto de `otros_tributos` en `Decimal`.
    """
    rows = _leer_tabla_generica(file_path)
    if not rows:
        return []

    header_idx = -1
    for i, r in enumerate(rows):
        if not r:
            continue
        r_str = [_norm_header(c) for c in r if c is not None and str(c).strip() != ""]
        if any("fecha" in c for c in r_str) and any("punto" in c or "tipo" in c for c in r_str):
            header_idx = i
            break
    if header_idx == -1:
        header_idx = 0

    headers_raw = [_norm_header(c) for c in rows[header_idx]]
    col_map: Dict[str, int] = {}
    for idx, h in enumerate(headers_raw):
        if not h:
            continue
        if "fecha" in h and "fecha" not in col_map:
            col_map["fecha"] = idx
        elif "tipo" in h and "doc" not in h and "cambio" not in h and "tipo" not in col_map:
            col_map["tipo"] = idx
        elif ("punto" in h or "pto" in h or h == "pv") and "pv" not in col_map:
            col_map["pv"] = idx
        elif (
            ("desde" in h or "numero" in h or "nro" in h)
            and "hasta" not in h
            and "doc" not in h
        ):
            if "num" not in col_map or "desde" in h:
                col_map["num"] = idx
        elif ("autorizacion" in h or "cae" in h) and "cae" not in col_map:
            col_map["cae"] = idx
        elif (
            "tipo" not in h
            and (
                "nro. doc" in h
                or "nro doc" in h
                or "doc. vendedor" in h
                or "doc. emisor" in h
                or "doc. receptor" in h
                or "doc. comprador" in h
                or "cuit" in h
                or "documento" in h
            )
            and "cuit" not in col_map
        ):
            col_map["cuit"] = idx
        elif (
            "denominacion" in h
            or "razon social" in h
            or "emisor" in h
            or "vendedor" in h
            or "proveedor" in h
            or "receptor" in h
            or "comprador" in h
        ) and "doc" not in h and "contraparte" not in col_map:
            col_map["contraparte"] = idx
        elif ("tipo cambio" in h or h == "tc") and "tipo_cambio" not in col_map:
            col_map["tipo_cambio"] = idx
        elif "moneda" in h and "moneda" not in col_map:
            col_map["moneda"] = idx
        elif "no grav" in h and "no_grav" not in col_map:
            col_map["no_grav"] = idx
        elif "exent" in h and "exento" not in col_map:
            col_map["exento"] = idx
        elif ("neto gravado" in h or "neto" in h) and "no grav" not in h and "neto" not in col_map:
            col_map["neto"] = idx
        elif ("iva" in h or "impuesto liquidado" in h) and "percep" not in h and "iva" not in col_map:
            col_map["iva"] = idx
        elif "total" in h and "total" not in col_map:
            col_map["total"] = idx

    arca_list: List[Dict[str, Any]] = []
    for row_idx, r in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        if not r or all(c is None or str(c).strip() == "" for c in r):
            continue

        def _get(key: str, default: Any = None) -> Any:
            idx_c = col_map.get(key)
            if idx_c is not None and idx_c < len(r):
                return r[idx_c]
            return default

        fecha_val = _get("fecha")
        tipo_val = _get("tipo")
        if fecha_val is None or str(fecha_val).strip() == "" or tipo_val is None or str(tipo_val).strip() == "":
            continue

        fecha_str, fecha_date, periodo_fecha = parsear_fecha(fecha_val)
        pv_int = _parse_int_seguro(_get("pv", 0))
        num_int = _parse_int_seguro(_get("num", 0))

        cuit_val = _get("cuit")
        cuit_clean = clean_cuit(cuit_val)
        if tipo_libro == "compras" and not cuit_clean:
            continue

        contraparte = str(_get("contraparte", "") or "").strip()
        if not contraparte and tipo_libro == "ventas":
            contraparte = "CONSUMIDOR FINAL"

        tipo_raw = str(tipo_val).strip()
        tipo_canonico = normalizar_tipo_arca(tipo_raw)
        familia = familia_comprobante(tipo_canonico)
        cae = str(_get("cae", "") or "").strip()

        moneda_raw = str(_get("moneda", "$") or "$").strip().upper()
        es_moneda_extranjera = moneda_raw not in MONEDAS_ARS
        tc_raw = parse_decimal(_get("tipo_cambio", "1"), default=Decimal("1"))
        if tc_raw <= Decimal("0"):
            tc_raw = Decimal("1")

        neto_orig = _dec(_get("neto", 0))
        no_grav_orig = _dec(_get("no_grav", 0))
        exento_orig = _dec(_get("exento", 0))
        iva_orig = _dec(_get("iva", 0))
        total_orig = _dec(_get("total", 0))

        if es_moneda_extranjera:
            neto = redondear_moneda(neto_orig * tc_raw)
            no_grav = redondear_moneda(no_grav_orig * tc_raw)
            exento = redondear_moneda(exento_orig * tc_raw)
            iva = redondear_moneda(iva_orig * tc_raw)
            total = redondear_moneda(total_orig * tc_raw)
        else:
            neto = neto_orig
            no_grav = no_grav_orig
            exento = exento_orig
            iva = iva_orig
            total = total_orig

        # Bloque único Otros (Percepciones + Retenciones + No Gravado + Exento + Sellos) = Total - Neto - IVA
        otros_tributos = redondear_moneda(total - neto - iva)

        arca_list.append({
            "row_excel": row_idx,
            "fecha": fecha_str,
            "fecha_date": fecha_date,
            "periodo_fecha": periodo_fecha,
            "tipo_raw": tipo_raw,
            "tipo_canonico": tipo_canonico,
            "familia": familia,
            "pv": pv_int,
            "num": num_int,
            "cae": cae,
            "cuit": cuit_clean,
            "contraparte": contraparte,
            "prov": contraparte,
            "cliente": contraparte,
            "moneda": moneda_raw or "$",
            "tipo_cambio": tc_raw,
            "es_moneda_extranjera": es_moneda_extranjera,
            "neto": neto,
            "no_grav": no_grav,
            "exento": exento,
            "iva": iva,
            "otros_tributos": otros_tributos,
            "total": total,
            "total_orig": total_orig,
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })

    return arca_list


def _leer_erp_compras_csv(file_path: Path) -> List[Dict[str, Any]]:
    """Lector de fallback para Subdiario de Compras ERP en formato `.csv`."""
    rows = _leer_csv_filas(file_path)
    out: List[Dict[str, Any]] = []
    for row_idx, r in enumerate(rows, start=1):
        if not r or len(r) < 11:
            continue
        if _norm_header(r[0]) == "fecha" or _norm_header(r[1]) == "comprobante":
            continue
        if not r[0] or not r[1] or not r[3]:
            continue
        fecha_str, fecha_date, periodo_fecha = parsear_fecha(r[0])
        comp_str, pfx_raw, tipo_canonico, pv, num = parse_erp_comp(r[1])
        cuit_clean = clean_cuit(r[3])
        prov = str(r[2] or "").strip()
        neto = _dec(r[4])
        iva = _dec(r[5])
        perc_iva = _dec(r[6])
        perc_iibb = _dec(r[7])
        ret_gcias = _dec(r[8])
        no_grav = _dec(r[9])
        total = _dec(r[10])
        cta_cte = str(r[11] or "").strip() if len(r) > 11 else ""
        percepciones_total = redondear_moneda(perc_iva + perc_iibb + ret_gcias)
        out.append({
            "row_excel": row_idx,
            "fecha": fecha_str,
            "fecha_date": fecha_date,
            "periodo_fecha": periodo_fecha,
            "comp_raw": comp_str,
            "pfx_raw": pfx_raw,
            "tipo_canonico": tipo_canonico,
            "familia": familia_comprobante(tipo_canonico),
            "pv": pv,
            "num": num,
            "cuit": cuit_clean,
            "contraparte": prov,
            "prov": prov,
            "cliente": prov,
            "neto": neto,
            "iva": iva,
            "perc_iva": perc_iva,
            "perc_iibb": perc_iibb,
            "ret_gcias": ret_gcias,
            "percepciones": percepciones_total,
            "percepciones_total": percepciones_total,
            "no_grav": no_grav,
            "exento": CERO,
            "total": total,
            "cta_cte": cta_cte,
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })
    return out


def leer_erp_unificado(
    file_path: Union[str, Path],
    tipo_libro: TipoLibro = "compras",
) -> List[Dict[str, Any]]:
    """
    Lector unificado de Subdiario / Libro IVA del ERP (Compras y Ventas).
    - Compras: reutiliza `core.erp_compras.leer_erp()` (`.xls`/`.xlsx`) o lector `.csv`,
      normalizando todos los importes a `Decimal` exacto (`ROUND_HALF_UP`).
    - Ventas: lee `.xls`, `.xlsx` o `.csv` con detección dinámica de cabeceras y fallback posicional.
    """
    p = Path(file_path)

    if tipo_libro == "compras":
        if p.suffix.lower() == ".csv":
            return _leer_erp_compras_csv(p)
        base_rows = leer_erp_compras_base(p)
        erp_list: List[Dict[str, Any]] = []
        for item in base_rows:
            fecha_str, fecha_date, periodo_fecha = parsear_fecha(item.get("fecha"))
            neto = _dec(item.get("neto"))
            iva = _dec(item.get("iva"))
            perc_iva = _dec(item.get("perc_iva"))
            perc_iibb = _dec(item.get("perc_iibb"))
            ret_gcias = _dec(item.get("ret_gcias"))
            no_grav = _dec(item.get("no_grav"))
            total = _dec(item.get("total"))
            # Bloque único simétrico Otros/Percepciones = Total - Neto - IVA
            # (agrupa Percepciones IVA/IIBB, Retenciones, No Gravado, Exento y Sellos)
            percepciones_total = redondear_moneda(total - neto - iva)
            tipo_canonico = str(item.get("tipo_canonico") or "DESCONOCIDO")
            prov = str(item.get("prov") or "").strip()
            erp_list.append({
                "row_excel": int(item.get("row_excel", 0)),
                "fecha": fecha_str,
                "fecha_date": fecha_date,
                "periodo_fecha": periodo_fecha,
                "comp_raw": str(item.get("comp_raw") or ""),
                "pfx_raw": str(item.get("pfx_raw") or ""),
                "tipo_canonico": tipo_canonico,
                "familia": familia_comprobante(tipo_canonico),
                "pv": int(item.get("pv", 0)),
                "num": int(item.get("num", 0)),
                "cuit": str(item.get("cuit") or ""),
                "contraparte": prov,
                "prov": prov,
                "cliente": prov,
                "neto": neto,
                "iva": iva,
                "perc_iva": perc_iva,
                "perc_iibb": perc_iibb,
                "ret_gcias": ret_gcias,
                "percepciones": percepciones_total,
                "percepciones_total": percepciones_total,
                "no_grav": no_grav,
                "exento": CERO,
                "total": total,
                "cta_cte": str(item.get("cta_cte") or ""),
                "matched": False,
                "match_method": None,
                "match_ref": None,
            })
        return erp_list

    # tipo_libro == "ventas"
    rows = _leer_tabla_generica(p)
    if not rows:
        return []

    # Detección dinámica de fila de cabeceras (opcional)
    header_idx = -1
    col_map: Dict[str, int] = {}
    percep_cols: List[int] = []
    for i, r in enumerate(rows[:15]):
        if not r:
            continue
        r_norm = [_norm_header(c) for c in r]
        if any("comprobante" in c for c in r_norm) and any("fecha" in c for c in r_norm):
            header_idx = i
            for idx, h in enumerate(r_norm):
                if not h:
                    continue
                h_nodot = h.replace(".", "").replace(" ", "")
                es_percep = (
                    "percep" in h
                    or "perc" in h_nodot
                    or h_nodot.startswith("periibb")
                    or h_nodot.startswith("periva")
                    or "otros" in h
                    or "tribut" in h
                )
                if "fecha" in h and "fecha" not in col_map:
                    col_map["fecha"] = idx
                elif "comprobante" in h and "comp" not in col_map:
                    col_map["comp"] = idx
                elif ("cliente" in h or "razon social" in h or "denominacion" in h) and "cliente" not in col_map:
                    col_map["cliente"] = idx
                elif ("cuit" in h or "doc" in h or "dni" in h) and "cuit" not in col_map:
                    col_map["cuit"] = idx
                elif es_percep:
                    percep_cols.append(idx)
                elif ("no grav" in h or "nogr" in h_nodot) and "no_grav" not in col_map:
                    col_map["no_grav"] = idx
                elif ("exent" in h or "exen" in h_nodot) and "exento" not in col_map:
                    col_map["exento"] = idx
                elif "neto" in h and "no grav" not in h and "neto" not in col_map:
                    col_map["neto"] = idx
                elif "iva" in h_nodot and "iva" not in col_map:
                    col_map["iva"] = idx
                elif "total" in h and "total" not in col_map:
                    col_map["total"] = idx
            break

    start_idx = header_idx + 1 if header_idx >= 0 else 0
    erp_ventas: List[Dict[str, Any]] = []

    for row_idx, r in enumerate(rows[start_idx:], start=start_idx + 1):
        if not r or all(c is None or str(c).strip() == "" for c in r):
            continue

        if col_map and "comp" in col_map and col_map["comp"] < len(r):
            comp_col = col_map["comp"]
            comp_raw_val = r[comp_col]
            if comp_raw_val is None or not re.search(r"\d+-\d+", str(comp_raw_val)):
                continue
            comp_raw = str(comp_raw_val).strip()

            def _getv(key: str, default: Any = None) -> Any:
                ic = col_map.get(key)
                if ic is not None and ic < len(r):
                    return r[ic]
                return default

            fecha_val = _getv("fecha", r[comp_col - 1] if comp_col > 0 else r[0])
            cliente_val = _getv("cliente")
            cuit_val = _getv("cuit", "")
            neto = _dec(_getv("neto", 0))
            iva = _dec(_getv("iva", 0))
            no_grav = _dec(_getv("no_grav", 0))
            exento = _dec(_getv("exento", 0))
            total = _dec(_getv("total", 0))
            percepciones = redondear_moneda(total - neto - iva)
        else:
            comp_col = None
            for i in range(min(5, len(r))):
                if r[i] is not None and re.search(r"\d+-\d+", str(r[i])):
                    comp_col = i
                    break
            if comp_col is None:
                continue
            comp_raw = str(r[comp_col]).strip()
            fecha_val = r[comp_col - 1] if comp_col > 0 else r[0]
            cliente_val = r[comp_col + 1] if len(r) > comp_col + 1 else None
            cuit_val = r[comp_col + 2] if len(r) > comp_col + 2 else ""
            neto = _dec(r[comp_col + 3] if len(r) > comp_col + 3 else 0)
            iva = _dec(r[comp_col + 4] if len(r) > comp_col + 4 else 0)
            no_grav = _dec(r[comp_col + 5] if len(r) > comp_col + 5 else 0)
            exento = _dec(r[comp_col + 6] if len(r) > comp_col + 6 else 0)
            percepciones = _dec(r[comp_col + 7] if len(r) > comp_col + 7 else 0)
            total = _dec(r[-1] if len(r) > comp_col + 7 else (r[comp_col + 8] if len(r) > comp_col + 8 else 0))

        m_num = re.search(r"(\d+)-(\d+)", comp_raw)
        if not m_num:
            continue
        pv = int(m_num.group(1))
        num = int(m_num.group(2))
        m_pfx = re.match(r"^(.*?)\s*(\d+-\d+)$", comp_raw)
        pfx_raw = m_pfx.group(1).strip().upper() if m_pfx else comp_raw.upper()

        tipo_canonico = normalizar_tipo_erp(pfx_raw)
        familia = familia_comprobante(tipo_canonico)
        fecha_str, fecha_date, periodo_fecha = parsear_fecha(fecha_val)
        cliente = str(cliente_val).strip() if cliente_val is not None and str(cliente_val).strip() else "CONSUMIDOR FINAL"
        cuit = clean_cuit(cuit_val)

        erp_ventas.append({
            "row_excel": row_idx,
            "fecha": fecha_str,
            "fecha_date": fecha_date,
            "periodo_fecha": periodo_fecha,
            "comp_raw": comp_raw,
            "pfx_raw": pfx_raw,
            "tipo_canonico": tipo_canonico,
            "familia": familia,
            "pv": pv,
            "num": num,
            "cuit": cuit,
            "contraparte": cliente,
            "prov": cliente,
            "cliente": cliente,
            "neto": neto,
            "iva": iva,
            "no_grav": no_grav,
            "exento": exento,
            "percepciones": percepciones,
            "percepciones_total": percepciones,
            "total": total,
            "matched": False,
            "match_method": None,
            "match_ref": None,
        })

    return erp_ventas
