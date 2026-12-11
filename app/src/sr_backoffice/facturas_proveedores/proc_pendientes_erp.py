"""
facturas_proveedores/proc_pendientes_erp.py
Determina qué facturas de proveedores del índice aún NO están cargadas en el ERP.

Fuentes:
  A) Cruce automático contra Subdiarios de Compras del ERP (get_path("subdiarios_iva", "1_Entrada/erp")),
     reutilizando core.erp_compras.leer_erp (DRY).
  B) Registro manual persistente (_cache/prov_estado_carga_erp.json).
Pendiente = presente en índice, no cruzado con el ERP y no marcado manualmente.

Clave de cruce (el ERP no trae CAE): (CUIT dígitos, Tipo canónico, PV int, Número int).
Indice_Facturas_Proveedores.xlsx es SOLO LECTURA.
"""

from __future__ import annotations

import json
import re
import sys
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple, Union

import openpyxl

from sr_backoffice.core.comprobantes import normalizar_tipo_erp
from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.erp_compras import leer_erp
from sr_backoffice.core.paths import get_external_path, get_path

Clave = Tuple[str, str, int, int]

EXTENSIONES_ERP = (".xls", ".xlsx")
# Archivos del directorio ERP que no son subdiarios de compras ERP
_EXCLUIR_NOMBRE = ("arca", "comprobantes", "venta")


def _nombre_erp() -> str:
    try:
        nombre = str(get_erp_config().get("nombre", "ERP") or "").strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def _default_path_indice() -> Path:
    return get_external_path("PROV_ARCHIVE_DIR") / "Indice_Facturas_Proveedores.xlsx"


def _default_dir_erp() -> Path:
    return get_path("subdiarios_iva", "1_Entrada/erp")


def _default_path_estado() -> Path:
    return get_path("facturas_proveedores", "_cache/prov_estado_carga_erp.json")


def _default_path_lote_actual() -> Path:
    return get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Lote_Actual.xlsx")


def _default_path_pendientes() -> Path:
    return get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Pendientes_ERP.xlsx")


def _dec(val: Any) -> Decimal:
    if val is None or val == "":
        return Decimal("0.00")
    try:
        return Decimal(str(val)).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        return Decimal("0.00")


def _solo_digitos(val: Any) -> str:
    return re.sub(r"\D", "", str(val or ""))


def _to_int(val: Any) -> int:
    d = _solo_digitos(val)
    return int(d) if d else 0


def _obtener_valor_tipo(reg: Dict[str, Any]) -> Any:
    """Obtiene el tipo de comprobante soportando headers neutros y configurados por ERP."""
    erp_nombre = _nombre_erp()
    for clave in (f"Tipo {erp_nombre}", "Tipo ERP", "Tipo", "Tipo Comprobante"):
        val = reg.get(clave)
        if val:
            return val
    for k, v in reg.items():
        if v and str(k).strip().lower().startswith("tipo "):
            return v
    return None


def _obtener_valor_comprobante(reg: Dict[str, Any]) -> str:
    """Obtiene el comprobante formateado soportando headers neutros y configurados por ERP."""
    erp_nombre = _nombre_erp()
    for clave in (f"Comprobante {erp_nombre}", "Comprobante ERP", "Comprobante"):
        val = reg.get(clave)
        if val:
            return str(val)
    for k, v in reg.items():
        if v and str(k).strip().lower().startswith("comprobante "):
            return str(v)
    return ""


def construir_clave(cuit: Any, tipo_erp: Any, pv: Any, numero: Any) -> Clave:
    """Clave normalizada (sin CAE). `tipo_erp` es el prefijo ERP (FACPA, N/C P...)."""
    tipo = normalizar_tipo_erp(tipo_erp)
    return (_solo_digitos(cuit), tipo, _to_int(pv), _to_int(numero))


def clave_a_str(clave: Clave) -> str:
    return f"{clave[0]}|{clave[1]}|{clave[2]}|{clave[3]}"


def str_a_clave(s: str) -> Clave:
    c, t, pv, n = s.split("|")
    return (c, t, int(pv), int(n))


# ----------------------------------------------------------------------
# ÍNDICE (solo lectura)
# ----------------------------------------------------------------------
def cargar_indice(path_indice: Optional[Union[str, Path]] = None) -> List[Dict[str, Any]]:
    """Lee el índice maestro en modo solo lectura. Devuelve registros con 'clave'."""
    p = Path(path_indice) if path_indice is not None else _default_path_indice()
    if not p.exists():
        return []
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    try:
        ws = wb.active
        filas = ws.iter_rows(values_only=True)
        try:
            header = [str(h or "").strip() for h in next(filas)]
        except StopIteration:
            return []
        registros: List[Dict[str, Any]] = []
        vistos: Set[Tuple[Any, ...]] = set()
        for fila in filas:
            if not fila or all(c is None for c in fila):
                continue
            r = dict(zip(header, fila))
            cuit = r.get("CUIT Proveedor")
            tipo = _obtener_valor_tipo(r)
            if not cuit or not tipo:
                continue
            clave = construir_clave(cuit, tipo, r.get("Pto Venta"), r.get("Nro Comprobante"))
            # Invariante Capa 1: dedupe por (PV, Tipo, Número, CAE)
            ident = (clave[2], clave[1], clave[3], str(r.get("C.A.E.") or "").strip())
            if ident in vistos:
                continue
            vistos.add(ident)
            r["clave"] = clave
            registros.append(r)
        return registros
    finally:
        wb.close()


# ----------------------------------------------------------------------
# ERP
# ----------------------------------------------------------------------
def listar_subdiarios_erp(dir_erp: Optional[Union[str, Path]] = None) -> List[Path]:
    d = Path(dir_erp) if dir_erp is not None else _default_dir_erp()
    if not d.exists():
        return []
    return sorted(
        f for f in d.rglob("*")
        if f.is_file() and f.suffix.lower() in EXTENSIONES_ERP
        and not f.name.startswith("~$")
        and not any(x in f.name.lower() for x in _EXCLUIR_NOMBRE)
    )


def fecha_subdiario_mas_reciente(dir_erp: Optional[Union[str, Path]] = None) -> Optional[datetime]:
    """Fecha de modificación del subdiario ERP más reciente (para el warning de la GUI)."""
    archivos = listar_subdiarios_erp(dir_erp)
    if not archivos:
        return None
    return datetime.fromtimestamp(max(f.stat().st_mtime for f in archivos))


def cargar_claves_erp(
    dir_erp: Optional[Union[str, Path]] = None,
    verbose: bool = True,
) -> Set[Clave]:
    """Parsea todos los subdiarios ERP vía core.erp_compras.leer_erp y devuelve el set de claves."""
    erp_nombre = _nombre_erp()
    claves: Set[Clave] = set()
    archivos = listar_subdiarios_erp(dir_erp)
    total = 0
    for f in archivos:
        try:
            filas = leer_erp(f)
        except Exception as exc:
            print(f"  [AVISO {erp_nombre}] No se pudo leer {f.name}: {exc}")
            continue
        total += len(filas)
        for a in filas:
            claves.add((_solo_digitos(a["cuit"]), a["tipo_canonico"], int(a["pv"]), int(a["num"])))
        if verbose:
            print(f"  [{erp_nombre}] {f.name}: {len(filas)} comprobantes parseados.")
    if verbose:
        print(f"  [{erp_nombre}] Total: {total} comprobantes en {len(archivos)} archivo(s); {len(claves)} claves únicas.")
    if total == 0:
        print(
            f"  [ALERTA {erp_nombre}] 0 comprobantes parseados de {erp_nombre}: el cruce no es confiable "
            "(¿falta exportar el subdiario o cambió el formato?)."
        )
    return claves


# ----------------------------------------------------------------------
# REGISTRO MANUAL
# ----------------------------------------------------------------------
def cargar_estado_manual(path: Optional[Union[str, Path]] = None) -> Dict[str, str]:
    """{clave_str: fecha_marcado ISO}."""
    p = Path(path) if path is not None else _default_path_estado()
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        return dict(data.get("cargados", {}))
    except (ValueError, OSError):
        print(f"  [AVISO] Registro manual ilegible: {p.name}; se ignora.")
        return {}


def _guardar_estado(estado: Dict[str, str], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = {"version": 1, "cargados": dict(sorted(estado.items()))}
    try:
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    except PermissionError:
        print(f"[ALERTA] No se pudo escribir {path.name}: archivo bloqueado. Cierre la aplicación que lo usa.")
        raise


def marcar_como_cargado(
    claves: Iterable[Clave],
    path: Optional[Union[str, Path]] = None,
) -> int:
    """Marca claves como cargadas en el ERP. Devuelve cuántas son nuevas."""
    p = Path(path) if path is not None else _default_path_estado()
    estado = cargar_estado_manual(p)
    ahora = datetime.now().isoformat(timespec="seconds")
    nuevas = 0
    for c in claves:
        k = clave_a_str(c)
        if k not in estado:
            estado[k] = ahora
            nuevas += 1
    _guardar_estado(estado, p)
    return nuevas


def desmarcar_como_cargado(
    claves: Iterable[Clave],
    path: Optional[Union[str, Path]] = None,
) -> int:
    """Remueve claves del registro manual para que vuelvan a considerarse pendientes."""
    p = Path(path) if path is not None else _default_path_estado()
    estado = cargar_estado_manual(p)
    removidas = 0
    for c in claves:
        k = clave_a_str(c)
        if k in estado:
            del estado[k]
            removidas += 1
    if removidas > 0:
        _guardar_estado(estado, p)
    return removidas


def buscar_comprobantes_por_terminos(
    terminos: Iterable[str],
    path_indice: Optional[Union[str, Path]] = None,
) -> List[Dict[str, Any]]:
    """Busca en el índice registros que coincidan con los términos (números, comprobante o archivo)."""
    indice = cargar_indice(path_indice)
    terms_clean = [re.sub(r"[^\w]", "", str(t).upper()) for t in terminos if str(t).strip()]
    if not terms_clean:
        return []

    coincidencias: List[Dict[str, Any]] = []
    vistos: Set[Tuple[Any, ...]] = set()

    for r in indice:
        comp = re.sub(r"[^\w]", "", _obtener_valor_comprobante(r).upper())
        nro = re.sub(r"[^\w]", "", str(r.get("Nro Comprobante") or "").upper())
        pv = re.sub(r"[^\w]", "", str(r.get("Pto Venta") or "").upper())
        pv_nro = f"{pv}{nro}"
        arch = re.sub(r"[^\w]", "", str(r.get("Archivo Renombrado") or "").upper())

        for t in terms_clean:
            if (len(t) >= 4 and (t in comp or t in nro or t in pv_nro or t in arch)) or (t == nro or t == pv_nro):
                ident = r.get("clave")
                if ident not in vistos:
                    vistos.add(ident)
                    coincidencias.append(r)
                break

    return coincidencias


def marcar_comprobantes_por_terminos(
    terminos: Iterable[str],
    path_indice: Optional[Union[str, Path]] = None,
    path_estado: Optional[Union[str, Path]] = None,
) -> Tuple[int, List[Dict[str, Any]]]:
    """Busca comprobantes por términos y los marca en el registro manual."""
    encontrados = buscar_comprobantes_por_terminos(terminos, path_indice=path_indice)
    if not encontrados:
        return 0, []
    claves = [r["clave"] for r in encontrados]
    nuevas = marcar_como_cargado(claves, path=path_estado)
    return nuevas, encontrados


def marcar_lote_actual(
    path_lote: Optional[Union[str, Path]] = None,
    path: Optional[Union[str, Path]] = None,
) -> int:
    """Marca como cargados todos los comprobantes del Lote Actual."""
    p_lote = Path(path_lote) if path_lote is not None else _default_path_lote_actual()
    regs = cargar_indice(p_lote)
    return marcar_como_cargado([r["clave"] for r in regs], path=path)


# ----------------------------------------------------------------------
# CRUCE
# ----------------------------------------------------------------------
def calcular_pendientes(
    path_indice: Optional[Union[str, Path]] = None,
    dir_erp: Optional[Union[str, Path]] = None,
    path_estado: Optional[Union[str, Path]] = None,
    verbose: bool = True,
) -> List[Dict[str, Any]]:
    """Registros del índice no cargados en el ERP (ni marcados manualmente)."""
    erp_nombre = _nombre_erp()
    indice = cargar_indice(path_indice)
    claves_erp = cargar_claves_erp(dir_erp, verbose=verbose)
    manual = cargar_estado_manual(path_estado)
    pendientes: List[Dict[str, Any]] = []
    for r in indice:
        k = clave_a_str(r["clave"])
        if r["clave"] in claves_erp or k in manual:
            continue
        r = dict(r)
        r["Estado"] = "Pendiente de carga"
        pendientes.append(r)
    if verbose:
        print(f"  [PENDIENTES] Índice: {len(indice)} | Pendientes en {erp_nombre}: {len(pendientes)}")
    return pendientes


if __name__ == "__main__":
    from sr_backoffice.facturas_proveedores.out_excel_facturas import generar_excel_pendientes_erp

    if "--marcar" in sys.argv:
        idx = sys.argv.index("--marcar")
        terminos = sys.argv[idx + 1 :]
        if not terminos:
            print("Uso: python proc_pendientes_erp.py --marcar <termino1> <termino2> ...")
            sys.exit(1)
        nuevos, encontradas = marcar_comprobantes_por_terminos(terminos)
        print(f"Marcados: {nuevos} nuevos de {len(encontradas)} encontrados.")
        pend = calcular_pendientes()
        generar_excel_pendientes_erp(pend, _default_path_pendientes())
        print(f"Excel de pendientes actualizado. Restantes: {len(pend)}")
    elif "--desmarcar" in sys.argv:
        idx = sys.argv.index("--desmarcar")
        terminos = sys.argv[idx + 1 :]
        if not terminos:
            print("Uso: python proc_pendientes_erp.py --desmarcar <termino1> <termino2> ...")
            sys.exit(1)
        encontradas = buscar_comprobantes_por_terminos(terminos)
        removidos = desmarcar_como_cargado([r["clave"] for r in encontradas])
        print(f"Desmarcados: {removidos} comprobante(s).")
        pend = calcular_pendientes()
        generar_excel_pendientes_erp(pend, _default_path_pendientes())
        print(f"Excel de pendientes actualizado. Restantes: {len(pend)}")
    elif "--test" in sys.argv:
        for x in calcular_pendientes():
            print(_obtener_valor_comprobante(x), x["Total Factura"])
    else:
        print(f"Pendientes: {len(calcular_pendientes())}")
