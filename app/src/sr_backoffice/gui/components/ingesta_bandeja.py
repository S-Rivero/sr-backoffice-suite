"""
SR BackOffice Suite — Motor de Bandeja Global de Ingesta (`00_Ingesta_Global/`).

Funciones puras y testeables (100% aislables en `tmp_path`):
- `escanear_bandeja_global()`: lista archivos listos para ingesta ignorando
  temporales de Office (`~$*`), descargas incompletas (`.crdownload`, `.part`, `.tmp`)
  y archivos ocultos/sistema.
- `contar_pendientes_bandeja_global()`: conteo liviano para badge de sidebar y banner.
- `procesar_lote_bandeja_global()`: guarda únicamente ítems con `valido=True` y,
  si `mover_origen=True`, elimina el archivo origen de la bandeja **solo después**
  de confirmar la escritura exitosa en destino (dejando intactos los omitidos).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, List, Optional, Sequence, Tuple

from sr_backoffice.core.paths import get_ingesta_global_dir
from sr_backoffice.gui.components.upload_modal import guardar_bytes_ingesta

_EXTENSIONES_TEMPORALES = frozenset({".tmp", ".crdownload", ".part", ".download", ".partial"})
_NOMBRES_IGNORADOS = frozenset({"thumbs.db", "desktop.ini", ".ds_store", ".gitkeep"})


def _es_archivo_bandeja_valido(p: Path) -> bool:
    """Devuelve True si `p` es un archivo real listo para ingestar."""
    if not p.is_file():
        return False
    nom = p.name
    nom_l = nom.lower()
    if nom.startswith("~$") or nom.startswith(".") or nom_l in _NOMBRES_IGNORADOS:
        return False
    if p.suffix.lower() in _EXTENSIONES_TEMPORALES:
        return False
    return True


def escanear_bandeja_global(
    bandeja_dir: Optional[Path] = None,
    extensiones: Optional[Sequence[str]] = None,
) -> List[Path]:
    """
    Escanea el primer nivel de la Bandeja Global (`00_Ingesta_Global/` o `bandeja_dir`)
    y retorna los archivos listos para ingesta ordenados por fecha de modificación descendente.
    """
    raiz = Path(bandeja_dir) if bandeja_dir is not None else get_ingesta_global_dir(crear=False)
    if not raiz.exists() or not raiz.is_dir():
        return []

    exts_norm: set[str] = set()
    if extensiones:
        for ext in extensiones:
            e_txt = str(ext).strip().lower()
            if e_txt and not e_txt.startswith("."):
                e_txt = f".{e_txt}"
            if e_txt:
                exts_norm.add(e_txt)

    candidatos: List[Tuple[float, str, Path]] = []
    try:
        iterador = list(raiz.iterdir())
    except Exception:
        return []

    for item in iterador:
        if not _es_archivo_bandeja_valido(item):
            continue
        if exts_norm and item.suffix.lower() not in exts_norm:
            continue
        try:
            mtime = float(item.stat().st_mtime)
        except Exception:
            mtime = 0.0
        candidatos.append((mtime, item.name.lower(), item))

    candidatos.sort(key=lambda t: (-t[0], t[1]))
    return [p for _, _, p in candidatos]


def contar_pendientes_bandeja_global(bandeja_dir: Optional[Path] = None) -> int:
    """Cuenta los archivos pendientes en la Bandeja Global sin leer su contenido."""
    return len(escanear_bandeja_global(bandeja_dir=bandeja_dir))


def procesar_lote_bandeja_global(
    items: Sequence[Tuple[str, bytes, Any, Optional[Path]]],
    reemplazar: bool = True,
    mover_origen: bool = True,
) -> Tuple[List[Path], List[str], List[Path]]:
    """
    Procesa un lote mixto (archivos Drag & Drop y/o importados desde la Bandeja Global).

    Parámetros:
    - `items`: secuencia de `(nombre_original, contenido_bytes, resolucion, origen_path_opcional)`.
    - `reemplazar`: política de colisión en destino (`True` sobrescribe, `False` agrega `_2`, `_3`...).
    - `mover_origen`: si es `True`, elimina `origen_path` tras escribir con éxito el destino.

    Retorna `(rutas_guardadas, nombres_omitidos, origenes_eliminados)`.
    """
    guardados: List[Path] = []
    omitidos: List[str] = []
    origenes_eliminados: List[Path] = []

    for nombre_orig, data, res, origen_path in items:
        if not bool(getattr(res, "valido", False)):
            omitidos.append(str(nombre_orig))
            continue

        ruta_out = guardar_bytes_ingesta(
            contenido=data,
            destino_dir=Path(res.destino_dir),
            nombre_original=nombre_orig,
            prefijo_fijo=getattr(res, "prefijo_fijo", None),
            comentario_adicional="",
            reemplazar=reemplazar,
        )
        guardados.append(ruta_out)

        if mover_origen and origen_path is not None:
            p_orig = Path(origen_path)
            try:
                if p_orig.exists() and p_orig.is_file() and p_orig.resolve() != ruta_out.resolve():
                    p_orig.unlink()
                    origenes_eliminados.append(p_orig)
            except Exception:
                pass

    return guardados, omitidos, origenes_eliminados
