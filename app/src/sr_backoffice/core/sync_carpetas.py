"""
SR BackOffice Suite — Sincronizador de Carpetas y Reordenamiento en Cascada
===========================================================================
Gestiona:
1. Creación del esqueleto de carpetas por módulo (`datos/`), `.module_meta.json`,
   `.gitkeep` (para réplica limpia en GitHub) y accesos directos `.lnk` en Windows.
2. Reordenamiento por **DESPLAZAMIENTO (insert & shift)**:
   - Ejemplo subir: 4 -> 2 desplaza (2->3, 3->4, 4->2).
   - Ejemplo bajar: 4 -> 7 desplaza (5->4, 6->5, 7->6, 4->7).
3. Renombrado físico seguro en disco en **2 fases** (`__tmp_sync_<slug>__` -> destino)
   con rollback automático ante bloqueos (`PermissionError`) para evitar colisiones.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_DIR_SRC = Path(__file__).resolve().parents[2]
if str(_DIR_SRC) not in sys.path:
    sys.path.insert(0, str(_DIR_SRC))

from sr_backoffice.core import paths

META_FILENAME = ".module_meta.json"
_CARACTERES_INVALIDOS_NOMBRE = tuple('\\/:*?"<>|')


def _validar_nombre_modulo(nuevo_nombre: str) -> str:
    """Valida que el nombre de carpeta del módulo no esté vacío ni tenga caracteres inválidos."""
    if not isinstance(nuevo_nombre, str):
        raise ValueError("El nombre del módulo debe ser texto.")
    limpio = nuevo_nombre.strip()
    if not limpio:
        raise ValueError("El nuevo nombre de carpeta no puede estar vacío.")
    if ".." in limpio:
        raise ValueError("El nuevo nombre de carpeta no puede contener '..'.")
    for ch in _CARACTERES_INVALIDOS_NOMBRE:
        if ch in limpio:
            raise ValueError(
                f"El nuevo nombre de carpeta contiene un carácter inválido: '{ch}'."
            )
    if limpio.endswith("."):
        raise ValueError("El nuevo nombre de carpeta no puede terminar con '.'.")
    return limpio


def _guardar_modulos_json(cfg: Dict[str, Any], config_path: Path) -> None:
    config_path.write_text(
        json.dumps(cfg, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )


def _set_hidden_windows(ruta: Path, hidden: bool) -> None:
    """Aplica o quita el atributo FILE_ATTRIBUTE_HIDDEN (0x02) en Windows sin fallar en otros SO."""
    if os.name != "nt" or not ruta.exists():
        return
    try:
        import ctypes

        FILE_ATTRIBUTE_HIDDEN = 0x02
        FILE_ATTRIBUTE_NORMAL = 0x80
        attrs = FILE_ATTRIBUTE_HIDDEN if hidden else FILE_ATTRIBUTE_NORMAL
        ctypes.windll.kernel32.SetFileAttributesW(str(ruta), attrs)
    except Exception:
        pass


def _escribir_meta(carpeta_modulo: Path, slug: str, info: Dict[str, Any]) -> None:
    meta_path = carpeta_modulo / META_FILENAME
    payload = {
        "slug": slug,
        "id": str(info["id"]),
        "nombre": str(info["nombre"]),
    }
    if meta_path.exists():
        _set_hidden_windows(meta_path, False)
    meta_path.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    _set_hidden_windows(meta_path, True)


def _descubrir_carpetas_por_slug(datos_root: Path) -> Dict[str, Path]:
    """Escanea `datos_root/*/.module_meta.json` y devuelve `{slug: ruta_fisica}`."""
    mapa: Dict[str, Path] = {}
    if not datos_root.exists():
        return mapa
    for item in datos_root.iterdir():
        if not item.is_dir():
            continue
        meta_file = item / META_FILENAME
        if meta_file.exists():
            try:
                data = json.loads(meta_file.read_text(encoding="utf-8"))
                slug = data.get("slug")
                if slug:
                    mapa[slug] = item
            except Exception:
                continue
    return mapa


def _crear_acceso_directo_windows(ruta_lnk: Path, destino: Path) -> bool:
    """Crea o actualiza un acceso directo `.lnk` en Windows apuntando a `destino`."""
    if os.name != "nt":
        return False
    destino.mkdir(parents=True, exist_ok=True)
    # Escapar comillas simples para PowerShell
    lnk_str = str(ruta_lnk).replace("'", "''")
    dst_str = str(destino).replace("'", "''")
    cmd = (
        "$wsh = New-Object -ComObject WScript.Shell; "
        f"$s = $wsh.CreateShortcut('{lnk_str}'); "
        f"$s.TargetPath = '{dst_str}'; "
        "$s.Save()"
    )
    res = subprocess.run(
        ["powershell", "-NoProfile", "-Command", cmd],
        capture_output=True,
        text=True,
        check=False,
    )
    return res.returncode == 0


def asegurar_estructura(
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
    crear_gitkeep: bool = True,
    crear_accesos: bool = True,
) -> List[Path]:
    """
    Asegura que existan todas las carpetas de módulos, subcarpetas, `.module_meta.json`,
    `.gitkeep` (opcional) y accesos directos `.lnk` configurados.
    """
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    datos_root = paths.get_datos_root(config_path=cfg_path, entorno_dir=entorno_dir)
    datos_root.mkdir(parents=True, exist_ok=True)

    creadas: List[Path] = []
    if crear_gitkeep:
        (datos_root / ".gitkeep").touch(exist_ok=True)

    # Carpetas auxiliares de datos (sistema técnico aislado, backups, archivo proveedores, golden master)
    sistema_dir = paths.get_sistema_dir(config_path=cfg_path, entorno_dir=entorno_dir)
    cache_root = sistema_dir / "_cache"
    aux_dirs = [sistema_dir, cache_root, datos_root / "99_Backups"]
    try:
        aux_dirs.append(paths.get_external_path("PROV_ARCHIVE_DIR", config_dir=entorno_dir))
    except KeyError:
        pass
    try:
        aux_dirs.append(paths.get_external_path("GOLDEN_MASTER_DIR", config_dir=entorno_dir))
    except KeyError:
        pass

    for d in aux_dirs:
        if not d.exists():
            d.mkdir(parents=True, exist_ok=True)
            creadas.append(d)

    patron = cfg.get("patron_carpeta", "{id}_{nombre}")
    for slug, info in cfg.get("modulos", {}).items():
        nombre_carpeta = paths.construir_nombre_carpeta(info, patron=patron)
        mod_dir = datos_root / nombre_carpeta
        if not mod_dir.exists():
            mod_dir.mkdir(parents=True, exist_ok=True)
            creadas.append(mod_dir)

        _escribir_meta(mod_dir, slug, info)

        cache_mod = cache_root / slug
        if not cache_mod.exists():
            cache_mod.mkdir(parents=True, exist_ok=True)
            creadas.append(cache_mod)

        for sub in info.get("subcarpetas", []):
            sub_path = mod_dir / Path(sub)
            if not sub_path.exists():
                sub_path.mkdir(parents=True, exist_ok=True)
                creadas.append(sub_path)

        if slug == "conciliacion_bancaria":
            from sr_backoffice.core import config_negocio

            cfg_dir_neg: Optional[Path] = None
            if (
                entorno_dir is not None
                and not os.environ.get(config_negocio.ENV_NEGOCIO_FILE, "").strip()
                and (Path(entorno_dir) / "negocio.json").exists()
            ):
                cfg_dir_neg = Path(entorno_dir)
            for entidad in config_negocio.get_bancos_entidades(
                solo_habilitadas=True,
                config_dir=cfg_dir_neg,
            ):
                ent_slug = str(entidad.get("slug", "")).strip().lower()
                if not ent_slug:
                    continue
                ent_path = mod_dir / "1_Entrada" / ent_slug
                if not ent_path.exists():
                    ent_path.mkdir(parents=True, exist_ok=True)
                    creadas.append(ent_path)

        if crear_accesos:
            for acc in info.get("accesos_directos", []):
                clave_ext = acc.get("clave_externa")
                nombre_lnk = acc.get("nombre")
                if clave_ext and nombre_lnk:
                    destino = paths.get_external_path(clave_ext, config_dir=entorno_dir)
                    ruta_lnk = mod_dir / nombre_lnk
                    ruta_lnk.parent.mkdir(parents=True, exist_ok=True)
                    _crear_acceso_directo_windows(ruta_lnk, destino)

    return creadas


def sincronizar_en_disco(
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
    dry_run: bool = False,
    crear_accesos: bool = True,
) -> List[Tuple[str, Path, Path]]:
    """
    Sincroniza los nombres físicos de las carpetas de `datos/` con `modulos.json`
    usando `.module_meta.json` y un renombrado seguro en 2 fases (cero colisiones).
    Devuelve la lista de renombres realizados: `[(slug, ruta_vieja, ruta_nueva)]`.
    """
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    datos_root = paths.get_datos_root(config_path=cfg_path, entorno_dir=entorno_dir)
    patron = cfg.get("patron_carpeta", "{id}_{nombre}")

    existentes = _descubrir_carpetas_por_slug(datos_root)
    plan: List[Tuple[str, Path, Path]] = []

    for slug, info in cfg.get("modulos", {}).items():
        destino = datos_root / paths.construir_nombre_carpeta(info, patron=patron)
        origen = existentes.get(slug)
        if origen and origen.resolve() != destino.resolve():
            plan.append((slug, origen, destino))

    if dry_run or not plan:
        return plan

    # Verificar que ningún destino ajeno (no incluido en el plan) colisione
    origenes_set = {orig.resolve() for _, orig, _ in plan}
    for slug, orig, dest in plan:
        if dest.exists() and dest.resolve() not in origenes_set:
            raise FileExistsError(
                f"[ERROR COLISIÓN] No se puede renombrar '{orig.name}' -> '{dest.name}' "
                f"porque '{dest.name}' ya existe y no pertenece al plan de sincronización."
            )

    # FASE 1: mover cada carpeta afectada a un nombre temporal único
    temporales: List[Tuple[str, Path, Path, Path]] = []
    try:
        for slug, orig, dest in plan:
            tmp = datos_root / f"__tmp_sync_{slug}__"
            if tmp.exists():
                raise FileExistsError(f"Carpeta temporal residual detectada: {tmp}")
            orig.rename(tmp)
            temporales.append((slug, orig, tmp, dest))

        # FASE 2: mover cada temporal a su destino final
        for slug, orig, tmp, dest in temporales:
            tmp.rename(dest)
            _escribir_meta(dest, slug, cfg["modulos"][slug])
    except PermissionError as exc:
        # Rollback seguro de lo ya movido a temporal
        for slug, orig, tmp, dest in reversed(temporales):
            if tmp.exists() and not orig.exists():
                try:
                    tmp.rename(orig)
                except Exception:
                    pass
        raise PermissionError(
            f"[BLOQUEO WINDOWS] No se pudo renombrar una carpeta porque hay un archivo abierto "
            f"(ej. Excel o Explorador). Cerrá los archivos e intentá de nuevo. Detalle: {exc}"
        ) from exc

    # Reasegurar accesos directos y recargar caché de rutas
    if crear_accesos:
        asegurar_estructura(
            config_path=cfg_path,
            entorno_dir=entorno_dir,
            crear_gitkeep=False,
            crear_accesos=True,
        )
    if config_path is None:
        paths.recargar_paths()
    return plan


def _reordenar_lista_con_desplazamiento(
    slugs_ordenados: List[str],
    slug: str,
    nueva_posicion_1based: int,
) -> List[str]:
    """
    Inserta `slug` en `nueva_posicion_1based` desplazando los elementos intermedios:
    - Subir (ej. 4 -> 2): 2->3, 3->4, 4->2
    - Bajar (ej. 4 -> 7): 5->4, 6->5, 7->6, 4->7
    """
    if slug not in slugs_ordenados:
        raise KeyError(f"Módulo '{slug}' no existe.")
    total = len(slugs_ordenados)
    if nueva_posicion_1based < 1 or nueva_posicion_1based > total:
        raise ValueError(
            f"La posición destino ({nueva_posicion_1based}) debe estar entre 1 y {total}."
        )
    nueva_lista = list(slugs_ordenados)
    idx_actual = nueva_lista.index(slug)
    item = nueva_lista.pop(idx_actual)
    nueva_lista.insert(nueva_posicion_1based - 1, item)
    return nueva_lista


def previsualizar_mover_modulo(
    slug: str,
    nueva_posicion: int,
    sincronizar_gui: bool = True,
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Función pura de vista previa (dry-run) para `mover_modulo`.
    NO escribe en disco ni modifica `modulos.json`.

    Devuelve:
    - `slug`, `posicion_actual`, `nueva_posicion`, `sincronizar_gui`, `cambia`
    - `nuevo_orden_id`: `[(slug, nuevo_id, nombre), ...]`
    - `nuevo_orden_gui`: `[(slug, nuevo_orden_gui), ...]`
    - `renombres_previstos`: `[(slug, carpeta_actual, carpeta_nueva), ...]`
    """
    _ = entorno_dir
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    modulos = cfg["modulos"]
    digitos = int(cfg.get("digitos_id", 2))
    patron = cfg.get("patron_carpeta", "{id}_{nombre}")

    orden_id_actual = [
        k for k, _ in sorted(modulos.items(), key=lambda kv: (int(str(kv[1]["id"])), kv[0]))
    ]
    if slug not in modulos:
        raise KeyError(f"Módulo '{slug}' no existe.")
    posicion_actual = orden_id_actual.index(slug) + 1
    nuevo_orden_id_slugs = _reordenar_lista_con_desplazamiento(
        orden_id_actual, slug, nueva_posicion
    )

    nuevo_id_por_slug = {
        s: str(idx).zfill(digitos) for idx, s in enumerate(nuevo_orden_id_slugs, start=1)
    }

    orden_gui_actual = [
        k for k, _ in sorted(modulos.items(), key=lambda kv: (int(kv[1]["orden_gui"]), kv[0]))
    ]
    if sincronizar_gui:
        nuevo_orden_gui_slugs = _reordenar_lista_con_desplazamiento(
            orden_gui_actual, slug, nueva_posicion
        )
    else:
        nuevo_orden_gui_slugs = list(orden_gui_actual)

    nuevo_orden_gui: List[Tuple[str, int]] = [
        (s, idx) for idx, s in enumerate(nuevo_orden_gui_slugs, start=1)
    ]

    renombres_previstos: List[Tuple[str, str, str]] = []
    for s in nuevo_orden_id_slugs:
        info = modulos[s]
        carpeta_actual = paths.construir_nombre_carpeta(info, patron=patron)
        carpeta_nueva = paths.construir_nombre_carpeta(
            {"id": nuevo_id_por_slug[s], "nombre": info["nombre"]},
            patron=patron,
        )
        if carpeta_actual != carpeta_nueva:
            renombres_previstos.append((s, carpeta_actual, carpeta_nueva))

    return {
        "slug": slug,
        "posicion_actual": posicion_actual,
        "nueva_posicion": nueva_posicion,
        "sincronizar_gui": sincronizar_gui,
        "cambia": bool(renombres_previstos) or (posicion_actual != nueva_posicion),
        "nuevo_orden_id": [
            (s, nuevo_id_por_slug[s], str(modulos[s]["nombre"]))
            for s in nuevo_orden_id_slugs
        ],
        "nuevo_orden_gui": nuevo_orden_gui,
        "renombres_previstos": renombres_previstos,
    }


def previsualizar_renombrar_modulo(
    slug: str,
    nuevo_nombre: str,
    config_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Función pura de vista previa (dry-run) para `renombrar_modulo`.
    Valida que `nuevo_nombre` no esté vacío ni contenga caracteres inválidos.
    NO escribe en disco ni modifica `modulos.json`.
    """
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    modulos = cfg["modulos"]
    if slug not in modulos:
        raise KeyError(f"Módulo '{slug}' no existe.")

    nombre_limpio = _validar_nombre_modulo(nuevo_nombre)
    patron = cfg.get("patron_carpeta", "{id}_{nombre}")
    info = modulos[slug]
    carpeta_actual = paths.construir_nombre_carpeta(info, patron=patron)
    carpeta_nueva = paths.construir_nombre_carpeta(
        {"id": info["id"], "nombre": nombre_limpio},
        patron=patron,
    )
    return {
        "slug": slug,
        "nombre_actual": str(info["nombre"]),
        "nuevo_nombre": nombre_limpio,
        "carpeta_actual": carpeta_actual,
        "carpeta_nueva": carpeta_nueva,
        "cambia": carpeta_actual != carpeta_nueva,
    }


def mover_modulo(
    slug: str,
    nueva_posicion: int,
    sincronizar_gui: bool = True,
    aplicar_en_disco: bool = True,
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """
    Mueve un módulo a `nueva_posicion` (1..N) desplazando a los demás en cascada.
    Si `sincronizar_gui=True`, también desplaza `orden_gui` al mismo orden.
    """
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    modulos = cfg["modulos"]
    digitos = int(cfg.get("digitos_id", 2))

    # Orden actual por ID numérico
    orden_id_actual = [
        k for k, _ in sorted(modulos.items(), key=lambda kv: (int(str(kv[1]["id"])), kv[0]))
    ]
    nuevo_orden_id = _reordenar_lista_con_desplazamiento(orden_id_actual, slug, nueva_posicion)

    for idx, s in enumerate(nuevo_orden_id, start=1):
        modulos[s]["id"] = str(idx).zfill(digitos)

    if sincronizar_gui:
        orden_gui_actual = [
            k for k, _ in sorted(modulos.items(), key=lambda kv: (int(kv[1]["orden_gui"]), kv[0]))
        ]
        nuevo_orden_gui = _reordenar_lista_con_desplazamiento(
            orden_gui_actual, slug, nueva_posicion
        )
        for idx, s in enumerate(nuevo_orden_gui, start=1):
            modulos[s]["orden_gui"] = idx

    _guardar_modulos_json(cfg, cfg_path)

    renombres = []
    if aplicar_en_disco:
        renombres = sincronizar_en_disco(config_path=cfg_path, entorno_dir=entorno_dir)
    elif config_path is None:
        paths.recargar_paths()

    return {
        "nuevo_orden_id": [(s, modulos[s]["id"], modulos[s]["nombre"]) for s in nuevo_orden_id],
        "renombres_disco": [(s, str(o.name), str(d.name)) for s, o, d in renombres],
    }


def mover_orden_gui(
    slug: str,
    nueva_posicion_gui: int,
    config_path: Optional[Path] = None,
) -> List[Tuple[str, int]]:
    """Desplaza únicamente `orden_gui` sin tocar los prefijos de carpetas en disco."""
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    modulos = cfg["modulos"]

    orden_gui_actual = [
        k for k, _ in sorted(modulos.items(), key=lambda kv: (int(kv[1]["orden_gui"]), kv[0]))
    ]
    nuevo_orden_gui = _reordenar_lista_con_desplazamiento(
        orden_gui_actual, slug, nueva_posicion_gui
    )
    for idx, s in enumerate(nuevo_orden_gui, start=1):
        modulos[s]["orden_gui"] = idx

    _guardar_modulos_json(cfg, cfg_path)
    if config_path is None:
        paths.recargar_paths()
    return [(s, modulos[s]["orden_gui"]) for s in nuevo_orden_gui]


def renombrar_modulo(
    slug: str,
    nuevo_nombre: str,
    nuevo_titulo_gui: Optional[str] = None,
    aplicar_en_disco: bool = True,
    config_path: Optional[Path] = None,
    entorno_dir: Optional[Path] = None,
) -> List[Tuple[str, Path, Path]]:
    """Cambia la variable `nombre` (y opcionalmente `titulo_gui`) propagando en cascada."""
    cfg_path = Path(config_path) if config_path else (paths.DIR_CONFIG / "modulos.json")
    cfg = paths.cargar_config_modulos(config_path=cfg_path, forzar=True)
    if slug not in cfg["modulos"]:
        raise KeyError(f"Módulo '{slug}' no existe.")
    nombre_limpio = _validar_nombre_modulo(nuevo_nombre)
    cfg["modulos"][slug]["nombre"] = nombre_limpio
    if nuevo_titulo_gui is not None:
        cfg["modulos"][slug]["titulo_gui"] = nuevo_titulo_gui.strip()
    _guardar_modulos_json(cfg, cfg_path)

    if aplicar_en_disco:
        return sincronizar_en_disco(config_path=cfg_path, entorno_dir=entorno_dir)
    if config_path is None:
        paths.recargar_paths()
    return []


# ==============================================================================
# SUITE DE TESTS DETERMINISTAS (--test)
# ==============================================================================

def _run_tests() -> None:
    print("Ejecutando tests de core/sync_carpetas.py + core/paths.py ...")
    with tempfile.TemporaryDirectory(prefix="sr_bo_test_") as tmp:
        tmp_root = Path(tmp)
        app_dir = tmp_root / "app"
        cfg_dir = app_dir / "config"
        cfg_dir.mkdir(parents=True)

        # Copiar modulos.json y entorno.json reales al sandbox temporal
        shutil.copy2(paths.DIR_CONFIG / "modulos.json", cfg_dir / "modulos.json")
        shutil.copy2(paths.DIR_CONFIG / "entorno.json", cfg_dir / "entorno.json")
        cfg_path = cfg_dir / "modulos.json"

        # 1. Crear estructura inicial y sembrar archivo testigo en cada módulo
        asegurar_estructura(
            config_path=cfg_path,
            entorno_dir=cfg_dir,
            crear_gitkeep=True,
            crear_accesos=False,
        )
        datos_root = paths.get_datos_root(config_path=cfg_path, entorno_dir=cfg_dir)
        for m in paths.listar_modulos(config_path=cfg_path, entorno_dir=cfg_dir):
            (m["ruta"] / f"testigo_{m['slug']}.txt").write_text(m["slug"], encoding="utf-8")

        # 2. TEST SUBIR CON DESPLAZAMIENTO: 04 (subdiarios_iva) -> 02
        # Esperado: 01=conciliacion_bancaria, 02=subdiarios_iva, 03=conciliaciones_mp (antes 02), 04=facturas_proveedores (antes 03)
        res_up = mover_modulo(
            "subdiarios_iva",
            nueva_posicion=2,
            sincronizar_gui=True,
            aplicar_en_disco=True,
            config_path=cfg_path,
            entorno_dir=cfg_dir,
        )
        orden_up = [(s, i) for s, i, _ in res_up["nuevo_orden_id"]]
        assert orden_up == [
            ("conciliacion_bancaria", "01"),
            ("subdiarios_iva", "02"),
            ("conciliaciones_mp", "03"),
            ("facturas_proveedores", "04"),
            ("analytics_ecommerce", "05"),
            ("nivelacion_precios", "06"),
            ("etiquetas_zpl", "07"),
        ], f"Orden UP inesperado: {orden_up}"

        # Verificar que archivos testigo se preservaron físicamente y dependencia de Proveedores se actualizó en cascada
        assert (datos_root / "02_Conciliacion_Subdiarios_IVA" / "testigo_subdiarios_iva.txt").read_text() == "subdiarios_iva"
        assert (datos_root / "03_Conciliaciones_MP" / "testigo_conciliaciones_mp.txt").read_text() == "conciliaciones_mp"
        assert (datos_root / "04_Facturas_Proveedores" / "testigo_facturas_proveedores.txt").read_text() == "facturas_proveedores"
        deps_prov = paths.get_dependencias_modulo("facturas_proveedores", config_path=cfg_path, entorno_dir=cfg_dir)
        assert deps_prov[0]["ruta"] == (datos_root / "02_Conciliacion_Subdiarios_IVA" / "1_Entrada" / "erp")

        # 3. TEST BAJAR CON DESPLAZAMIENTO: 04 (facturas_proveedores) -> 07
        # Esperado: 04=analytics_ecommerce (antes 05), 05=nivelacion_precios (antes 06), 06=etiquetas_zpl (antes 07), 07=facturas_proveedores (antes 04)
        res_down = mover_modulo(
            "facturas_proveedores",
            nueva_posicion=7,
            sincronizar_gui=True,
            aplicar_en_disco=True,
            config_path=cfg_path,
            entorno_dir=cfg_dir,
        )
        orden_down = [(s, i) for s, i, _ in res_down["nuevo_orden_id"]]
        assert orden_down == [
            ("conciliacion_bancaria", "01"),
            ("subdiarios_iva", "02"),
            ("conciliaciones_mp", "03"),
            ("analytics_ecommerce", "04"),
            ("nivelacion_precios", "05"),
            ("etiquetas_zpl", "06"),
            ("facturas_proveedores", "07"),
        ], f"Orden DOWN inesperado: {orden_down}"
        assert (datos_root / "07_Facturas_Proveedores" / "testigo_facturas_proveedores.txt").read_text() == "facturas_proveedores"
        assert (datos_root / "04_Analytics_Ecommerce" / "testigo_analytics_ecommerce.txt").read_text() == "analytics_ecommerce"
        assert (datos_root / "06_Conversor_Etiquetas_ZPL" / "testigo_etiquetas_zpl.txt").read_text() == "etiquetas_zpl"

        # 4. TEST RENOMBRAR VARIABLE `nombre` + cascada
        renombrar_modulo(
            "subdiarios_iva",
            nuevo_nombre="Subdiarios_ARCA_ERP",
            aplicar_en_disco=True,
            config_path=cfg_path,
            entorno_dir=cfg_dir,
        )
        assert (datos_root / "02_Subdiarios_ARCA_ERP" / "testigo_subdiarios_iva.txt").read_text() == "subdiarios_iva"
        deps_prov_2 = paths.get_dependencias_modulo("facturas_proveedores", config_path=cfg_path, entorno_dir=cfg_dir)
        assert deps_prov_2[0]["ruta"] == (datos_root / "02_Subdiarios_ARCA_ERP" / "1_Entrada" / "erp")

        # 5. TEST MOVER SOLO ORDEN GUI (sin tocar carpetas en disco)
        gui_res = mover_orden_gui("conciliacion_bancaria", 5, config_path=cfg_path)
        assert dict(gui_res)["conciliacion_bancaria"] == 5
        assert paths.get_module_dir("conciliacion_bancaria", config_path=cfg_path, entorno_dir=cfg_dir).name == "01_Conciliacion_Bancaria"

    print("[OK] Todos los tests de desplazamiento (4->2 y 4->7), renombrado y cascada pasaron al 100%.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Sincronizador de carpetas SR BackOffice Suite")
    parser.add_argument("--asegurar", action="store_true", help="Crea estructura inicial, .meta, .gitkeep y .lnk")
    parser.add_argument("--sync", action="store_true", help="Sincroniza nombres físicos en disco contra modulos.json")
    parser.add_argument("--dry-run", action="store_true", help="Muestra cambios sin aplicar en disco")
    parser.add_argument("--mover", type=str, help="Slug del módulo a mover (ej. bancos)")
    parser.add_argument("--posicion", type=int, help="Nueva posición 1..N (con desplazamiento)")
    parser.add_argument("--solo-carpeta", action="store_true", help="Con --mover, no altera orden_gui")
    parser.add_argument("--renombrar", type=str, help="Slug del módulo a renombrar")
    parser.add_argument("--nuevo-nombre", type=str, help="Nuevo nombre de carpeta para --renombrar")
    parser.add_argument("--test", action="store_true", help="Ejecuta la suite de validación determinista")
    args = parser.parse_args()

    if args.test:
        _run_tests()
        return

    if args.asegurar:
        creadas = asegurar_estructura()
        print(f"[OK] Estructura verificada/creada ({len(creadas)} carpetas nuevas).")
        return

    if args.mover:
        if not args.posicion:
            parser.error("--mover requiere --posicion N")
        res = mover_modulo(
            args.mover,
            args.posicion,
            sincronizar_gui=not args.solo_carpeta,
            aplicar_en_disco=not args.dry_run,
        )
        print("[OK] Módulo desplazado. Nuevo orden:")
        for s, i, n in res["nuevo_orden_id"]:
            print(f"  {i}_{n}  (slug={s})")
        return

    if args.renombrar:
        if not args.nuevo_nombre:
            parser.error("--renombrar requiere --nuevo-nombre <Nombre>")
        plan = renombrar_modulo(args.renombrar, args.nuevo_nombre, aplicar_en_disco=not args.dry_run)
        print(f"[OK] Renombrado completado ({len(plan)} cambios en disco).")
        return

    if args.sync:
        plan = sincronizar_en_disco(dry_run=args.dry_run)
        if not plan:
            print("[OK] Las carpetas en disco ya están 100% sincronizadas con modulos.json.")
        else:
            etiqueta = "SIMULACIÓN" if args.dry_run else "APLICADO"
            for s, o, d in plan:
                print(f"  [{etiqueta}] {s}: {o.name} -> {d.name}")
        return

    parser.print_help()


if __name__ == "__main__":
    main()
