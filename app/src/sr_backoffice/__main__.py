"""
SR BackOffice Suite — CLI Unificada (`python -m sr_backoffice`).

Subcomandos:
  - `gui [--port N] [--host H] [--no-browser] [--check]`
  - `sync [--asegurar] [--dry-run] [--no-accesos]`
  - `list`
  - `run <service_id> [--mes MM] [--anio AAAA] [--arg clave=valor ...]`
"""

from __future__ import annotations

import argparse
import sys
from typing import Any, Dict, List, Optional

from sr_backoffice.core import paths, sync_carpetas
from sr_backoffice.services import (
    TaskRunner,
    listar_servicios_disponibles,
    obtener_servicio,
    resolver_callable,
    servicio_disponible,
)


def _convertir_valor_arg(valor: str) -> Any:
    """Convierte valores CLI `clave=valor` a tipos Python básicos cuando corresponde."""
    low = valor.strip().lower()
    if low == "true":
        return True
    if low == "false":
        return False
    if low in {"none", "null"}:
        return None
    try:
        if valor.isdigit() or (valor.startswith("-") and valor[1:].isdigit()):
            # Mantener strings con ceros a la izquierda (ej. "09") como str
            if len(valor) > 1 and valor.startswith("0"):
                return valor
            return int(valor)
    except ValueError:
        pass
    try:
        if "." in valor:
            return float(valor)
    except ValueError:
        pass
    return valor


def _parsear_args_extra(pares: Optional[List[str]]) -> Dict[str, Any]:
    kwargs: Dict[str, Any] = {}
    for item in pares or []:
        if "=" not in item:
            raise ValueError(
                f"Argumento inválido '{item}'. Debe tener formato clave=valor."
            )
        clave, val = item.split("=", 1)
        clave = clave.strip()
        if not clave:
            raise ValueError(f"Clave vacía en argumento '{item}'.")
        kwargs[clave] = _convertir_valor_arg(val)
    return kwargs


def _cmd_gui(args: argparse.Namespace) -> int:
    from sr_backoffice.gui.app import main as gui_main

    gui_argv: List[str] = []
    if args.check:
        gui_argv.append("--check")
    if args.port is not None:
        gui_argv.extend(["--port", str(args.port)])
    if args.host:
        gui_argv.extend(["--host", str(args.host)])
    if args.no_browser:
        gui_argv.append("--no-browser")
    return int(gui_main(gui_argv) or 0)


def _cmd_sync(args: argparse.Namespace) -> int:
    if args.asegurar:
        creadas = sync_carpetas.asegurar_estructura(
            crear_accesos=not args.no_accesos,
        )
        print(f"[OK] Estructura verificada/creada ({len(creadas)} carpetas nuevas).")
        return 0

    plan = sync_carpetas.sincronizar_en_disco(
        dry_run=args.dry_run,
        crear_accesos=not args.no_accesos,
    )
    if not plan:
        print("[OK] Las carpetas en disco ya están 100% sincronizadas con modulos.json.")
    else:
        etiqueta = "SIMULACIÓN" if args.dry_run else "APLICADO"
        for slug, origen, destino in plan:
            print(f"  [{etiqueta}] {slug}: {origen.name} -> {destino.name}")
    return 0


def _cmd_list(_args: argparse.Namespace) -> int:
    modulos = paths.listar_modulos(orden="id")
    datos_root = paths.get_datos_root()
    print("=" * 88)
    print(f"SR BACKOFFICE SUITE — MÓDULOS Y SERVICIOS (datos/: {datos_root})")
    print("=" * 88)
    print(f"{'ID':<4} {'SLUG':<24} {'ESTADO':<10} {'CARPETA':<32} {'SERVICIOS'}")
    print("-" * 88)

    for m in modulos:
        slug = m["slug"]
        existe = "OK" if m["ruta"].exists() else "PENDIENTE"
        svcs = [s.id for s in listar_servicios_disponibles(modulo=slug)]
        svcs_txt = ", ".join(svcs) if svcs else "(no instalado)"
        print(f"{m['id']:<4} {slug:<24} {existe:<10} {m['carpeta']:<32} {svcs_txt}")

    core_svcs = [s.id for s in listar_servicios_disponibles(modulo="core")]
    print("-" * 88)
    print(f"Servicios core ({len(core_svcs)}): {', '.join(core_svcs)}")
    print(f"Total servicios registrados: {len(listar_servicios_disponibles())}")
    return 0


def _cmd_run(args: argparse.Namespace) -> int:
    try:
        spec = obtener_servicio(args.service_id)
    except KeyError:
        print(f"[ERROR] Servicio '{args.service_id}' no encontrado.", file=sys.stderr)
        print("Servicios disponibles:", file=sys.stderr)
        for s in sorted(listar_servicios_disponibles(), key=lambda x: x.id):
            print(f"  - {s.id:<34} ({s.modulo}) {s.titulo}", file=sys.stderr)
        return 2

    if not servicio_disponible(spec):
        print(
            f"[ERROR] El servicio '{spec.id}' pertenece a un módulo no instalado en este entorno ({spec.module_path}).",
            file=sys.stderr,
        )
        return 2

    try:
        kwargs = _parsear_args_extra(args.arg)
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2

    if args.mes is not None:
        kwargs.setdefault("mes", args.mes)
    if args.anio is not None:
        kwargs.setdefault("anio", args.anio)

    fn = resolver_callable(spec.id)
    runner = TaskRunner(echo_stdout=True)
    res = runner.run_sync(spec.titulo, fn, **kwargs)
    print("-" * 72)
    print(f"Servicio : {spec.id} ({spec.titulo})")
    print(f"Estado   : {'OK' if res.ok else 'ERROR'}")
    print(f"Duración : {res.duracion_seg:.2f}s")
    print(f"Resumen  : {res.resumen}")
    if res.archivos_salida:
        print("Salidas  :")
        for p in res.archivos_salida:
            print(f"  - {p}")
    return 0 if res.ok else 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m sr_backoffice",
        description="SR BackOffice Suite — CLI Unificada",
    )
    subparsers = parser.add_subparsers(dest="command")

    # gui
    p_gui = subparsers.add_parser("gui", help="Inicia la interfaz gráfica NiceGUI o ejecuta --check.")
    p_gui.add_argument("--port", type=int, default=None, help="Puerto HTTP en modo web.")
    p_gui.add_argument("--host", type=str, default="127.0.0.1", help="Host de enlace (default: 127.0.0.1).")
    p_gui.add_argument("--no-browser", action="store_true", help="Servidor web sin abrir ventana/navegador.")
    p_gui.add_argument("--check", action="store_true", help="Ejecuta diagnóstico determinista sin levantar servidor.")
    p_gui.set_defaults(handler=_cmd_gui)

    # sync
    p_sync = subparsers.add_parser("sync", help="Asegura o sincroniza la estructura de carpetas en datos/.")
    p_sync.add_argument("--asegurar", action="store_true", help="Crea carpetas, .module_meta.json y accesos directos.")
    p_sync.add_argument("--dry-run", action="store_true", help="Simula sincronización en disco sin renombrar.")
    p_sync.add_argument("--no-accesos", action="store_true", help="Omitir creación de accesos directos .lnk en Windows.")
    p_sync.set_defaults(handler=_cmd_sync)

    # list
    p_list = subparsers.add_parser("list", help="Lista los 7 módulos y todos los servicios registrados.")
    p_list.set_defaults(handler=_cmd_list)

    # run
    p_run = subparsers.add_parser("run", help="Ejecuta un servicio registrado vía TaskRunner.")
    p_run.add_argument("service_id", type=str, help="ID del servicio (ver `python -m sr_backoffice list`).")
    p_run.add_argument("--mes", type=str, default=None, help="Mes del período (ej. 09).")
    p_run.add_argument("--anio", type=str, default=None, help="Año del período (ej. 2026).")
    p_run.add_argument(
        "--arg",
        action="append",
        default=[],
        metavar="CLAVE=VALOR",
        help="Argumento nombrado adicional para el servicio (repetible).",
    )
    p_run.set_defaults(handler=_cmd_run)

    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "command", None):
        parser.print_help()
        return 0
    return int(args.handler(args))


if __name__ in {"__main__", "__mp_main__"}:
    sys.exit(main())
