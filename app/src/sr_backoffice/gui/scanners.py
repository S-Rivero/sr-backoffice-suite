"""
SR BackOffice Suite — Escaneadores Dinámicos, Inventario de Rutas y Diagnóstico (--check).
"""

from __future__ import annotations

import importlib
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from sr_backoffice.core.config_negocio import (
    get_banco_entidad,
    get_bancos_entidades,
    get_erp_config,
)
from sr_backoffice.core.paths import (
    get_datos_root,
    get_external_path,
    get_module_dir,
    get_path,
)
from sr_backoffice.gui.state import APP_TITLE
from sr_backoffice.services.registry import modulo_disponible

# Catálogo canónico de módulos destino invocados por la GUI (usado por handlers y --check)
MODULOS_DESTINO_GUI: Dict[str, List[Tuple[str, Tuple[str, ...]]]] = {
    "conciliaciones_mp": [
        ("sr_backoffice.conciliaciones_mp.tiendas.run_tiendas", ("ejecutar_orquestador_tiendas",)),
        ("sr_backoffice.conciliaciones_mp.billetera_mp.run_billetera", ("ejecutar_orquestador_billetera",)),
        ("sr_backoffice.conciliaciones_mp.envios.run_envios", ("ejecutar_orquestador_visa_envios",)),
        ("sr_backoffice.conciliaciones_mp.visa_varios.run_visa_varios", ("ejecutar_orquestador_visa_varios",)),
        ("sr_backoffice.conciliaciones_mp.ingesta_visa.run_preparar_visa", ("ejecutar_orquestador_visa",)),
        ("sr_backoffice.conciliaciones_mp.tiendas.prep_comprobantes", ("unificar_comprobantes",)),
        ("sr_backoffice.conciliaciones_mp.ingesta_mp.prep_movimientos", ("procesar_movimientos_mp",)),
        ("sr_backoffice.conciliaciones_mp.billetera_mp.prep_carteras", ("procesar_carteras",)),
        ("sr_backoffice.conciliaciones_mp.ingesta_mp.prep_cancelados", ("procesar_cancelados",)),
    ],
    "subdiarios_iva": [
        ("sr_backoffice.subdiarios_iva.proc_compras", ("ejecutar_conciliacion_subdiario_compras",)),
        ("sr_backoffice.subdiarios_iva.proc_ventas_arca", ("conciliar_rango_ventas", "conciliar_subdiario_ventas")),
        ("sr_backoffice.subdiarios_iva.proc_correlatividad_ventas", ("ejecutar_verificacion_ventas",)),
    ],
    "conciliacion_bancaria": [
        ("sr_backoffice.conciliacion_bancaria.run_conciliador", ("ejecutar_conciliacion", "ejecutar_todos_los_listos")),
        ("sr_backoffice.conciliacion_bancaria.tool_auditor_pdf", ("auditar_extracto_contra_pdf", "imprimir_informe_auditoria")),
        ("sr_backoffice.conciliacion_bancaria.tool_buscador", ("buscar_archivos_conciliacion", "buscar_pdf_resumen")),
    ],
    "facturas_proveedores": [
        ("sr_backoffice.facturas_proveedores.run_facturas", ("ejecutar_pipeline_facturas", "asegurar_directorios_proveedores")),
        (
            "sr_backoffice.facturas_proveedores.proc_pendientes_erp",
            (
                "calcular_pendientes",
                "fecha_subdiario_mas_reciente",
                "marcar_lote_actual",
                "clave_a_str",
                "marcar_comprobantes_por_terminos",
                "marcar_como_cargado",
            ),
        ),
        ("sr_backoffice.facturas_proveedores.out_excel_facturas", ("generar_excel_pendientes_erp",)),
    ],
    "analytics_ecommerce": [
        ("sr_backoffice.analytics_ecommerce.run_ingresos", ("ejecutar_pipeline_ingresos",)),
        ("sr_backoffice.analytics_ecommerce.prep_segmentar_ventas", ("ejecutar_procesamiento_subdiarios",)),
        ("sr_backoffice.analytics_ecommerce.prep_productos_ecommerce", ("preparar_ingresos_ecommerce",)),
        ("sr_backoffice.analytics_ecommerce.prep_unificar_comprobantes", ("unificar_ingresos_por_comprobante",)),
        ("sr_backoffice.analytics_ecommerce.out_reporte_ingresos", ("ejecutar_unificacion",)),
        ("sr_backoffice.analytics_ecommerce.prep_lista_costos", ("main",)),
        ("sr_backoffice.analytics_ecommerce.prep_gastos_servicios", ("main",)),
        ("sr_backoffice.analytics_ecommerce.run_contribucion_marginal", ("ejecutar_resumen_estadisticas",)),
    ],
    "etiquetas_zpl": [
        (
            "sr_backoffice.etiquetas_zpl.formateador_zpl",
            ("buscar_archivos_etiquetas_entrada", "ejecutar_formateo_etiquetas", "renderizar_etiquetas_png"),
        ),
    ],
    "nivelacion_precios": [
        (
            "sr_backoffice.nivelacion_precios.cfg_maestro",
            (
                "asegurar_directorios",
                "listar_lotes",
                "obtener_ultimo_lote",
                "crear_lote",
                "obtener_rutas_lote",
                "dir_maestro",
                "dir_lotes",
                "dir_resultados",
                "generar_maestro_equivalencias",
                "generar_plantilla_lista_nueva",
            ),
        ),
        ("sr_backoffice.nivelacion_precios.in_tiendas", ("detectar_archivos_lote",)),
        ("sr_backoffice.nivelacion_precios.run_actualizar", ("ejecutar_lote",)),
        ("sr_backoffice.nivelacion_precios.out_importables", ("resolver_ultimo_ajustes_manuales",)),
    ],
}


def modulos_destino_disponibles() -> Dict[str, List[Tuple[str, Tuple[str, ...]]]]:
    """Retorna el subconjunto de `MODULOS_DESTINO_GUI` cuyos paquetes existen en disco."""
    return {
        slug: entradas
        for slug, entradas in MODULOS_DESTINO_GUI.items()
        if modulo_disponible(f"sr_backoffice.{slug}")
    }


def _prefijos_erp_archivo() -> List[str]:
    """Obtiene los prefijos de archivo ERP desde `negocio*.json` con fallback neutro."""
    try:
        erp_cfg = get_erp_config()
        prefijos = [str(p).strip().lower() for p in erp_cfg.get("prefijos_archivo", []) if str(p).strip()]
    except Exception:
        prefijos = []
    for base in ("erp", "cartera"):
        if base not in prefijos:
            prefijos.append(base)
    return prefijos


def resolver_ruta_prov(clave: str) -> Tuple[Path, bool]:
    """Resuelve rutas de Facturas de Proveedores (Propuesta 1). Retorna (Path, es_directorio)."""
    mapa: Dict[str, Tuple[Path, bool]] = {
        "raiz": (get_module_dir("facturas_proveedores"), True),
        "andreani": (get_path("facturas_proveedores", "1_Entrada/andreani"), True),
        "dlocal": (get_path("facturas_proveedores", "1_Entrada/dlocal"), True),
        "linkedstore": (get_path("facturas_proveedores", "1_Entrada/linkedstore"), True),
        "mercadolibre": (get_path("facturas_proveedores", "1_Entrada/mercadolibre"), True),
        "_duplicados": (get_path("facturas_proveedores", "3_Revisar/duplicados"), True),
        "_error_revision": (get_path("facturas_proveedores", "3_Revisar/error_revision"), True),
        "archivo_cronologico": (get_external_path("PROV_ARCHIVE_DIR"), True),
        "indice": (get_external_path("PROV_ARCHIVE_DIR") / "Indice_Facturas_Proveedores.xlsx", False),
        "lote_actual": (get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Lote_Actual.xlsx"), False),
        "pendientes_erp": (get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Pendientes_ERP.xlsx"), False),
    }
    if clave not in mapa:
        raise KeyError(f"Clave de ruta de proveedores desconocida: {clave}")
    return mapa[clave]


def resolver_rutas_externas_gui() -> Dict[str, Path]:
    """
    Devuelve las rutas externas configurables (`PROV_ARCHIVE_DIR`, `GOLDEN_MASTER_DIR`
    y derivados como `prov_indice`) que pueden apuntar fuera de `datos/`.
    """
    disponibles = modulos_destino_disponibles()
    externas: Dict[str, Path] = {}
    for clave_env, clave_out in (
        ("PROV_ARCHIVE_DIR", "prov_archive_dir"),
        ("GOLDEN_MASTER_DIR", "golden_master_dir"),
    ):
        try:
            externas[clave_out] = get_external_path(clave_env)
        except KeyError:
            pass

    if "facturas_proveedores" in disponibles:
        try:
            externas["prov_indice"] = resolver_ruta_prov("indice")[0]
        except KeyError:
            pass

    return externas


def resolver_rutas_internas_gui() -> Dict[str, Path]:
    """Devuelve exclusivamente las rutas internas de la GUI que deben residir dentro de `datos/`."""
    disponibles = modulos_destino_disponibles()
    rutas: Dict[str, Path] = {
        "datos_root": get_datos_root(),
        "backups": get_datos_root() / "99_Backups",
    }

    if "conciliacion_bancaria" in disponibles:
        rutas["cb_entrada"] = get_path("conciliacion_bancaria", "1_Entrada")
        for ent in get_bancos_entidades(solo_habilitadas=True):
            slug_b = str(ent.get("slug", "")).strip().lower()
            if slug_b:
                rutas[f"cb_entrada_{slug_b}"] = get_path(
                    "conciliacion_bancaria", f"1_Entrada/{slug_b}"
                )
        rutas["cb_resultados"] = get_path("conciliacion_bancaria", "2_Resultados")

    if "conciliaciones_mp" in disponibles:
        rutas.update({
            "mp_entrada": get_path("conciliaciones_mp", "1_Entrada"),
            "mp_resultados": get_path("conciliaciones_mp", "2_Resultados"),
            "mp_res_tiendas": get_path("conciliaciones_mp", "2_Resultados/tiendas"),
            "mp_res_billetera": get_path("conciliaciones_mp", "2_Resultados/billetera_mp"),
            "mp_res_envios": get_path("conciliaciones_mp", "2_Resultados/envios"),
            "mp_res_varios": get_path("conciliaciones_mp", "2_Resultados/varios"),
        })

    if "facturas_proveedores" in disponibles:
        rutas.update({
            "prov_raiz": resolver_ruta_prov("raiz")[0],
            "prov_andreani": resolver_ruta_prov("andreani")[0],
            "prov_dlocal": resolver_ruta_prov("dlocal")[0],
            "prov_linkedstore": resolver_ruta_prov("linkedstore")[0],
            "prov_mercadolibre": resolver_ruta_prov("mercadolibre")[0],
            "prov_duplicados": resolver_ruta_prov("_duplicados")[0],
            "prov_error_revision": resolver_ruta_prov("_error_revision")[0],
            "prov_lote_actual": resolver_ruta_prov("lote_actual")[0],
            "prov_pendientes_erp": resolver_ruta_prov("pendientes_erp")[0],
        })

    if "subdiarios_iva" in disponibles:
        rutas.update({
            "iva_entrada_erp": get_path("subdiarios_iva", "1_Entrada/erp"),
            "iva_entrada_arca": get_path("subdiarios_iva", "1_Entrada/arca"),
            "iva_resultados_compras": get_path("subdiarios_iva", "2_Resultados/compras"),
            "iva_resultados_ventas": get_path("subdiarios_iva", "2_Resultados/ventas"),
        })

    if "analytics_ecommerce" in disponibles:
        rutas.update({
            "ae_entrada_erp": get_path("analytics_ecommerce", "1_Entrada/estadisticas_erp"),
            "ae_entrada_cf": get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf"),
            "ae_entrada_gastos": get_path("analytics_ecommerce", "1_Entrada/mayor_gastos"),
            "ae_maestros_costos": get_path("analytics_ecommerce", "3_Maestros/listas_de_costos"),
            "ae_res_ingresos": get_path("analytics_ecommerce", "2_Resultados/ingresos"),
            "ae_res_cm": get_path("analytics_ecommerce", "2_Resultados/contribucion_marginal"),
            "ae_cache_segmentados": get_path("analytics_ecommerce", "_cache/segmentados"),
            "ae_cache_ecommerce": get_path("analytics_ecommerce", "_cache/ecommerce"),
        })

    if "nivelacion_precios" in disponibles:
        rutas.update({
            "lp_maestro": get_path("nivelacion_precios", "3_Maestro"),
            "lp_lotes": get_path("nivelacion_precios", "1_Entrada_Lotes"),
            "lp_resultados": get_path("nivelacion_precios", "2_Resultados"),
            "lp_cache": get_path("nivelacion_precios", "_cache"),
        })

    if "etiquetas_zpl" in disponibles:
        rutas.update({
            "zpl_entrada": get_path("etiquetas_zpl", "1_Entrada"),
            "zpl_resultados": get_path("etiquetas_zpl", "2_Resultados"),
        })

    return rutas


def resolver_todas_las_rutas_gui() -> Dict[str, Path]:
    """Devuelve el inventario completo de rutas consumidas por la GUI (internas + externas)."""
    rutas = resolver_rutas_internas_gui()
    rutas.update(resolver_rutas_externas_gui())
    return rutas


def _resolver_nombre_entidad_banco(slug_dir: str) -> str:
    ent = get_banco_entidad(slug_dir)
    if ent and ent.get("nombre"):
        return str(ent["nombre"]).strip()
    return slug_dir.replace("_", " ").replace("-", " ").title()


def escanear_disponibilidad_bancos() -> List[Dict[str, Any]]:
    """Escanea en caliente la disponibilidad de insumos de Conciliaciones Bancarias."""
    from sr_backoffice.conciliacion_bancaria.registry_bancos import obtener_extensiones_banco
    from sr_backoffice.conciliacion_bancaria.tool_buscador import extraer_periodo_de_nombre

    dir_entrada_cb = get_path("conciliacion_bancaria", "1_Entrada")
    dir_resultados_cb = get_path("conciliacion_bancaria", "2_Resultados")

    try:
        entidades = get_bancos_entidades(solo_habilitadas=True)
        bancos_orden: List[str] = [
            str(e["slug"]).strip().lower() for e in entidades if str(e.get("slug", "")).strip()
        ]
    except Exception:
        bancos_orden = []

    if dir_entrada_cb.exists():
        for d in sorted(dir_entrada_cb.iterdir(), key=lambda x: x.name.lower()):
            if d.is_dir() and not d.name.startswith((".", "_")):
                slug_b = d.name.lower()
                if slug_b not in bancos_orden:
                    bancos_orden.append(slug_b)

    prefijos_erp = _prefijos_erp_archivo()
    filas: List[Dict[str, Any]] = []

    for slug_b in bancos_orden:
        nombre_disp = _resolver_nombre_entidad_banco(slug_b)
        p_b = get_path("conciliacion_bancaria", f"1_Entrada/{slug_b}")
        if not p_b.exists():
            alt = dir_entrada_cb / nombre_disp
            if alt.exists():
                p_b = alt
            else:
                continue

        archivos = [
            f
            for f in p_b.iterdir()
            if f.is_file() and not f.name.startswith(("~$", "."))
        ]
        exts_banco = obtener_extensiones_banco(slug_b)

        periodos = set()
        for f in archivos:
            per_det = extraer_periodo_de_nombre(f.name)
            if per_det:
                periodos.add(per_det)

        for per in sorted(periodos):
            f_erp = [
                f
                for f in archivos
                if extraer_periodo_de_nombre(f.name) == per
                and any(k in f.name.lower() for k in prefijos_erp)
            ]
            f_ban = [
                f
                for f in archivos
                if extraer_periodo_de_nombre(f.name) == per
                and not any(k in f.name.lower() for k in prefijos_erp)
                and f.suffix.lower() in exts_banco
            ]
            f_pdf = [
                f
                for f in archivos
                if extraer_periodo_de_nombre(f.name) == per and f.suffix.lower() == ".pdf"
            ]

            candidatos_res = [
                dir_resultados_cb / f"{per} - Conciliacion_{nombre_disp}.xlsx",
                dir_resultados_cb / f"{per} - Conciliacion_{slug_b.capitalize()}.xlsx",
                dir_resultados_cb / f"{per} - Conciliacion_{slug_b}.xlsx",
            ]
            res_file = next((c for c in candidatos_res if c.exists()), candidatos_res[0])
            ya_conciliado = res_file.exists()

            tiene_erp = len(f_erp) > 0
            tiene_banco = len(f_ban) > 0
            tiene_pdf = len(f_pdf) > 0

            if tiene_erp and tiene_banco:
                estado_cod = "LISTO"
                estado_desc = "Listo para conciliar"
                color_badge = "emerald"
            elif tiene_erp and not tiene_banco:
                estado_cod = "FALTA_BANCO"
                estado_desc = "Falta extracto banco"
                color_badge = "amber"
            elif not tiene_erp and tiene_banco:
                estado_cod = "FALTA_ERP"
                estado_desc = "Falta reporte ERP"
                color_badge = "orange"
            else:
                estado_cod = "INCOMPLETO"
                estado_desc = "Insumos incompletos"
                color_badge = "red"

            filas.append({
                "banco": nombre_disp,
                "banco_slug": slug_b,
                "periodo": per,
                "erp_nombre": f_erp[0].name if tiene_erp else "No encontrado",
                "banco_nombre": f_ban[0].name if tiene_banco else "No encontrado",
                "pdf_nombre": f_pdf[0].name if tiene_pdf else None,
                "tiene_erp": tiene_erp,
                "tiene_banco": tiene_banco,
                "tiene_pdf": tiene_pdf,
                "estado": estado_cod,
                "estado_desc": estado_desc,
                "color_badge": color_badge,
                "conciliado": ya_conciliado,
                "resultado_path": str(res_file) if ya_conciliado else None,
            })
    return filas


def listar_lotes_nivelacion() -> List[str]:
    mod_cfg = importlib.import_module("sr_backoffice.nivelacion_precios.cfg_maestro")
    mod_cfg.asegurar_directorios()
    return mod_cfg.listar_lotes()


def obtener_ultimo_lote_nivelacion() -> Optional[str]:
    mod_cfg = importlib.import_module("sr_backoffice.nivelacion_precios.cfg_maestro")
    return mod_cfg.obtener_ultimo_lote()


def listar_etiquetas_zpl() -> List[Path]:
    mod_etiq = importlib.import_module("sr_backoffice.etiquetas_zpl.formateador_zpl")
    return mod_etiq.buscar_archivos_etiquetas_entrada()


def escanear_pendientes_proveedores() -> List[Dict[str, Any]]:
    mod_pend = importlib.import_module("sr_backoffice.facturas_proveedores.proc_pendientes_erp")
    return mod_pend.calcular_pendientes(verbose=False)


def ejecutar_diagnostico() -> int:
    """Valida imports M1..M7, contención de rutas en sandbox y escaneadores dinámicos."""
    errores: List[str] = []
    print("=" * 72)
    print(f"  {APP_TITLE} — Diagnóstico Determinista (--check)")
    print("=" * 72)

    # 1. Dependencia NiceGUI
    try:
        ng = importlib.import_module("nicegui")
        print(f"[OK] NiceGUI disponible: v{getattr(ng, '__version__', 'desconocida')}")
    except Exception as exc:
        errores.append(f"NiceGUI no disponible: {exc}")
        print(f"[FAIL] NiceGUI: {exc}")

    # 2. Imports y símbolos de los paquetes instalados en disco
    disponibles = modulos_destino_disponibles()
    print(f"\n--- [1/3] Validación de imports ({len(disponibles)} módulo/s instalado/s) ---")
    total_modulos = 0
    ok_modulos = 0
    for entradas in disponibles.values():
        for mod_name, simbolos in entradas:
            total_modulos += 1
            try:
                mod = importlib.import_module(mod_name)
                faltantes = [s for s in simbolos if not hasattr(mod, s)]
                if faltantes:
                    msg = f"{mod_name}: faltan símbolos {faltantes}"
                    errores.append(msg)
                    print(f"  [FAIL] {msg}")
                else:
                    ok_modulos += 1
                    print(f"  [OK]   {mod_name} ({len(simbolos)} símbolos)")
            except Exception as exc:
                msg = f"{mod_name}: {exc}"
                errores.append(msg)
                print(f"  [FAIL] {msg}")
    print(f"Resumen imports: {ok_modulos}/{total_modulos} módulos OK.")

    # 3. Rutas internas (dentro del sandbox `datos/`) + rutas externas configurables
    print("\n--- [2/3] Validación de rutas internas (sandbox) y externas configurables ---")
    datos_root = get_datos_root().resolve()
    rutas_internas = resolver_rutas_internas_gui()
    rutas_ok = 0
    for clave, ruta in rutas_internas.items():
        resuelta = ruta.resolve()
        try:
            resuelta.relative_to(datos_root)
            en_sandbox = True
        except ValueError:
            en_sandbox = False
        if not en_sandbox:
            msg = f"Ruta interna fuera del sandbox ({clave}): {resuelta} (esperado bajo {datos_root})"
            errores.append(msg)
            print(f"  [FAIL] {msg}")
        else:
            rutas_ok += 1
    print(f"Resumen rutas internas: {rutas_ok}/{len(rutas_internas)} rutas contenidas en {datos_root}")

    rutas_externas = resolver_rutas_externas_gui()
    externas_ok = 0
    for clave, ruta in rutas_externas.items():
        try:
            resuelta = ruta.resolve()
            if not str(resuelta).strip():
                raise ValueError("ruta vacía")
            externas_ok += 1
            print(f"  [OK]   Ruta externa ({clave}): {resuelta}")
        except Exception as exc:
            msg = f"Ruta externa inválida ({clave}): {ruta} ({exc})"
            errores.append(msg)
            print(f"  [FAIL] {msg}")
    print(f"Resumen rutas externas configurables: {externas_ok}/{len(rutas_externas)} resolubles")

    # 4. Escaneadores dinámicos sobre módulos instalados en disco
    print("\n--- [3/3] Validación de escaneadores dinámicos sobre datos/ ---")
    if "conciliacion_bancaria" in disponibles:
        try:
            filas_cb = escanear_disponibilidad_bancos()
            listos_cb = sum(1 for f in filas_cb if f["estado"] == "LISTO")
            conc_cb = sum(1 for f in filas_cb if f["conciliado"])
            print(
                f"  [OK] Bancos: {len(filas_cb)} período(s) detectados "
                f"(LISTO={listos_cb}, conciliados={conc_cb})"
            )
        except Exception as exc:
            errores.append(f"Escaneador bancos falló: {exc}")
            print(f"  [FAIL] Bancos: {exc}")

    if "nivelacion_precios" in disponibles:
        try:
            lotes_lp = listar_lotes_nivelacion()
            ultimo_lp = obtener_ultimo_lote_nivelacion()
            print(f"  [OK] Nivelación Precios Web: {len(lotes_lp)} lote(s) {lotes_lp} (último={ultimo_lp})")
        except Exception as exc:
            errores.append(f"Escaneador nivelacion_precios falló: {exc}")
            print(f"  [FAIL] Nivelación Precios Web: {exc}")

    if "etiquetas_zpl" in disponibles:
        try:
            etiquetas = listar_etiquetas_zpl()
            print(f"  [OK] Etiquetas ZPL: {len(etiquetas)} archivo(s) {[f.name for f in etiquetas]}")
        except Exception as exc:
            errores.append(f"Escaneador etiquetas_zpl falló: {exc}")
            print(f"  [FAIL] Etiquetas ZPL: {exc}")

    if "facturas_proveedores" in disponibles:
        try:
            pend_prov = escanear_pendientes_proveedores()
            mod_pend = importlib.import_module("sr_backoffice.facturas_proveedores.proc_pendientes_erp")
            f_sub = mod_pend.fecha_subdiario_mas_reciente()
            f_sub_txt = f_sub.strftime("%d/%m/%Y %H:%M") if f_sub else "ninguno"
            print(
                f"  [OK] Facturas Proveedores: {len(pend_prov)} pendiente(s) ERP "
                f"(subdiario más reciente: {f_sub_txt})"
            )
        except Exception as exc:
            errores.append(f"Escaneador facturas_proveedores falló: {exc}")
            print(f"  [FAIL] Facturas Proveedores: {exc}")

    print("\n" + "=" * 72)
    if errores:
        print(f"  RESULTADO --check: FAIL ({len(errores)} error/es)")
        for e in errores:
            print(f"   - {e}")
        print("=" * 72)
        return 1

    print("  RESULTADO --check: PASS (100% imports, rutas y escaneadores OK)")
    print("=" * 72)
    return 0
