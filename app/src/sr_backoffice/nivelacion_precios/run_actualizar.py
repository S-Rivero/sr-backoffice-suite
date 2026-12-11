"""
Orquestador CLI end-to-end para Actualización de Listas de Precios Web (nivelacion_precios).

Flujo completo:
1) Asegura directorios base (1_Entrada_Lotes, 2_Resultados, 3_Maestro, _cache), Maestro y Plantilla.
2) Autodetecta los insumos en la carpeta plana del lote por firma y `plataforma` según `negocio*.json`.
3) Parsea insumos con aritmética Decimal exacta y guarda snapshot_normalizado.json.
4) Ejecuta el motor de Nivelación Unificada, Bultos, Redondeo y Métricas de Spread.
5) Genera Comparativa_Spread_Web_<LOTE>.xlsx (7 solapas) + importables por plataforma.

Modos CLI:
  --nuevo-lote <ID>      Crea carpetas planas de un lote nuevo (+ opción --copiar-plantilla).
  --lote <ID>            Procesa un lote específico (por defecto toma el último lote).
  --listar-lotes         Lista los lotes existentes.
  --dry-run              Ejecuta análisis y muestra métricas sin escribir archivos en 2_Resultados.
  --permitir-parcial     Permite correr si falta alguna tienda habilitada.
  --usar-mas-reciente    Resuelve colisiones eligiendo el archivo modificado más recientemente.
  --test                 Ejecuta prueba end-to-end autocontenida con re-parseo de las salidas.
"""

from __future__ import annotations

import argparse
import csv
import io
import shutil
import sys
import tempfile
from decimal import Decimal
from pathlib import Path
from typing import Dict, Optional

import openpyxl

from sr_backoffice.core.config_negocio import get_erp_config  # noqa: E402
from sr_backoffice.nivelacion_precios.cfg_maestro import (  # noqa: E402
    asegurar_directorios,
    cargar_maestro,
    crear_lote,
    dir_lotes,
    dir_maestro,
    generar_maestro_equivalencias,
    generar_plantilla_lista_nueva,
    listar_lotes,
    obtener_rutas_lote,
    obtener_ultimo_lote,
)
from sr_backoffice.nivelacion_precios.in_lista_nueva import parsear_lista_nueva  # noqa: E402
from sr_backoffice.nivelacion_precios.in_tiendas import (  # noqa: E402
    detectar_archivos_lote,
    generar_snapshot_normalizado,
    parsear_ml,
    parsear_tn,
    parsear_wc,
)
from sr_backoffice.nivelacion_precios.out_comparativa import generar_excel_comparativa  # noqa: E402
from sr_backoffice.nivelacion_precios.out_importables import (  # noqa: E402
    cargar_ajustes_manuales,
    exportar_lista_web_sin_iva,
    exportar_tabla_conciliadora,
    exportar_todos_importables,
    generar_planilla_ajustes_manuales,
    resolver_ultimo_ajustes_manuales,
)
from sr_backoffice.nivelacion_precios.proc_nivelacion import (  # noqa: E402
    ResultadoNivelacion,
    aplicar_ajustes_manuales,
    ejecutar_nivelacion,
)


def _imprimir_resumen_consola(res: ResultadoNivelacion) -> None:
    m = res.metricas
    print("\n" + "=" * 72)
    print(f"  RESUMEN EJECUTIVO — NIVELACIÓN PRECIOS WEB | LOTE: {res.lote}")
    print("=" * 72)
    print(
        f"  Total SKUs Web evaluados      : {m.total_skus} "
        f"(Excluidos de Lista no-web: {m.skus_lista_excluidos_no_web})"
    )
    print(
        f"  Gana Lista Nueva (Spread 0%)  : {m.skus_gana_lista} "
        f"({(m.pct_gana_lista * Decimal('100')):.1f}%)"
    )
    print(
        f"  Sostenidos por Piso {res.cod_tn}/{res.cod_wc}     : {m.skus_piso_web} "
        f"({(m.pct_piso_web * Decimal('100')):.1f}%) "
        f"[{res.cod_tn}={m.skus_piso_tn}, {res.cod_wc}={m.skus_piso_ds}] | Alertas Baja {res.cod_ml}: {m.skus_piso_ml}"
    )
    print(
        f"  Spread Promedio / Mediano     : "
        f"{(m.spread_pct_promedio * Decimal('100')):.2f}% / "
        f"{(m.spread_pct_mediano * Decimal('100')):.2f}% "
        f"(Prom $: ${m.spread_pesos_promedio:,.2f})"
    )
    print(
        f"  Spread Máximo                 : "
        f"{(m.spread_pct_maximo * Decimal('100')):.2f}% "
        f"(SKU: {m.sku_spread_maximo or '-'}) | "
        f"Alertas >= {(m.umbral_alerta_pct * Decimal('100')):.0f}%: {m.skus_sobre_umbral}"
    )
    print("-" * 72)
    print("  Detalle por Tienda:")
    for rt in m.resumen_tiendas:
        est = "OK" if (rt.cargada and rt.activa) else ("INACTIVA" if rt.cargada else "NO CARGADA")
        print(
            f"    - {rt.tienda:2s} ({est:10s}) | Filas={rt.total_filas:3d} | "
            f"Act={rt.actualizadas:3d} | SinCambio={rt.sin_cambio:3d} | "
            f"Combos={rt.intactas_combo:2d} | Promos={rt.intactas_promo:2d} | "
            f"SinCruce={rt.sin_cruce:3d} | VarProm={(rt.variacion_pct_promedio * Decimal('100')):+.2f}%"
        )
    print(f"  Total Alertas registradas     : {len(res.alertas)}")
    print("=" * 72 + "\n")


def ejecutar_lote(
    lote: str,
    ruta_maestro: Optional[Path] = None,
    dry_run: bool = False,
    permitir_parcial: bool = False,
    usar_mas_reciente: bool = False,
    aplicar_ajustes: bool = False,
    rutas_override: Optional[Dict[str, Path]] = None,
) -> Dict[str, Optional[Path]]:
    """
    Ejecuta el pipeline completo para un lote determinado.
    Retorna diccionario con las rutas generadas (snapshot, comparativa, ML, TN, DS).
    """
    asegurar_directorios()
    generar_maestro_equivalencias(ruta_destino=ruta_maestro, sobrescribir=False)
    generar_plantilla_lista_nueva(sobrescribir=False)

    maestro = cargar_maestro(ruta_maestro=ruta_maestro)
    rutas = rutas_override or obtener_rutas_lote(lote)
    rutas["intermedio"].mkdir(parents=True, exist_ok=True)
    if not dry_run:
        rutas["resultados"].mkdir(parents=True, exist_ok=True)

    print(f"[1/5] Autodetectando archivos en lote '{lote}': {rutas['entrada']}")
    deteccion = detectar_archivos_lote(
        rutas["entrada"],
        usar_mas_reciente=usar_mas_reciente,
        permitir_parcial=permitir_parcial,
    )
    cod_ml = maestro.codigo_plataforma("mercadolibre")
    cod_tn = maestro.codigo_plataforma("tiendanube")
    cod_wc = maestro.codigo_plataforma("woocommerce")
    roles_log = ["LISTA_NUEVA"] + list(deteccion.plataformas.keys())
    for rol in roles_log:
        p = deteccion.archivos.get(rol)
        print(f"      - {rol:11s}: {p.name if p else '(no presente)'}")
    for adv in deteccion.advertencias:
        print(f"      [AVISO] {adv}")

    print("[2/5] Parseando insumos en aritmética Decimal exacta...")
    lista_nueva = parsear_lista_nueva(deteccion.archivos["LISTA_NUEVA"])
    archivo_ml = deteccion.archivo_por_plataforma("mercadolibre")
    archivo_tn = deteccion.archivo_por_plataforma("tiendanube")
    archivo_wc = deteccion.archivo_por_plataforma("woocommerce")
    datos_ml = parsear_ml(archivo_ml, maestro) if archivo_ml else None
    datos_tn = parsear_tn(archivo_tn, maestro) if archivo_tn else None
    datos_wc = parsear_wc(archivo_wc, maestro) if archivo_wc else None

    ruta_snapshot = generar_snapshot_normalizado(
        lote, deteccion, lista_nueva, datos_ml, datos_tn, datos_wc, rutas["snapshot"]
    )
    print(f"      Snapshot guardado: {ruta_snapshot}")

    print("[3/5] Ejecutando motor de nivelación unificada y cálculo de spread...")
    resultado = ejecutar_nivelacion(
        lote=lote,
        maestro=maestro,
        lista_nueva=lista_nueva,
        datos_ml=datos_ml,
        datos_tn=datos_tn,
        datos_ds=datos_wc,
    )

    ruta_ajustes = rutas.get("ajustes_manuales")
    ruta_ajustes_leer = (
        resolver_ultimo_ajustes_manuales(ruta_ajustes)
        if ruta_ajustes is not None
        else None
    )
    if aplicar_ajustes:
        if ruta_ajustes_leer and ruta_ajustes_leer.exists():
            ajustes = cargar_ajustes_manuales(ruta_ajustes_leer)
            cant_ap = aplicar_ajustes_manuales(
                resultado,
                maestro,
                ajustes,
                ml_cargada=datos_ml is not None,
                tn_cargada=datos_tn is not None,
                ds_cargada=datos_wc is not None,
            )
            print(
                f"      [AJUSTES MANUALES] Leídos {len(ajustes)} overrides desde "
                f"'{ruta_ajustes_leer.name}' -> Aplicados: {cant_ap} filas."
            )
        else:
            print(
                f"      [AVISO] Se solicitó --aplicar-ajustes pero aún no existe "
                f"'{ruta_ajustes.name if ruta_ajustes else 'Ajustes_Manuales'}'."
            )
    else:
        if ruta_ajustes_leer and ruta_ajustes_leer.exists():
            print(
                f"      [INFO] Existe '{ruta_ajustes_leer.name}' pero NO se incorporó "
                f"(opción 'Incorporar Ajustes Manuales' desactivada)."
            )

    _imprimir_resumen_consola(resultado)

    salidas: Dict[str, Optional[Path]] = {
        "snapshot": ruta_snapshot,
        "comparativa": None,
        "tabla_conciliadora": None,
        "lista_web_sin_iva": None,
        "ajustes_manuales": None,
        cod_ml: None,
        cod_tn: None,
        cod_wc: None,
    }

    if dry_run:
        print("[DRY-RUN] Modo simulación activo: no se escribieron archivos en 2_Resultados.")
        return salidas

    erp_nom = str(get_erp_config().get("nombre", "ERP")).strip() or "ERP"
    print(f"[4/5] Generando Comparativa, Tabla Conciliadora, Lista {erp_nom} Sin IVA y Ajustes...")
    salidas["comparativa"] = generar_excel_comparativa(
        resultado, maestro, rutas["comparativa"]
    )
    print(f"      Comparativa       : {salidas['comparativa']}")
    if "tabla_conciliadora" in rutas:
        salidas["tabla_conciliadora"] = exportar_tabla_conciliadora(
            resultado, maestro, rutas["tabla_conciliadora"]
        )
        print(f"      Tabla Conciliadora: {salidas['tabla_conciliadora']}")
    if "lista_web_sin_iva" in rutas:
        salidas["lista_web_sin_iva"] = exportar_lista_web_sin_iva(
            resultado, maestro, rutas["lista_web_sin_iva"]
        )
        print(f"      Lista {erp_nom} s/IVA : {salidas['lista_web_sin_iva']}")
    if ruta_ajustes is not None and not aplicar_ajustes:
        salidas["ajustes_manuales"] = generar_planilla_ajustes_manuales(
            resultado, ruta_ajustes, sobrescribir=False
        )
        print(f"      Ajustes Manuales  : {salidas['ajustes_manuales']}")
    elif ruta_ajustes is not None and aplicar_ajustes:
        print("      Ajustes Manuales  : (omitido porque 'Incorporar Ajustes Manuales' está activo)")

    print("[5/5] Generando archivos importables por plataforma...")
    imp = exportar_todos_importables(resultado, datos_ml, datos_tn, datos_wc, rutas)
    salidas.update(imp)
    for k in (cod_ml, cod_tn, cod_wc):
        if salidas.get(k):
            print(f"      Importable {k}: {salidas[k]}")

    print("\n[OK] Proceso de Actualización de Listas de Precios Web finalizado con éxito.")
    return salidas


def _crear_lote_nuevo(nombre: str, copiar_plantilla: bool = False) -> int:
    maestro_path = generar_maestro_equivalencias(sobrescribir=False)
    plantilla_path = generar_plantilla_lista_nueva(sobrescribir=False)
    rutas = crear_lote(nombre)
    print(f"[OK] Lote '{nombre}' creado correctamente:")
    print(f"     Entrada    : {rutas['entrada']}")
    print(f"     Intermedio : {rutas['intermedio']}")
    print(f"     Resultados : {rutas['resultados']}")
    print(f"     Maestro    : {maestro_path}")
    print(f"     Plantilla  : {plantilla_path}")
    if copiar_plantilla:
        destino_pl = rutas["entrada"] / f"Lista_{nombre}.xlsx"
        if not destino_pl.exists():
            shutil.copy2(plantilla_path, destino_pl)
            print(f"     [OK] Plantilla copiada al lote en: {destino_pl}")
        else:
            print(f"     [AVISO] Ya existía '{destino_pl.name}', no se sobrescribió.")
    print(
        "\nSiguiente paso: coloque en la carpeta de Entrada los archivos planos del lote "
        "(Lista Nueva + exports de las tiendas habilitadas) y ejecute:\n"
        f"  python -m sr_backoffice.nivelacion_precios.run_actualizar --lote {nombre}"
    )
    return 0


# -------------------------------------------------------------------------
# PRUEBA END-TO-END AUTOCONTENIDA (--test)
# -------------------------------------------------------------------------


def _ejecutar_test_end_to_end() -> int:
    print("=== TEST END-TO-END nivelacion_precios.run_actualizar ===")

    with tempfile.TemporaryDirectory() as tmp:
        base_tmp = Path(tmp)
        lote_id = "TEST_E2E_01"
        ruta_maestro = generar_maestro_equivalencias(
            ruta_destino=base_tmp / "Maestro_Test.xlsx",
            sobrescribir=True,
            usar_semilla_l75w=False,
        )
        maestro_tmp = cargar_maestro(ruta_maestro)
        cod_ml = maestro_tmp.codigo_plataforma("mercadolibre")
        cod_tn = maestro_tmp.codigo_plataforma("tiendanube")
        cod_wc = maestro_tmp.codigo_plataforma("woocommerce")
        rutas_tmp = {
            "lote": Path(lote_id),
            "entrada": base_tmp / "1_Entrada_Lotes" / lote_id,
            "intermedio": base_tmp / "_cache" / lote_id,
            "resultados": base_tmp / "2_Resultados" / lote_id,
            "snapshot": base_tmp / "_cache" / lote_id / "snapshot_normalizado.json",
            "comparativa": base_tmp / "2_Resultados" / lote_id / f"Comparativa_Spread_Web_{lote_id}.xlsx",
            "tabla_conciliadora": base_tmp / "2_Resultados" / lote_id / f"Tabla_Conciliadora_{lote_id}.xlsx",
            "lista_web_sin_iva": base_tmp / "2_Resultados" / lote_id / f"Lista_Web_Sin_IVA_{lote_id}.xlsx",
            "ajustes_manuales": base_tmp / "2_Resultados" / lote_id / f"Ajustes_Manuales_{lote_id}.xlsx",
            "import_ml": base_tmp / "2_Resultados" / lote_id / f"Importar_{cod_ml}_{lote_id}.xlsx",
            "import_tn": base_tmp / "2_Resultados" / lote_id / f"Importar_{cod_tn}_{lote_id}.csv",
            "import_wc": base_tmp / "2_Resultados" / lote_id / f"Importar_{cod_wc}_{lote_id}.csv",
        }
        rutas_tmp["entrada"].mkdir(parents=True, exist_ok=True)

        # 1. Lista Nueva sintética (4 SKUs: gana lista, gana piso, bulto TN, sin tienda)
        wb_ln = openpyxl.Workbook()
        ws_ln = wb_ln.active
        ws_ln.title = "Lista_Nueva"
        ws_ln.append(["SKU", "Producto", "Precio_Neto", "Incluye_IVA", "Cant_Bulto"])
        ws_ln.append(["SKU-001", "Producto Base Lista", 10000, "NO", None])   # cIVA 12100 > TN 11000 => gana lista
        ws_ln.append(["SKU-002", "Producto Piso Web", 8000, "NO", None])      # cIVA 9680 < DS 12000 => gana piso DS
        ws_ln.append(["SKU-003", "Producto Con Bulto", 5000, "NO", 10])       # cIVA 6050, bulto x10 * 0.90 = 54450
        ws_ln.append(["SKU-NOWEB", "Producto Solo Mayorista", 3000, "SI", 6]) # excluido por universo web
        wb_ln.save(rutas_tmp["entrada"] / "Lista_Test.xlsx")
        wb_ln.close()

        # 2. Export ML sintético con hojas ocultas y escalón mayorista
        wb_ml = openpyxl.Workbook()
        ws_ayuda = wb_ml.active
        ws_ayuda.title = "Ayuda"
        ws_hid = wb_ml.create_sheet("hidden")
        ws_hid.sheet_state = "veryHidden"
        ws_dd = wb_ml.create_sheet("dropdown_options_hidden")
        ws_dd.sheet_state = "veryHidden"
        ws_ml = wb_ml.create_sheet("Publicaciones")
        ws_ml.append(["FAMILY_ID", "ITEM_ID", "VARIATION_ID", "SKU", "TITLE", "VARIATIONS", "CURRENCY_ID", "PRICE", "SALE_PRICE", "TIERED_PRICING_QUANTITY_1", "TIERED_PRICING_PRICE_1"])
        ws_ml.append([""] * 11)
        ws_ml.append(["Familia", "Número de publicación", "Variación", "SKU", "Título", "Variantes", "Moneda", "Precio", "Precio en promoción", "Cant 1", "Precio 1"])
        for _ in range(3):
            ws_ml.append([""] * 11)
        ws_ml.append(["F1", "MLA1001", "", "SKU-001", "Producto Base Lista", "", "$", 12100, "", 6, 11000])
        ws_ml.append(["F2", "MLA1002", "", "SKU-002", "Producto Piso Web", "", "$", 13200, "", 6, 12000])
        ws_ml.append(["F3", "MLA1099", "", "", "Combo Especial ML", "", "$", 25000, "", None, None])
        wb_ml.save(rutas_tmp["entrada"] / "Publicaciones_Test.xlsx")
        wb_ml.close()

        # 3. Export TN sintético (latin-1, ';', unidad + bulto + combo sin SKU)
        tn_csv = (
            "Identificador de URL;Nombre;Categorías;Nombre de propiedad 1;Valor de propiedad 1;"
            "Nombre de propiedad 2;Valor de propiedad 2;Nombre de propiedad 3;Valor de propiedad 3;"
            "Precio;Precio promocional;SKU\r\n"
            "prod-001;Producto Base Lista;General;Cantidad;1;;;;;11,000.00;;SKU-001\r\n"
            "prod-003;Producto Con Bulto;General;Cantidad;1;;;;;5,500.00;;SKU-003\r\n"
            "prod-003;;General;Cantidad;10;;;;;49,500.00;;SKU-003\r\n"
            "combo-tn;Combo Tienda Nube;Combos;;;;;;;18,000.00;;\r\n"
        )
        (rutas_tmp["entrada"] / "tiendanube_test.csv").write_bytes(tn_csv.encode("latin-1"))

        # 4. Export DS sintético (utf-8-sig, ',')
        ds_csv = (
            "ID,SKU,Nombre,Precio normal\r\n"
            "101,SKU-001,Producto Base Lista,11000\r\n"
            "102,SKU-002,Producto Piso Web,12000\r\n"
            "199,,Combo WooCommerce,20000\r\n"
        )
        (rutas_tmp["entrada"] / "wc_test.csv").write_bytes(ds_csv.encode("utf-8-sig"))

        salidas = ejecutar_lote(lote=lote_id, ruta_maestro=ruta_maestro, rutas_override=rutas_tmp)
        for clave in ("snapshot", "comparativa", "tabla_conciliadora", "lista_web_sin_iva", "ajustes_manuales", cod_ml, cod_tn, cod_wc):
            assert salidas[clave] is not None and salidas[clave].exists(), f"Falta salida {clave}"

        # Verificar Comparativa (7 solapas y 3 SKUs web)
        wb_comp = openpyxl.load_workbook(salidas["comparativa"], data_only=True)
        assert len(wb_comp.sheetnames) == 7
        assert wb_comp["Comparativa Unificada"].max_row == 4  # 1 header + 3 SKUs web
        wb_comp.close()

        # Verificar ML (SKU-001 = 12100 * 1.10 = 13310, mayorista = 12100; Combo intacto = 25000)
        wb_ml_out = openpyxl.load_workbook(salidas[cod_ml], data_only=False)
        assert wb_ml_out["hidden"].sheet_state == "veryHidden"
        ws_ml_out = wb_ml_out["Publicaciones"]
        assert ws_ml_out.cell(7, 8).value == 13310
        assert ws_ml_out.cell(7, 11).value == 12100
        assert ws_ml_out.cell(9, 8).value == 25000
        wb_ml_out.close()

        # Verificar TN (SKU-003 unidad 6,050.00 y bulto x10 54,450.00)
        tn_rows = list(csv.reader(io.StringIO(salidas[cod_tn].read_bytes().decode("latin-1"), newline=""), delimiter=";"))
        assert tn_rows[2][9] == "6,050.00"
        assert tn_rows[3][9] == "54,450.00"

        # Verificar WooCommerce (SKU-001 = 12100, SKU-002 = 12000 piso WooCommerce)
        wc_rows = list(csv.reader(io.StringIO(salidas[cod_wc].read_bytes().decode("utf-8-sig"), newline=""), delimiter=","))
        wc_map = {r[1]: r[3] for r in wc_rows[1:]}
        assert wc_map["SKU-001"] == "12100"
        assert wc_map["SKU-002"] == "12000"

        print(f"[OK] Pipeline end-to-end completo validado (7 solapas, {cod_ml}/{cod_tn}/{cod_wc}, bultos, combos y Decimal exacto)")

    print("=== TEST END-TO-END COMPLETADO CON 0 ERRORES ===")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Orquestador de Actualización de Listas de Precios Web por plataforma."
    )
    parser.add_argument("--nuevo-lote", type=str, help="Crea carpetas planas para un nuevo lote (ej. L76_2026-11).")
    parser.add_argument(
        "--copiar-plantilla",
        action="store_true",
        help="Al usar --nuevo-lote, copia también _Plantilla_Lista_Nueva.xlsx dentro del lote.",
    )
    parser.add_argument("--lote", type=str, help="Identificador del lote a procesar.")
    parser.add_argument("--listar-lotes", action="store_true", help="Lista los lotes disponibles en Entrada.")
    parser.add_argument("--maestro", type=str, help="Ruta opcional a un Maestro_Equivalencias_Web.xlsx alternativo.")
    parser.add_argument("--dry-run", action="store_true", help="Simula la corrida sin escribir reportes/importables.")
    parser.add_argument("--permitir-parcial", action="store_true", help="Permite ejecutar aunque falten 1 o 2 tiendas.")
    parser.add_argument("--usar-mas-reciente", action="store_true", help="Resuelve colisiones eligiendo el archivo más reciente.")
    parser.add_argument(
        "--aplicar-ajustes",
        action="store_true",
        help="Incorpora los precios manuales cargados en Ajustes_Manuales_<LOTE>.xlsx.",
    )
    parser.add_argument("--test", action="store_true", help="Ejecuta prueba end-to-end completa sobre muestra real.")
    args = parser.parse_args()

    if args.test:
        return _ejecutar_test_end_to_end()

    if args.nuevo_lote:
        return _crear_lote_nuevo(args.nuevo_lote, copiar_plantilla=args.copiar_plantilla)

    if args.listar_lotes:
        asegurar_directorios()
        lotes = listar_lotes()
        if not lotes:
            print(f"No hay lotes creados todavía en {dir_lotes()}.")
            print("Cree uno con: python -m nivelacion_precios.run_actualizar --nuevo-lote L76_2026-11")
        else:
            print(f"Lotes disponibles en {dir_lotes()}:")
            for lt in lotes:
                print(f"  - {lt}")
        return 0

    lote_objetivo = args.lote
    if not lote_objetivo:
        lote_objetivo = obtener_ultimo_lote()
        if not lote_objetivo:
            asegurar_directorios()
            generar_maestro_equivalencias(sobrescribir=False)
            generar_plantilla_lista_nueva(sobrescribir=False)
            print(
                f"[AVISO] No se encontró ningún lote en {dir_lotes()}.\n"
                f"Se inicializó el Maestro y la Plantilla en: {dir_maestro()}\n"
                f"Para crear un lote nuevo ejecute:\n"
                f"  python -m nivelacion_precios.run_actualizar --nuevo-lote L76_2026-11 --copiar-plantilla"
            )
            return 1
        print(f"[INFO] Lote seleccionado automáticamente (más reciente): {lote_objetivo}")

    ruta_maestro = Path(args.maestro) if args.maestro else None
    ejecutar_lote(
        lote=lote_objetivo,
        ruta_maestro=ruta_maestro,
        dry_run=args.dry_run,
        permitir_parcial=args.permitir_parcial,
        usar_mas_reciente=args.usar_mas_reciente,
        aplicar_ajustes=args.aplicar_ajustes,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
