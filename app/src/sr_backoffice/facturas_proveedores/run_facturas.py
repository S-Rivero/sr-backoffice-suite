"""
facturas_proveedores/run_facturas.py
Orquestador CLI y ejecutable principal del flujo de Facturas de Proveedores.

Pipeline integral (Opción B — core.paths):
1. Aseguramiento de directorios físicos en disco (dropzones, auxiliares, archivo).
2. Carga de identidades fiscales históricas para deduplicación estricta (Capa 1).
3. Escaneo y procesamiento de comprobantes PDF en bandejas de entrada de proveedores.
4. Clasificación y archivo físico:
   - Errores / Fallas -> datos/03_Facturas_Proveedores/3_Revisar/error_revision
   - Duplicados       -> datos/03_Facturas_Proveedores/3_Revisar/duplicados
   - Nuevos Válidos   -> PROV_ARCHIVE_DIR/{AAAA}/{AAAA-MM}/{Canonico}
5. Generación de libros Excel con sistema de diseño corporativo:
   - datos/03_Facturas_Proveedores/2_Resultados/Facturas_Proveedores_Lote_Actual.xlsx (+ Lote_Anterior)
   - PROV_ARCHIVE_DIR/Indice_Facturas_Proveedores.xlsx
   - datos/03_Facturas_Proveedores/2_Resultados/Facturas_Proveedores_Pendientes_ERP.xlsx
6. Reporte en consola con métricas cuantitativas y sumatorias fiscales con Decimal.
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, Union

try:
    import openpyxl
except ModuleNotFoundError:
    openpyxl = None

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.core.paths import get_external_path, get_path
from sr_backoffice.facturas_proveedores.out_excel_facturas import (
    actualizar_indice_maestro,
    generar_excel_lote_actual,
    generar_excel_pendientes_erp,
)
from sr_backoffice.facturas_proveedores.proc_archivo_pdf import (
    archivar_pdf_cronologico,
    asegurar_archivo_cerrado,
    mover_a_duplicados,
    mover_a_error,
)
from sr_backoffice.facturas_proveedores.proc_facturas import (
    REGISTRO_PROVEEDORES,
    obtener_tupla_identidad,
    procesar_factura_proveedor,
    to_decimal,
)
from sr_backoffice.facturas_proveedores.proc_pendientes_erp import calcular_pendientes

logger = logging.getLogger("sr_backoffice.facturas_proveedores.run_facturas")


# ----------------------------------------------------------------------
# HELPERS DE FORMATO Y DIRECTORIOS
# ----------------------------------------------------------------------
def formatear_moneda(val: Decimal) -> str:
    """Formatea un Decimal al estándar monetario argentino ($ 1.234,56)."""
    s = f"{val:,.2f}"
    s = s.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"$ {s}"


def asegurar_directorios_proveedores() -> None:
    """Garantiza la existencia física de dropzones, auxiliares y archivo cronológico."""
    carpetas = [
        get_external_path("PROV_ARCHIVE_DIR"),
        get_path("facturas_proveedores", "2_Resultados"),
        get_path("facturas_proveedores", "3_Revisar/duplicados"),
        get_path("facturas_proveedores", "3_Revisar/error_revision"),
        get_path("facturas_proveedores", "_cache"),
    ]
    for prov_cfg in REGISTRO_PROVEEDORES.values():
        carpetas.append(get_path("facturas_proveedores", f"1_Entrada/{prov_cfg['carpeta']}"))

    for d in carpetas:
        d.mkdir(parents=True, exist_ok=True)


# ----------------------------------------------------------------------
# DEDUPLICACIÓN FISCAL HISTÓRICA (CAPA 1)
# ----------------------------------------------------------------------
def cargar_identidades_historicas(path_indice: Union[str, Path]) -> Set[Tuple[str, ...]]:
    """
    Carga el conjunto de tuplas de identidad fiscal de comprobantes históricos
    desde Indice_Facturas_Proveedores.xlsx si el archivo existe.
    """
    identidades: Set[Tuple[str, ...]] = set()
    p = Path(path_indice)
    if not p.exists() or openpyxl is None:
        return identidades

    try:
        asegurar_archivo_cerrado(p)
        wb = openpyxl.load_workbook(p, data_only=True)
        ws = wb.active
        if not ws or ws.max_row < 2:
            wb.close()
            return identidades

        col_map: Dict[str, int] = {}
        for idx, cell in enumerate(ws[1]):
            if cell.value:
                col_map[str(cell.value).strip().lower()] = idx

        def _val(row_vals: Tuple[Any, ...], *names: str) -> str:
            for name in names:
                n_low = name.lower()
                if n_low in col_map:
                    idx = col_map[n_low]
                    if idx < len(row_vals):
                        v = row_vals[idx]
                        return str(v or "").strip()
            return ""

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or all(v is None or str(v).strip() == "" for v in row):
                continue

            pv = _val(row, "pto venta", "ptoventa", "punto venta")
            tipo = _val(row, "tipo erp", "tipo", "tipo comprobante").upper()
            if not tipo:
                for col_k, col_idx in col_map.items():
                    if col_k.startswith("tipo ") and col_idx < len(row):
                        tipo = str(row[col_idx] or "").strip().upper()
                        if tipo:
                            break
            nro = _val(row, "nro comprobante", "nrocomp", "numero comprobante", "número comprobante")
            cae = _val(row, "c.a.e.", "cae", "c.a.e")
            cuit = _val(row, "cuit proveedor", "cuit", "cuit emisor")

            if not pv and not nro and not cae and not cuit:
                continue

            row_datos = {
                "PtoVenta": pv,
                "Tipo": tipo,
                "NroComp": nro,
                "CAE": cae,
                "CUIT": cuit,
            }
            tupla_std = obtener_tupla_identidad(row_datos)
            identidades.add(tupla_std)

            pv_clean = re.sub(r"\D", "", pv)
            pv_norm = pv_clean.lstrip("0") if pv_clean else pv
            nro_clean = re.sub(r"\D", "", nro)
            nro_norm = nro_clean.lstrip("0") if nro_clean else nro
            cae_clean = re.sub(r"\D", "", cae)
            cuit_clean = re.sub(r"\D", "", cuit)

            if cae_clean:
                identidades.add((pv_norm, tipo, nro_norm, cae_clean))
                identidades.add(("PRIMARY", pv_norm, tipo, nro_norm, cae_clean))
            else:
                identidades.add((cuit_clean, pv_norm, tipo, nro_norm))
                identidades.add(("FALLBACK", cuit_clean, pv_norm, tipo, nro_norm))

        wb.close()
    except Exception as exc:
        logger.warning("Aviso al cargar histórico desde %s: %s", p.name, exc)

    return identidades


def es_comprobante_duplicado(
    datos: Dict[str, Any],
    identidades: Set[Tuple[str, ...]],
) -> bool:
    """Evalúa si el comprobante ya existe en el archivo histórico o lote actual."""
    t_std = obtener_tupla_identidad(datos)
    if t_std in identidades:
        return True

    pv = str(datos.get("PtoVenta", "") or "").strip()
    tipo = str(datos.get("Tipo", "") or "").strip().upper()
    nro = str(datos.get("NroComp", "") or "").strip()
    cae = str(datos.get("CAE", "") or "").strip()
    cuit = str(datos.get("CUIT", "") or "").strip()

    pv_clean = re.sub(r"\D", "", pv)
    pv_norm = pv_clean.lstrip("0") if pv_clean else pv
    nro_clean = re.sub(r"\D", "", nro)
    nro_norm = nro_clean.lstrip("0") if nro_clean else nro
    cae_clean = re.sub(r"\D", "", cae)
    cuit_clean = re.sub(r"\D", "", cuit)

    if cae_clean:
        if (pv_norm, tipo, nro_norm, cae_clean) in identidades:
            return True
        if ("PRIMARY", pv_norm, tipo, nro_norm, cae_clean) in identidades:
            return True
    else:
        if (cuit_clean, pv_norm, tipo, nro_norm) in identidades:
            return True
        if ("FALLBACK", cuit_clean, pv_norm, tipo, nro_norm) in identidades:
            return True

    return False


def registrar_identidad(
    datos: Dict[str, Any],
    identidades: Set[Tuple[str, ...]],
) -> None:
    """Registra la identidad fiscal del comprobante para evitar duplicaciones en el mismo lote."""
    t_std = obtener_tupla_identidad(datos)
    identidades.add(t_std)

    pv = str(datos.get("PtoVenta", "") or "").strip()
    tipo = str(datos.get("Tipo", "") or "").strip().upper()
    nro = str(datos.get("NroComp", "") or "").strip()
    cae = str(datos.get("CAE", "") or "").strip()
    cuit = str(datos.get("CUIT", "") or "").strip()

    pv_clean = re.sub(r"\D", "", pv)
    pv_norm = pv_clean.lstrip("0") if pv_clean else pv
    nro_clean = re.sub(r"\D", "", nro)
    nro_norm = nro_clean.lstrip("0") if nro_clean else nro
    cae_clean = re.sub(r"\D", "", cae)
    cuit_clean = re.sub(r"\D", "", cuit)

    if cae_clean:
        identidades.add((pv_norm, tipo, nro_norm, cae_clean))
        identidades.add(("PRIMARY", pv_norm, tipo, nro_norm, cae_clean))
    else:
        identidades.add((cuit_clean, pv_norm, tipo, nro_norm))
        identidades.add(("FALLBACK", cuit_clean, pv_norm, tipo, nro_norm))


# ----------------------------------------------------------------------
# ORQUESTADOR PRINCIPAL DEL PIPELINE
# ----------------------------------------------------------------------
def ejecutar_pipeline_facturas(
    proveedor_filtro: Optional[str] = None,
    dry_run: bool = False,
    verbose: bool = False,
) -> int:
    """
    Ejecuta el pipeline integral de procesamiento de facturas de proveedores.
    Retorna 0 si la ejecución concluyó correctamente, o 1 en caso de error crítico.
    """
    print("=" * 80)
    print("   GESTIÓN AUTOMATIZADA DE FACTURAS DE PROVEEDORES (PDF) - vFinal 2.0")
    if dry_run:
        print("   [MODO DRY-RUN ACTIVADO: Simulación sin modificar archivos ni Excel]")
    print("=" * 80)

    # 1. Asegurar directorios físicos base en disco
    asegurar_directorios_proveedores()

    # 2. Rutas dinámicas Opción B mediante core.paths
    dir_archivo_base = get_external_path("PROV_ARCHIVE_DIR")
    dir_duplicados = get_path("facturas_proveedores", "3_Revisar/duplicados")
    dir_error = get_path("facturas_proveedores", "3_Revisar/error_revision")
    path_indice = dir_archivo_base / "Indice_Facturas_Proveedores.xlsx"
    path_lote_actual = get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Lote_Actual.xlsx")
    path_lote_anterior = get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Lote_Anterior.xlsx")
    path_pendientes = get_path("facturas_proveedores", "2_Resultados/Facturas_Proveedores_Pendientes_ERP.xlsx")

    # 3. Filtrado de proveedores
    proveedores: Dict[str, Dict[str, Any]] = {}
    if proveedor_filtro:
        filtro_limpio = proveedor_filtro.strip().lower()
        for prov_k, prov_cfg in REGISTRO_PROVEEDORES.items():
            if prov_k.lower() == filtro_limpio or prov_cfg.get("carpeta", "").lower() == filtro_limpio:
                proveedores[prov_k] = prov_cfg
                break
        if not proveedores:
            print(f"\n[ERROR] Proveedor '{proveedor_filtro}' no reconocido.")
            print(f"Proveedores registrados disponibles: {', '.join(REGISTRO_PROVEEDORES.keys())}\n")
            return 1
    else:
        proveedores = dict(REGISTRO_PROVEEDORES)

    # 4. Cargar conjunto de tuplas de identidad históricas
    print("\n>> Cargando historial de comprobantes registrados...")
    identidades_historicas = cargar_identidades_historicas(path_indice)
    print(f"   Historial activo: {len(identidades_historicas)} identificadores indexados.")

    # 5. Iteración sobre las dropzones de los proveedores
    cant_encontrados = 0
    cant_nuevos = 0
    cant_duplicados = 0
    cant_errores = 0

    tot_neto = Decimal("0.00")
    tot_iva = Decimal("0.00")
    tot_percep_iibb = Decimal("0.00")
    tot_percep_iva = Decimal("0.00")
    tot_no_gravado = Decimal("0.00")
    tot_total = Decimal("0.00")

    lote_actual_registros: List[Dict[str, Any]] = []

    for prov_nombre, prov_cfg in proveedores.items():
        carpeta_nombre = prov_cfg.get("carpeta", prov_nombre.lower())
        dir_dropzone = get_path("facturas_proveedores", f"1_Entrada/{carpeta_nombre}")

        if not dir_dropzone.exists():
            dir_dropzone.mkdir(parents=True, exist_ok=True)

        archivos_candidatos: List[Path] = []
        rutas_vistas: Set[Path] = set()
        for patron in ["*.pdf", "*.PDF"]:
            for p in dir_dropzone.glob(patron):
                if p.is_file() and p.resolve() not in rutas_vistas:
                    rutas_vistas.add(p.resolve())
                    archivos_candidatos.append(p)

        archivos_candidatos.sort(key=lambda x: x.name.lower())

        if not archivos_candidatos:
            print(f"\n[INFO] {prov_nombre}: 0 comprobantes en bandeja de entrada ({dir_dropzone.name}/).")
            continue

        print(f"\n>> Procesando {prov_nombre} ({len(archivos_candidatos)} comprobantes en {dir_dropzone.name}/)...")

        for pdf_path in archivos_candidatos:
            cant_encontrados += 1

            # a) Extracción y normalización de datos fiscales
            try:
                datos = procesar_factura_proveedor(pdf_path, prov_nombre)
            except Exception as exc:
                cant_errores += 1
                print(f"  [ERROR / REVISIÓN] {pdf_path.name}: {exc}")
                if not dry_run:
                    dest_err = mover_a_error(pdf_path, dir_error, prov_nombre)
                    if verbose:
                        print(f"    -> Movido a: {dest_err}")
                else:
                    if verbose:
                        print(f"    [DRY-RUN] Se habría movido a {dir_error / pdf_path.name}")
                continue

            # b) Verificación de duplicados contra histórico y lote en curso
            if es_comprobante_duplicado(datos, identidades_historicas):
                cant_duplicados += 1
                comp_str = datos.get("Comprobante") or f"{datos.get('Tipo')} {datos.get('PtoVenta')}-{datos.get('NroComp')}"
                print(f"  [DUPLICADO] {pdf_path.name} ({comp_str}) ya existente.")
                if not dry_run:
                    dest_dup = mover_a_duplicados(pdf_path, dir_duplicados, prov_nombre)
                    if verbose:
                        print(f"    -> Movido a: {dest_dup}")
                else:
                    if verbose:
                        print(f"    [DRY-RUN] Se habría movido a {dir_duplicados / pdf_path.name}")
                continue

            # c) Comprobante nuevo y válido
            registrar_identidad(datos, identidades_historicas)

            if not dry_run:
                dest_arch = archivar_pdf_cronologico(pdf_path, dir_archivo_base, datos)
                datos["RutaArchivo"] = str(dest_arch.resolve())
                print(f"  [ARCHIVADO] {pdf_path.name} -> {dest_arch.name}")
            else:
                canonico = datos.get("ArchivoCanonico", pdf_path.name)
                print(f"  [DRY-RUN VÁLIDO] {pdf_path.name} -> {canonico}")

            lote_actual_registros.append(datos)
            cant_nuevos += 1

            tot_neto += to_decimal(datos.get("NetoGravado"))
            tot_iva += to_decimal(datos.get("IVA21"))
            tot_percep_iibb += to_decimal(datos.get("PercepIIBB"))
            tot_percep_iva += to_decimal(datos.get("PercepIVA"))
            tot_no_gravado += to_decimal(datos.get("NoGravado"))
            tot_total += to_decimal(datos.get("Total"))

    # 6. Generación y actualización de libros Excel
    if cant_nuevos > 0 and not dry_run:
        print("\n>> Generando libros Excel de control...")
        try:
            p_actual = generar_excel_lote_actual(
                registros=lote_actual_registros,
                ruta_lote_actual=path_lote_actual,
                ruta_lote_anterior=path_lote_anterior,
            )
            print(f"  [LOTE ACTUAL] Generado exitosamente: {p_actual.name}")
            if path_lote_anterior.exists():
                print(f"  [LOTE ANTERIOR] Respaldo rotativo preservado: {path_lote_anterior.name}")

            total_acum, total_agregados = actualizar_indice_maestro(
                nuevos_registros=lote_actual_registros,
                ruta_indice=path_indice,
            )
            print(
                f"  [ÍNDICE MAESTRO] Actualizado: {path_indice.name} "
                f"(+{total_agregados} agregados, total acumulado: {total_acum})"
            )
        except Exception as exc:
            print(f"\n[ALERTA ERROR EXCEL] Falló la exportación de libros Excel: {exc}")
            raise
    elif cant_nuevos == 0:
        print("\n[INFO] No se incorporaron nuevos comprobantes válidos. Libros Excel sin cambios.")

    # 6b. Regenerar pendientes de carga en el ERP (solo corridas reales)
    if not dry_run:
        erp_nombre = str(get_erp_config().get("nombre", "ERP") or "ERP").strip() or "ERP"
        try:
            print(f"\n>> Calculando facturas pendientes de carga en {erp_nombre}...")
            pendientes = calcular_pendientes()
            p_pend = generar_excel_pendientes_erp(pendientes, path_pendientes)
            if p_pend:
                print(f"  [PENDIENTES {erp_nombre.upper()}] {p_pend.name}: {len(pendientes)} comprobantes pendientes.")
        except Exception as exc:
            print(f"\n[ALERTA] No se pudieron generar los pendientes de {erp_nombre}: {exc}")

    # 7. Resumen métrico y financiero por consola
    tot_percep_total = tot_percep_iibb + tot_percep_iva

    print("\n" + "=" * 80)
    print("           RESUMEN DE PROCESAMIENTO - FACTURAS DE PROVEEDORES")
    print("=" * 80)
    print(f"  Comprobantes Encontrados:     {cant_encontrados}")
    print(f"  Nuevos Incorporados:          {cant_nuevos}")
    print(f"  Duplicados Descartados:       {cant_duplicados}")
    print(f"  Errores / Para Revisión:      {cant_errores}")
    print("-" * 80)
    print("  TOTALES FISCALES ACUMULADOS (LOTE ACTUAL):")
    print(f"  - Neto Gravado (21%):         {formatear_moneda(tot_neto):>18}")
    print(f"  - IVA (21%):                  {formatear_moneda(tot_iva):>18}")
    print(f"  - Percepciones IIBB:          {formatear_moneda(tot_percep_iibb):>18}")
    print(f"  - Percepciones IVA:           {formatear_moneda(tot_percep_iva):>18}")
    print(f"  - Total Percepciones:         {formatear_moneda(tot_percep_total):>18}")
    print(f"  - No Gravado:                 {formatear_moneda(tot_no_gravado):>18}")
    print("  " + "-" * 46)
    print(f"  - TOTAL FACTURAS:             {formatear_moneda(tot_total):>18}")
    print("=" * 80)

    if dry_run:
        print("  [DRY-RUN] Simulación concluida. Ningún archivo físico fue movido ni alterado.")
        print("=" * 80)

    return 0


# ----------------------------------------------------------------------
# CLI ENTRYPOINT
# ----------------------------------------------------------------------
def main() -> int:
    """Punto de entrada de línea de comandos."""
    parser = argparse.ArgumentParser(
        description="Orquestador ejecutable del flujo integral de Facturas de Proveedores (PDF) - vFinal 2.0.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Ejemplos de uso:
  python run_facturas.py
  python run_facturas.py --proveedor Andreani
  python run_facturas.py --proveedor LinkedStore --dry-run
  python run_facturas.py --dry-run --verbose
        """,
    )
    parser.add_argument(
        "--proveedor",
        type=str,
        default=None,
        help="Procesar un proveedor específico (Andreani, LinkedStore, DLocal, MercadoLibre). Si se omite, procesa todos.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        default=False,
        help="Simulación: valida y extrae datos sin mover archivos físicos ni escribir libros Excel.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        default=False,
        help="Muestra información detallada de cada operación de archivo y extracción.",
    )

    args = parser.parse_args()
    return ejecutar_pipeline_facturas(
        proveedor_filtro=args.proveedor,
        dry_run=args.dry_run,
        verbose=args.verbose,
    )


if __name__ == "__main__":
    sys.exit(main())
