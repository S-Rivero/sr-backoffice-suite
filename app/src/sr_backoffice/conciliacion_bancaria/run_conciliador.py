"""
Orquestador CLI de Conciliaciones Bancarias (v2 - Pipeline 4 Etapas).
Módulo: conciliacion_bancaria/run_conciliador.py
Responsabilidad: Ejecutable por consola para orquestar la búsqueda flexible,
el parsing con segregación Operativos vs Fiscal/Bancario, la conciliación en 4 etapas
(1 a 1, lotes de fecha y motor in-run con Leave-k-Out) y la emisión del reporte Excel corporativo.
"""

from __future__ import annotations

import argparse
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import List

from sr_backoffice.conciliacion_bancaria.in_banco_comafi import parsear_banco_comafi
from sr_backoffice.conciliacion_bancaria.in_banco_galicia import parsear_banco_galicia
from sr_backoffice.conciliacion_bancaria.in_banco_macro import parsear_banco_macro
from sr_backoffice.conciliacion_bancaria.in_banco_nacion import parsear_banco_nacion
from sr_backoffice.conciliacion_bancaria.in_erp import parsear_erp
from sr_backoffice.conciliacion_bancaria.out_reporte import generar_reporte_conciliacion
from sr_backoffice.conciliacion_bancaria.proc_conciliador import (
    TOLERANCIA_PREDETERMINADA,
    conciliar_movimientos,
)
from sr_backoffice.conciliacion_bancaria.tool_auditor_pdf import (
    auditar_extracto_contra_pdf,
    imprimir_informe_auditoria,
)
from sr_backoffice.conciliacion_bancaria.tool_buscador import (
    buscar_archivos_conciliacion,
    buscar_pdf_resumen,
    es_archivo_erp,
    extraer_periodo_de_nombre,
)
from sr_backoffice.core.config_negocio import get_bancos_config, get_erp_config
from sr_backoffice.core.paths import get_path

REGISTRO_PARSERS_BANCO = {
    "galicia": parsear_banco_galicia,
    "comafi": parsear_banco_comafi,
    "macro": parsear_banco_macro,
    "nacion": parsear_banco_nacion,
}


def _nombre_erp() -> str:
    try:
        nombre = str(get_erp_config().get("nombre", "ERP")).strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def _entidades_habilitadas_default() -> List[str]:
    try:
        cfg_bancos = get_bancos_config()
        habilitadas = [
            str(e).strip().capitalize()
            for e in cfg_bancos.get("entidades_habilitadas", [])
            if str(e).strip()
        ]
        if habilitadas:
            return habilitadas
    except Exception:
        pass
    return ["Galicia", "Comafi", "Macro", "Nacion"]


def ejecutar_conciliacion(
    banco: str = "Galicia",
    periodo: str | None = None,
    tolerancia_pesos: Decimal = TOLERANCIA_PREDETERMINADA,
    ventana_dias: int = 10,
    verbose: bool = True,
) -> Path:
    """
    Ejecuta el pipeline end-to-end de conciliación bancaria para un banco y período.

    Returns:
        Path al libro Excel corporativo generado.
    """
    erp_nom = _nombre_erp()
    banco_key = banco.strip().lower()
    if banco_key not in REGISTRO_PARSERS_BANCO:
        raise NotImplementedError(
            f"[ERROR] El banco '{banco}' aún no tiene un parser registrado.\n"
            f"Bancos disponibles: {list(REGISTRO_PARSERS_BANCO.keys())}."
        )

    parser_banco_func = REGISTRO_PARSERS_BANCO[banco_key]

    if verbose:
        print(f"\n[1/4] Buscando insumos para '{banco}' (Período: {periodo or 'automático'})...")
    path_erp, path_banco, periodo_det = buscar_archivos_conciliacion(banco, periodo)

    if verbose:
        print(f"      - {erp_nom}: {path_erp.name}")
        print(f"      - Banco: {path_banco.name}")
        print(f"      - Período detectado: {periodo_det}")

    if verbose:
        print("\n[2/4] Parseando y segregando Operativos vs Fiscal/Bancario (Decimal)...")
    res_erp = parsear_erp(path_erp, banco=banco)
    try:
        res_banco = parser_banco_func(path_banco, periodo=periodo_det)
    except TypeError:
        res_banco = parser_banco_func(path_banco)

    if verbose:
        print(
            f"      - {erp_nom}: {res_erp['cantidad_movimientos']} movimientos "
            f"(Operativos: {res_erp['totales_por_clase'].get('OPERATIVO', Decimal('0')):,.2f} | "
            f"Fiscal: {res_erp['totales_por_clase'].get('FISCAL_BANCARIO', Decimal('0')):,.2f})"
        )
        print(
            f"      - Banco: {res_banco['cantidad_movimientos']} movimientos "
            f"(Operativos: {res_banco['totales_por_clase'].get('OPERATIVO', Decimal('0')):,.2f} | "
            f"Fiscal: {res_banco['totales_por_clase'].get('FISCAL_BANCARIO', Decimal('0')):,.2f})"
        )

    # Auditoría Preventiva (Pre-flight check contra PDF si existe)
    path_pdf = buscar_pdf_resumen(banco, periodo_det)
    if path_pdf:
        try:
            audit = auditar_extracto_contra_pdf(res_banco, path_pdf, banco=banco, periodo=periodo_det)
            if verbose:
                imprimir_informe_auditoria(audit)
        except Exception as e:
            if verbose:
                print(f"      [AVISO] Auditoría preventiva PDF omitida por error: {e}")
    else:
        if verbose:
            print("      - Auditoría PDF: no se detectó resumen PDF oficial (omitiendo pre-flight check).")

    if verbose:
        print(f"\n[3/4] Ejecutando conciliación en 4 etapas (Tolerancia: ${tolerancia_pesos}, Ventana: {ventana_dias} días)...")
    resultado = conciliar_movimientos(
        res_erp,
        res_banco,
        tolerancia_pesos=tolerancia_pesos,
        ventana_max_dias=ventana_dias,
    )
    resumen = resultado["resumen"]

    if verbose:
        print(f"      - Conciliados Operativos: {resumen['total_operativos_conciliados_cant']} cruces (${resumen['total_operativos_conciliados_importe']:,.2f})")
        print(f"      - Conciliados Fiscales:   {resumen['total_fiscales_conciliados_cant']} bloques ({resumen['total_fiscales_movimientos_banco']} débitos banco)")
        print(f"      - Pendientes en {erp_nom}:    {resumen['pendientes_erp_cant']} partidas")
        print(f"      - Pendientes en Banco:    {resumen['pendientes_banco_cant']} partidas discriminadas")

    if verbose:
        print("\n[4/4] Generando libro corporativo Excel (6 solapas con Cruce Cara a Cara)...")
    ruta_excel = generar_reporte_conciliacion(resultado)

    if verbose:
        print("\n" + "=" * 65)
        print(f"  CONCILIACIÓN FINALIZADA EXITOSAMENTE: {banco.upper()} ({periodo_det})")
        print("=" * 65)
        print(f"  Saldo Extracto Bancario:          ${resumen['saldo_final_banco']:>14,.2f}")
        print(f"  (+) Depósitos en Tránsito:        ${resumen['depositos_en_transito_erp']:>14,.2f}")
        print(f"  (-) Cheques/Débitos en Tránsito:  ${resumen['cheques_en_transito_erp']:>14,.2f}")
        print(f"  (=) SALDO CONCILIADO BANCO:       ${resumen['saldo_conciliado_banco']:>14,.2f}")
        print("-" * 65)
        print(f"  Saldo Libros según {erp_nom}:        ${resumen['saldo_final_erp']:>14,.2f}")
        print(f"  (+) Créditos no Contabilizados:   ${resumen['creditos_no_contabilizados_banco']:>14,.2f}")
        print(f"  (-) Gastos no Contabilizados:     ${resumen['debitos_no_contabilizados_banco']:>14,.2f}")
        for k_g, v_g in sorted(resumen["desglose_gastos_banco"].items()):
            print(f"      * {k_g:33s}: ${v_g:>12,.2f}")
        print(f"  (=) SALDO CONCILIADO {erp_nom.upper()}:       ${resumen['saldo_conciliado_erp']:>14,.2f}")
        print("-" * 65)
        print(f"  Diferencia Conciliación:          ${resumen['diferencia_conciliacion']:>14,.2f}")
        print(f"  (+) Ajuste Tolerancia Redondeo:   ${resumen['ajuste_tolerancia_redondeo']:>14,.2f}")
        print(f"  (=) DIFERENCIA AJUSTADA CUADRADA: ${resumen['diferencia_conciliacion'] + resumen['ajuste_tolerancia_redondeo']:>14,.2f}")
        print(f"  Diferencia Períodos Anteriores:   ${resumen['diferencia_saldos_iniciales']:>14,.2f}")
        cuadre_str = "SÍ (CUADRADO AL CENTAVO)" if resumen["cuadre_exacto"] else "NO (DESVÍO PENDIENTE)"
        print(f"  Cuadre Matemático Exacto:         {cuadre_str}")
        print(f"  Archivo guardado en:              {ruta_excel}")
        print("=" * 65 + "\n")

    return ruta_excel


def ejecutar_todos_los_listos(
    tolerancia_pesos: Decimal = Decimal("10.0"),
    ventana_dias: int = 10,
    verbose: bool = True,
) -> int:
    """
    Escanea todas las carpetas bancarias en `conciliacion_bancaria/1_Entrada`
    y ejecuta la conciliación para cada período que tenga ambos insumos listos.

    Returns:
        Cantidad de períodos conciliados exitosamente.
    """
    dir_entrada = get_path("conciliacion_bancaria", "1_Entrada")

    bancos = _entidades_habilitadas_default()
    vistos_lower = {b.lower() for b in bancos}
    if dir_entrada.exists():
        for d in sorted(dir_entrada.iterdir(), key=lambda x: x.name.lower()):
            if d.is_dir() and not d.name.startswith((".", "_")) and d.name.lower() not in vistos_lower:
                bancos.append(d.name)
                vistos_lower.add(d.name.lower())

    listos = []
    for b in bancos:
        p_lower = get_path("conciliacion_bancaria", f"1_Entrada/{b.lower()}")
        p_orig = dir_entrada / b
        p_b = p_lower if p_lower.exists() else p_orig
        if not p_b.exists():
            continue
        archivos = [f for f in p_b.iterdir() if f.is_file() and not f.name.startswith("~$")]
        periodos = set()
        for f in archivos:
            per_det = extraer_periodo_de_nombre(f.name)
            if per_det:
                periodos.add(per_det)
            else:
                m = re.search(r"(20\d\d)[-_\.]?(0[1-9]|1[0-2])", f.name)
                if m:
                    periodos.add(f"{m.group(1)}-{m.group(2)}")

        for per in sorted(periodos):
            f_erp = [
                f for f in archivos
                if extraer_periodo_de_nombre(f.name) == per and es_archivo_erp(f)
            ]
            f_ban = [
                f for f in archivos
                if extraer_periodo_de_nombre(f.name) == per
                and not es_archivo_erp(f)
                and f.suffix.lower() in [".csv", ".xlsx", ".xls"]
            ]
            if f_erp and f_ban:
                listos.append((b, per))

    if not listos:
        if verbose:
            print("[AVISO] No se encontraron períodos con insumos listos para conciliar.")
        return 0

    if verbose:
        print("=" * 65)
        print(f"  CONCILIACIÓN EN LOTE: {len(listos)} PERÍODOS LISTOS PARA PROCESAR")
        print("=" * 65)

    exitos = 0
    for b, per in listos:
        if verbose:
            print(f"\n>>> Procesando {b} ({per}) <<<")
        try:
            ejecutar_conciliacion(
                banco=b,
                periodo=per,
                tolerancia_pesos=tolerancia_pesos,
                ventana_dias=ventana_dias,
                verbose=verbose,
            )
            exitos += 1
        except Exception as err:
            print(f"[ERROR] Falló {b} ({per}): {err}")

    if verbose:
        print("\n" + "=" * 65)
        print(f"  FIN BATCH: Completados exitosamente {exitos} de {len(listos)} períodos.")
        print("=" * 65 + "\n")

    return exitos


def main():
    parser = argparse.ArgumentParser(description="Orquestador de Conciliación Bancaria (SR BackOffice Suite v2)")
    parser.add_argument("--banco", type=str, default="Galicia", help="Banco a procesar (default: Galicia)")
    parser.add_argument("--periodo", type=str, default=None, help="Período a conciliar (ej: 2026-08 o agosto)")
    parser.add_argument("--tolerancia", type=float, default=10.0, help="Margen de tolerancia en pesos (default: 10.0)")
    parser.add_argument("--ventana", type=int, default=10, help="Ventana máxima de días para match operativo (default: 10)")
    parser.add_argument("--todos", "--batch", action="store_true", help="Concilia en lote todos los bancos y períodos con insumos listos")
    parser.add_argument("--quiet", action="store_true", help="Suprime salida detallada por consola")
    args = parser.parse_args()

    try:
        if args.todos:
            ejecutar_todos_los_listos(
                tolerancia_pesos=Decimal(str(args.tolerancia)),
                ventana_dias=args.ventana,
                verbose=not args.quiet,
            )
        else:
            ejecutar_conciliacion(
                banco=args.banco,
                periodo=args.periodo,
                tolerancia_pesos=Decimal(str(args.tolerancia)),
                ventana_dias=args.ventana,
                verbose=not args.quiet,
            )
    except Exception as e:
        print(f"\n[ERROR CRÍTICO] La conciliación falló: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
