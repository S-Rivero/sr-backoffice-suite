import sys
from pathlib import Path

from sr_backoffice.core.config_negocio import get_erp_config
from sr_backoffice.conciliaciones_mp.envios import proc_envios as _conc_ve
from sr_backoffice.conciliaciones_mp.envios import out_envios as _pres_ve


def _formatear_moneda(valor) -> str:
    """Formatea un número o Decimal a formato de moneda estándar ($ #,##0.00)."""
    try:
        val = float(valor)
        return f"${val:,.2f}"
    except (ValueError, TypeError):
        return f"${valor}"


def mostrar_resumen_consola(datos_core: dict, mes: str, anio: str) -> None:
    """
    Imprime en consola el desglose detallado multi-banco y el estado de la conciliación.
    """
    plazos_str = datos_core.get("plazos_str", "No detectados")
    df_match_visa = datos_core.get("df_match_visa")
    df_sv_visa = datos_core.get("df_sv_visa")
    df_sp_visa = datos_core.get("df_sp_visa")
    df_match_mp = datos_core.get("df_match_mp")
    df_s_mp = datos_core.get("df_s_mp")
    df_sp_mp = datos_core.get("df_sp_mp")

    n_match_visa = len(df_match_visa) if df_match_visa is not None else 0
    n_sv_visa = len(df_sv_visa) if df_sv_visa is not None else 0
    total_mov_visa = n_match_visa + n_sv_visa

    print(f"\n" + "-" * 62)
    print(f"   RESUMEN DE EJECUCION MULTI-BANCO ({mes}/{anio})")
    print("-" * 62)

    # 1. Plazos consolidados detectados
    print(f"[PLAZOS CONSOLIDADOS DE TARJETAS]")
    print(f"  {plazos_str}\n")

    # 2. Resumen Visa Multi-Banco
    print(f"[CONCILIACION VISA MULTI-BANCO]")
    print(f"  Total movimientos Andreani procesados en Visa: {total_mov_visa}")

    # 2.a Matches por banco
    print(f"\n  * Transacciones Conciliadas por Banco (Matches): {n_match_visa}")
    if df_match_visa is not None and not df_match_visa.empty and "Banco" in df_match_visa.columns:
        total_monto_match = 0.0
        for banco in sorted(df_match_visa["Banco"].dropna().unique()):
            sub = df_match_visa[df_match_visa["Banco"] == banco]
            cnt = len(sub)
            monto = float(sub["Monto Visa ($)"].sum()) if "Monto Visa ($)" in sub.columns else 0.0
            total_monto_match += monto
            print(f"    - {banco}: {cnt} transacciones ({_formatear_moneda(monto)})")
        print(f"    Subtotal Conciliado Visa: {_formatear_moneda(total_monto_match)}")
    else:
        print("    (Sin transacciones conciliadas)")

    # 2.b Fletes pendientes (Solo en Visa) por banco con importes
    print(f"\n  * Detalle de Fletes Pendientes por Banco (Solo en Visa): {n_sv_visa}")
    if df_sv_visa is not None and not df_sv_visa.empty and "Banco" in df_sv_visa.columns:
        total_monto_sv = 0.0
        for banco in sorted(df_sv_visa["Banco"].dropna().unique()):
            sub_sv = df_sv_visa[df_sv_visa["Banco"] == banco]
            cnt_sv = len(sub_sv)
            monto_sv = float(sub_sv["Monto Visa ($)"].sum()) if "Monto Visa ($)" in sub_sv.columns else 0.0
            total_monto_sv += monto_sv
            print(f"    - {banco} ({cnt_sv} pendientes - Total: {_formatear_moneda(monto_sv)}):")
            for _, row in sub_sv.iterrows():
                f_op = str(row.get("Fecha Visa", ""))[:10]
                comp = str(row.get("Comprobante", ""))
                imp = row.get("Monto Visa ($)", 0.0)
                print(f"        > Fecha: {f_op} | Cupon: {comp:<8} | Importe: {_formatear_moneda(imp)}")
        print(f"    Subtotal Pendientes Visa: {_formatear_moneda(total_monto_sv)}")
    else:
        print("    (Sin fletes pendientes en extractos Visa)")

    erp_nom = str(get_erp_config().get("nombre", "ERP")).strip() or "ERP"
    df_sp_total = datos_core.get("df_sp_total", df_sp_visa)
    if df_sp_total is not None and not df_sp_total.empty:
        n_sp_tot = len(df_sp_total)
        monto_sp_tot = float(df_sp_total["Monto Contable ($)"].sum()) if "Monto Contable ($)" in df_sp_total.columns else 0.0
        print(f"\n  * Facturas {erp_nom} Pendientes de Cancelar (Total Cartera): {n_sp_tot} comprobantes ({_formatear_moneda(monto_sp_tot)})")

    # 3. Resumen Mercado Pago
    print(f"\n[CONCILIACION MERCADO PAGO]")
    n_match_mp = len(df_match_mp) if df_match_mp is not None else 0
    n_s_mp = len(df_s_mp) if df_s_mp is not None else 0
    n_sp_mp = len(df_sp_mp) if df_sp_mp is not None else 0
    monto_match_mp = float(df_match_mp["Monto MP ($)"].sum()) if df_match_mp is not None and not df_match_mp.empty and "Monto MP ($)" in df_match_mp.columns else 0.0

    print(f"  * Transacciones Conciliadas (Matches): {n_match_mp} ({_formatear_moneda(monto_match_mp)})")
    print(f"  * Solo en Mercado Pago: {n_s_mp} movimientos")
    print(f"  * Facturas {erp_nom} Pendientes en MP: {n_sp_mp} facturas")
    print("-" * 62 + "\n")


def ejecutar(mes: str, anio: str) -> bool:
    """
    Orquestador principal para Conciliacion de Envios Andreani.
    Cruza los 3 insumos de Andreani (Pendientes ERP, Visa Multi-Banco, MP) y genera el reporte final.
    """
    mes_norm = str(mes).strip().zfill(2)
    anio_norm = str(anio).strip()

    print(f"\n====================================================")
    print(f"   ORQUESTADOR CONCILIACION ENVIOS ANDREANI ({mes_norm}/{anio_norm})")
    print(f"====================================================\n")

    datos_core = _conc_ve.ejecutar_matcheo_visa_envios_core(mes_norm, anio_norm)
    if not datos_core:
        print("[ERROR] Fallo el motor de conciliacion de Envios Andreani.")
        return False

    mostrar_resumen_consola(datos_core, mes_norm, anio_norm)
    return _pres_ve.generar_excel_visa_envios(datos_core, mes_norm, anio_norm)


# Alias de compatibilidad
ejecutar_orquestador_visa_envios = ejecutar
ejecutar_orquestador_envios = ejecutar

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("\n[ERROR] Parametros insuficientes.")
        print("Uso: python run_envios.py <MM> <AAAA>")
        print("Ejemplo: python run_envios.py 09 2026\n")
        sys.exit(1)

    arg_mes = sys.argv[1].strip()
    arg_anio = sys.argv[2].strip()

    if not (arg_mes.isdigit() and 1 <= int(arg_mes) <= 12):
        print(f"\n[ERROR] Mes invalido: '{arg_mes}'. Debe ser un numero entre 01 y 12.")
        sys.exit(1)

    if not (arg_anio.isdigit() and len(arg_anio) == 4):
        print(f"\n[ERROR] Anio invalido: '{arg_anio}'. Debe ser un anio de 4 digitos (ej. 2026).")
        sys.exit(1)

    exito = ejecutar(arg_mes, arg_anio)
    sys.exit(0 if exito else 1)
