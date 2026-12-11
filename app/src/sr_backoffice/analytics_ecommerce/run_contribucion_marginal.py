import os
import sys
from datetime import datetime
from pathlib import Path

from sr_backoffice.core.paths import get_path
from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.analytics_ecommerce import out_workbook_cm as mod_gen
from sr_backoffice.analytics_ecommerce import proc_datos_cm as resumen_datos

cargar_datos_archivos = mod_gen.cargar_datos_archivos
generar_excel_resumen = mod_gen.generar_excel_resumen

ULTIMO_RESUMEN_EJECUTADO = {}


def parsear_mes_anio(inp_str, es_desde=True):
    """
    Parsea entradas de fecha como MM/AA, MM_AA, MM/AAAA, MM_AAAA o MM.
    Si la entrada esta vacia, retorna el mes por defecto (01 o 12) del año en vigencia.
    Retorna (anio, mes, str_formateado).
    """
    anio_actual = datetime.now().year
    anio_actual_short = datetime.now().strftime("%y")

    inp = inp_str.strip().replace('/', '_').replace('.', '_')
    if not inp:
        mes_def = 1 if es_desde else 12
        return (anio_actual, mes_def, f"{mes_def:02d}_{anio_actual_short}")

    partes = [p for p in inp.split('_') if p]
    if len(partes) == 1:
        mes = int(partes[0])
        anio = anio_actual
    elif len(partes) >= 2:
        mes = int(partes[0])
        anio_val = int(partes[1])
        anio = 2000 + anio_val if anio_val < 100 else anio_val
    else:
        mes = 1 if es_desde else 12
        anio = anio_actual

    anio_short = f"{anio % 100:02d}"
    return (anio, mes, f"{mes:02d}_{anio_short}")

def pedir_entrada(prompt):
    try:
        return input(prompt).strip()
    except (EOFError, KeyboardInterrupt):
        return ""

def ejecutar_resumen_estadisticas(mes_desde=None, anio_desde=None, mes_hasta=None, anio_hasta=None, tiendas=None, incluir_gastos=True):
    """
    Ejecuta la generación del Resumen de Estadísticas de forma directa (no interactiva),
    ideal para llamadas desde la GUI o scripts automatizados.
    
    :param incluir_gastos: Si es True, incluye comisiones y fletes ponderados.
                           Si es False, evalúa comisiones y fletes en $0.00 en memoria
                           para medir la contribución marginal pura de los productos.
    """
    directorio_erp = str(get_path("analytics_ecommerce", "1_Entrada/estadisticas_erp"))
    directorio_salida = str(get_path("analytics_ecommerce", "2_Resultados/contribucion_marginal"))

    print("====================================================")
    print("   SKILL: RESUMEN DE ESTADISTICAS DE PRODUCTOS")
    print("====================================================")

    # Preparar y actualizar los JSONs desde los Excels de entrada
    print("\n--- Actualizando insumos desde Excels de entrada ---")
    resumen_datos.preparar_json_costos(forzar=True)
    if incluir_gastos:
        resumen_datos.preparar_json_gastos(forzar=True)
    print("----------------------------------------------------\n")

    a_d = int(anio_desde) if anio_desde else datetime.now().year
    m_d = int(mes_desde) if mes_desde else 1
    a_h = int(anio_hasta) if anio_hasta else datetime.now().year
    m_h = int(mes_hasta) if mes_hasta else 12

    df_todos = cargar_datos_archivos(
        directorio_origen=directorio_erp,
        anio_desde=a_d,
        mes_desde=m_d,
        anio_hasta=a_h,
        mes_hasta=m_h
    )
    if df_todos.empty:
        print(f"[ERROR] No se encontraron datos de ventas para el período {m_d:02d}/{a_d} a {m_h:02d}/{a_h}.")
        return False

    tiendas_disponibles = resumen_datos.ordenar_tiendas(df_todos['Tienda'].unique())

    if not tiendas or tiendas == "TODAS":
        tiendas_filtro = tiendas_disponibles
        str_tiendas_nom = "TODAS"
    else:
        if isinstance(tiendas, str):
            tiendas_list = [t.strip().lower() for t in tiendas.replace(';', ',').split(',') if t.strip()]
        else:
            tiendas_list = [t.strip().lower() for t in tiendas]
        tiendas_filtro = [t for t in tiendas_list if t in tiendas_disponibles] or tiendas_disponibles
        str_tiendas_nom = "_".join(tiendas_filtro) if len(tiendas_filtro) < len(tiendas_disponibles) else "TODAS"

    str_desde = f"{a_d}_{m_d:02d}"
    str_hasta = f"{a_h}_{m_h:02d}"
    hoy_str = datetime.now().strftime("%d_%m_%y")
    sufijo_gastos = "" if incluir_gastos else " - Sin Gastos"
    nombre_archivo_salida = f"{str_desde}_a_{str_hasta} - Resumen Costos {str_tiendas_nom}{sufijo_gastos} ({hoy_str}).xlsx"
    ruta_salida = os.path.join(directorio_salida, nombre_archivo_salida)

    print(f"Procesando periodo: {m_d:02d}/{a_d} a {m_h:02d}/{a_h}")
    print(f"Tiendas a consolidar: {', '.join(tiendas_filtro)}")
    print(f"Modo gastos de tienda: {'INCLUIDOS (comisiones y envíos)' if incluir_gastos else 'EXCLUIDOS ($0.00 - contribución marginal pura de producto)'}")
    print(f"Archivo de salida: {ruta_salida}")
    print("----------------------------------------------------")

    global ULTIMO_RESUMEN_EJECUTADO
    try:
        res = generar_excel_resumen(
            df_todos=df_todos,
            anio_desde=a_d,
            mes_desde=m_d,
            anio_hasta=a_h,
            mes_hasta=m_h,
            tiendas_filtro=tiendas_filtro,
            ruta_salida_xlsx=ruta_salida,
            ruta_json_gastos=str(get_path("analytics_ecommerce", "1_Entrada/mayor_gastos/gastos_servicios.json")),
            incluir_gastos=incluir_gastos
        )
        if isinstance(res, dict):
            ULTIMO_RESUMEN_EJECUTADO = res
        else:
            ULTIMO_RESUMEN_EJECUTADO = {'ruta_salida': ruta_salida}

        print("====================================================")
        print(" Proceso finalizado con exito.")
        print("====================================================")
        return True
    except Exception as e:
        print(f"\n[ERROR] Ocurrio un error al generar el resumen: {e}")
        return False

def main():
    args = [a for a in sys.argv[1:]]
    incluir_gastos = True
    args_posicionales = []
    
    for a in args:
        if a.lower() in ['--sin-gastos', '--no-gastos', '-sin-gastos', 'sin_gastos']:
            incluir_gastos = False
        elif a.lower() in ['--con-gastos', '-con-gastos', 'con_gastos']:
            incluir_gastos = True
        else:
            args_posicionales.append(a)

    if len(args_posicionales) >= 2:
        # Modo por línea de comandos: python procesar_resumen_estadisticas.py <MM_AA_DESDE> <MM_AA_HASTA> [TIENDAS] [--sin-gastos]
        a_d, m_d, _ = parsear_mes_anio(args_posicionales[0], es_desde=True)
        a_h, m_h, _ = parsear_mes_anio(args_posicionales[1], es_desde=False)
        t_arg = args_posicionales[2] if len(args_posicionales) >= 3 else "TODAS"
        ejecutar_resumen_estadisticas(m_d, a_d, m_h, a_h, t_arg, incluir_gastos=incluir_gastos)
        return

    print("====================================================")
    print("   SKILL: RESUMEN DE ESTADISTICAS DE PRODUCTOS")
    print("====================================================")

    inp_desde = pedir_entrada("Fecha DESDE en formato MM/AA (Ej: 04/26) [Enter=inicio año]: ")
    anio_desde, mes_desde, _ = parsear_mes_anio(inp_desde, es_desde=True)

    inp_hasta = pedir_entrada("Fecha HASTA en formato MM/AA (Ej: 06/26) [Enter=fin año]: ")
    anio_hasta, mes_hasta, _ = parsear_mes_anio(inp_hasta, es_desde=False)

    cods_disp = ", ".join(cfg_analytics.get_codigos_tiendas(solo_habilitadas=True)) or "TODAS"
    inp_tiendas = pedir_entrada(f"Tiendas ({cods_disp}) [Enter = TODAS]: ")

    inp_gastos = pedir_entrada("¿Incluir gastos de tiendas (comisiones y fletes)? (S/N) [Enter = S]: ")
    incluir_gastos_interactivo = False if inp_gastos.strip().lower() in ['n', 'no', 'false', '0'] else True

    ejecutar_resumen_estadisticas(mes_desde, anio_desde, mes_hasta, anio_hasta, inp_tiendas, incluir_gastos=incluir_gastos_interactivo)

if __name__ == "__main__":
    main()
