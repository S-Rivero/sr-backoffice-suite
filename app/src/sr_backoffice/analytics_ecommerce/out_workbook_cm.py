import os
import sys
from pathlib import Path
import openpyxl

from sr_backoffice.analytics_ecommerce import proc_datos_cm as resumen_datos
from sr_backoffice.analytics_ecommerce import out_hojas_cm as resumen_hojas
from sr_backoffice.analytics_ecommerce import out_dashboard_cm as resumen_dashboard

# Re-exportar cargar_datos_archivos para retrocompatibilidad total
cargar_datos_archivos = resumen_datos.cargar_datos_archivos

def generar_excel_resumen(df_todos, anio_desde, mes_desde, anio_hasta, mes_hasta, tiendas_filtro, ruta_salida_xlsx, ruta_json_costos=None, ruta_json_gastos=None, ruta_json_distribucion=None, incluir_gastos=True):
    """
    Orquestador principal que genera el archivo Excel final de Resumen de Estadísticas con:
    1. Hoja "Resumen" (Resumen Ejecutivo)
    2. Hoja "Resumen Detallado" (Consolidado por producto con FLETE y Gastos separados)
    3. Hojas por Tienda (dinámicas según tiendas habilitadas en configuración)
    4. Hoja "Lista de Costos"
    """
    dict_costos = resumen_datos.cargar_dict_costos(ruta_json_costos)
    if incluir_gastos:
        datos_gastos = resumen_datos.cargar_gastos_servicios(ruta_json_gastos)
    else:
        print("[INFO] Modo 'Sin Gastos de Tienda': los gastos de comisiones y envíos se establecen en $0.00 en memoria.")
        datos_gastos = {}
    datos_distribucion = resumen_datos.cargar_distribucion_ventas(ruta_json_distribucion, df_todos=df_todos)

    if tiendas_filtro:
        tiendas_filtro_norm = [str(t).strip().lower() for t in tiendas_filtro]
        df_filtrado = df_todos[df_todos['Tienda'].astype(str).str.lower().isin(tiendas_filtro_norm)].copy()
    else:
        df_filtrado = df_todos.copy()

    def en_periodo(row):
        t_val = (row['Anio'], row['Mes'])
        return (anio_desde, mes_desde) <= t_val <= (anio_hasta, mes_hasta)

    df_periodo = df_filtrado[df_filtrado.apply(en_periodo, axis=1)].copy()

    if df_periodo.empty:
        raise ValueError(f"No se encontraron registros para el periodo {mes_desde:02d}/{anio_desde} a {mes_hasta:02d}/{anio_hasta} y tiendas {tiendas_filtro}")

    # Orden de tiendas según configuración de negocio
    tiendas_presentes = resumen_datos.ordenar_tiendas(df_periodo['Tienda'].unique())

    # Orden cronológico descendente (el más reciente primero a la izquierda)
    meses_periodo = sorted(list(set(zip(df_periodo['Anio'], df_periodo['Mes']))), reverse=True)

    # Separar Productos Regulares de Flete
    df_prods = df_periodo[df_periodo['IdProducto'].astype(str).str.strip().str.upper() != 'FLETE'].copy()
    df_flete = df_periodo[df_periodo['IdProducto'].astype(str).str.strip().str.upper() == 'FLETE'].copy()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 0. Hoja "📊 Dashboard y Gráficos" (Primera hoja al inicio)
    ws_dashboard = wb.create_sheet(title="📊 Dashboard y Gráficos")
    filas_dashboard = resumen_dashboard.construir_hoja_dashboard_graficos(
        ws=ws_dashboard,
        tiendas_presentes=tiendas_presentes,
        meses_periodo=meses_periodo,
        df_prods=df_prods,
        df_flete=df_flete,
        dict_costos=dict_costos,
        datos_gastos=datos_gastos,
        datos_distribucion=datos_distribucion
    )

    # 0.1 Hoja "🖨️ Gráficos para Impresión" (Hoja ejecutiva para 1-click print / PDF en A4 Horizontal)
    ws_print = wb.create_sheet(title="🖨️ Gráficos para Impresión")
    resumen_dashboard.construir_hoja_graficos_impresion(
        ws_print=ws_print,
        ws_dashboard=ws_dashboard,
        tiendas_presentes=tiendas_presentes,
        meses_periodo=meses_periodo,
        filas_hdr=filas_dashboard
    )

    # 1. Hoja "Resumen" (Resumen Ejecutivo Mensualizado y Consolidado)
    ws_resumen = wb.create_sheet(title="Resumen")
    resumen_hojas.construir_hoja_resumen_mensual(
        ws=ws_resumen,
        tiendas_presentes=tiendas_presentes,
        meses_periodo=meses_periodo,
        df_prods=df_prods,
        df_flete=df_flete,
        dict_costos=dict_costos,
        datos_gastos=datos_gastos,
        datos_distribucion=datos_distribucion
    )

    # 2. Hoja "Resumen Detallado"
    ws_detallado = wb.create_sheet(title="Resumen Detallado")
    resumen_hojas.construir_hoja_resumen_detallado(
        df_periodo=df_periodo,
        tiendas_presentes=tiendas_presentes,
        dict_costos=dict_costos,
        ws=ws_detallado,
        datos_gastos=datos_gastos,
        meses_periodo=meses_periodo,
        datos_distribucion=datos_distribucion
    )

    # 3. Hojas por Tienda (dinámicas según tiendas presentes)
    for t in tiendas_presentes:
        df_tienda = df_periodo[df_periodo['Tienda'] == t].copy()
        sheet_title = t.upper()
        ws_tienda = wb.create_sheet(title=sheet_title)
        resumen_hojas.construir_hoja_tienda(
            df_tienda=df_tienda,
            tienda_nombre=t,
            meses_periodo=meses_periodo,
            dict_costos=dict_costos,
            ws=ws_tienda,
            datos_gastos=datos_gastos,
            datos_distribucion=datos_distribucion
        )

    # 4. Hoja "Lista de Costos"
    ws_costos = wb.create_sheet(title="Lista de Costos")
    resumen_hojas.construir_hoja_lista_costos(
        dict_costos=dict_costos,
        ws_costos=ws_costos
    )

    # Crear directorio de salida si no existe
    dir_salida = os.path.dirname(ruta_salida_xlsx)
    if dir_salida and not os.path.exists(dir_salida):
        os.makedirs(dir_salida, exist_ok=True)

    try:
        wb.save(ruta_salida_xlsx)
    except PermissionError:
        base, ext = os.path.splitext(ruta_salida_xlsx)
        ruta_salida_alt = f"{base} - Nueva Version{ext}"
        print(f"[AVISO] El archivo destino está abierto en Excel. Guardando como '{os.path.basename(ruta_salida_alt)}'...")
        try:
            wb.save(ruta_salida_alt)
            ruta_salida_xlsx = ruta_salida_alt
        except PermissionError:
            import time
            ts = int(time.time())
            ruta_salida_alt2 = f"{base}_{ts}{ext}"
            wb.save(ruta_salida_alt2)
            ruta_salida_xlsx = ruta_salida_alt2

    print(f"[EXITO] Resumen generado exitosamente en: {ruta_salida_xlsx}")
    
    datos_resumen = resumen_dashboard.calcular_datos_bloque_metricas(
        df_prods=df_prods,
        df_flete=df_flete,
        dict_costos=dict_costos,
        datos_gastos=datos_gastos,
        datos_distribucion=datos_distribucion,
        tiendas_presentes=tiendas_presentes,
        meses=meses_periodo
    )
    return {
        'total_filas': len(df_periodo),
        'ruta_salida': ruta_salida_xlsx,
        'imp_total': datos_resumen['tot_imp_tot'],
        'gastos_total': datos_resumen['tot_gastos_tot'],
        'cm_total': datos_resumen['tot_cm'],
        'cm_pct': datos_resumen['tot_pct_cm']
    }

