# -*- coding: utf-8 -*-
"""
Módulo exclusivo para el cálculo de métricas financieras, gráficos ejecutivos
y rankings Top 10 del Dashboard de Contribución Marginal.

Desacoplado de las hojas operativas contables (resumen_hojas.py) para permitir
modificaciones visuales, de series y métricas sin riesgo de afectar las tablas de tiendas.
"""

import os
import sys
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference, Series

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.analytics_ecommerce import proc_datos_cm as resumen_datos
from sr_backoffice.core import estilos_excel as resumen_estilos

aplicar_estilos_hoja_dashboard = resumen_estilos.aplicar_estilos_hoja_dashboard
aplicar_estilos_hoja_graficos_impresion = resumen_estilos.aplicar_estilos_hoja_graficos_impresion
obtener_nombre_tienda = resumen_datos.obtener_nombre_tienda
obtener_gastos_tienda_mes = resumen_datos.obtener_gastos_tienda_mes
obtener_peso_envio_tienda_mes = resumen_datos.obtener_peso_envio_tienda_mes

# Paleta de Alto Contraste Monocromático (Optimizada para impresión B&N y fotocopiado)
# Se asigna dinámicamente según el orden de tiendas declarado en `core/config_negocio.py`.
ESTILO_BN_TOTAL = {'fill': '475569', 'line': '000000'}
ESTILOS_BN_PALETA = [
    {'fill': 'FFFFFF', 'line': '000000'},
    {'fill': 'D4D4D8', 'line': '333333'},
    {'fill': '71717A', 'line': '18181B'},
    {'fill': '18181B', 'line': '000000'},
    {'fill': 'A1A1AA', 'line': '222222'},
]


def _estilo_bn_para_tienda(codigo_tienda: str, idx_fallback: int = 0) -> dict:
    """Resuelve el estilo monocromático B&N dinámicamente según el orden de tiendas configurado."""
    orden = cfg_analytics.get_orden_tiendas_lower(solo_habilitadas=False)
    cod_low = str(codigo_tienda or "").strip().lower()
    if cod_low in orden:
        pos = orden.index(cod_low)
        return ESTILOS_BN_PALETA[pos % len(ESTILOS_BN_PALETA)]
    return ESTILOS_BN_PALETA[idx_fallback % len(ESTILOS_BN_PALETA)]

# Definición estándar de 15 filas de métricas
METRICS_DEFINITIONS = [
    ("Cantidad de Productos", "CANT_PROD"),
    ("Importe Facturado - Productos", "IMP_PROD"),
    ("Importe Facturado - Flete", "IMP_FLETE"),
    (None, "SPACE"),
    ("Costo de Elaboración", "COSTO_ELAB"),
    ("Gastos - Cargos y Comisiones", "GASTOS_COMIS"),
    ("Gastos - Publicidad", "GASTOS_PUB"),
    ("Gastos - Envios", "GASTOS_ENVIOS"),
    (None, "SPACE"),
    ("Importe Facturado - Total", "IMP_TOTAL"),
    ("Gastos - Total", "GASTOS_TOTAL"),
    (None, "SPACE"),
    ("Contribucion Marginal", "CM"),
    ("Contribucion Marginal (%)", "CM_PCT"),
    (None, "SPACE"),
    ("Peso sobre Contribucion Marginal", "PESO_CM")
]


def colorear_series_columnas(chart, tiendas_presentes, tiene_total=False):
    """
    Aplica escala de grises de alto contraste (blanco a negro con borde nítido)
    a las series de columnas para impresión en blanco y negro y fotocopiado.
    """
    for i, s in enumerate(chart.series):
        if tiene_total:
            estilo = ESTILO_BN_TOTAL if i == 0 else _estilo_bn_para_tienda(tiendas_presentes[i - 1], i - 1)
        else:
            estilo = _estilo_bn_para_tienda(tiendas_presentes[i], i)
        s.graphicalProperties.solidFill = estilo['fill']
        s.graphicalProperties.line.solidFill = estilo['line']
        s.graphicalProperties.line.width = 15000  # Borde visible de ~1.2pt


def colorear_series_lineas(chart, tiendas_presentes, tiene_total=False):
    """
    Aplica escala de grises y suavizado a las series de un gráfico de líneas.
    """
    for i, s in enumerate(chart.series):
        if tiene_total:
            estilo = ESTILO_BN_TOTAL if i == 0 else _estilo_bn_para_tienda(tiendas_presentes[i - 1], i - 1)
        else:
            estilo = _estilo_bn_para_tienda(tiendas_presentes[i], i)
        s.graphicalProperties.line.solidFill = estilo['line']
        s.graphicalProperties.line.width = 25000
        s.smooth = True


def crear_grafico_evolucion(title, data_ref, cats_ref, tiendas_presentes, y_title, x_title, tiene_total=False, grouping="clustered", overlap=None, width=16.5, height=7.5, y_num_format=None):
    """
    Helper modular para crear un gráfico de barras/columnas configurado con estilos monocromáticos
    de alto contraste para impresión y presentación ejecutiva.
    """
    chart = BarChart()
    chart.title = title
    chart.type = "col"
    chart.grouping = grouping
    if overlap is not None:
        chart.overlap = overlap
    chart.style = 10
    chart.y_axis.title = y_title
    chart.x_axis.title = x_title
    if y_num_format:
        chart.y_axis.number_format = y_num_format
    chart.width = width
    chart.height = height
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    colorear_series_columnas(chart, tiendas_presentes, tiene_total=tiene_total)
    return chart


def crear_grafico_evolucion_series(ws, title, cols_series, r_hdr, len_m, cats_ref, tiendas_presentes, y_title, x_title, tiene_total=False, grouping="clustered", overlap=None, width=16.5, height=7.5, y_num_format=None):
    """
    Helper modular para crear gráficos de columnas a partir de columnas no contiguas,
    usando openpyxl Series(Reference(...), title_from_data=True).
    """
    chart = BarChart()
    chart.title = title
    chart.type = "col"
    chart.grouping = grouping
    if overlap is not None:
        chart.overlap = overlap
    chart.style = 10
    chart.y_axis.title = y_title
    chart.x_axis.title = x_title
    if y_num_format:
        chart.y_axis.number_format = y_num_format
    chart.width = width
    chart.height = height
    for c in cols_series:
        ref = Reference(ws, min_col=c, min_row=r_hdr, max_row=r_hdr + len_m)
        s = Series(ref, title_from_data=True)
        chart.series.append(s)
    chart.set_categories(cats_ref)
    colorear_series_columnas(chart, tiendas_presentes, tiene_total=tiene_total)
    return chart


def calcular_desviaciones_serie(datos_por_mes, tiendas_presentes, get_val_func, get_tot_func=None):
    """
    Calcula el promedio del período para cada tienda y para el total general,
    así como la desviación porcentual de cada mes respecto a su respectivo promedio:
    Delta% = (X - X_prom) / abs(X_prom)  (si X_prom != 0, sino 0.0)
    
    Retorna:
    - promedios: {'total': float, 'tiendas': {t: float}}
    - desviaciones_mes: list of dicts con {'anio', 'mes', 'desv_total': float, 'desv_tiendas': {t: float}}
    """
    n = len(datos_por_mes)
    if n == 0:
        return {'total': 0.0, 'tiendas': {t: 0.0 for t in tiendas_presentes}}, []
    
    sum_tot = 0.0
    sum_tiendas = {t: 0.0 for t in tiendas_presentes}
    
    for item in datos_por_mes:
        d = item['datos']
        if get_tot_func is not None:
            sum_tot += get_tot_func(d)
        for t in tiendas_presentes:
            sum_tiendas[t] += get_val_func(d, t)
            
    prom_tot = sum_tot / n if get_tot_func is not None else 0.0
    prom_tiendas = {t: sum_tiendas[t] / n for t in tiendas_presentes}
    
    desviaciones_mes = []
    for item in datos_por_mes:
        d = item['datos']
        if get_tot_func is not None:
            val_tot = get_tot_func(d)
            desv_tot = ((val_tot - prom_tot) / abs(prom_tot)) if prom_tot != 0 else 0.0
        else:
            desv_tot = 0.0
            
        desv_t = {}
        for t in tiendas_presentes:
            val_t = get_val_func(d, t)
            p_t = prom_tiendas[t]
            desv_t[t] = ((val_t - p_t) / abs(p_t)) if p_t != 0 else 0.0
            
        desviaciones_mes.append({
            'anio': item['anio'],
            'mes': item['mes'],
            'desv_total': desv_tot,
            'desv_tiendas': desv_t
        })
        
    return {'total': prom_tot, 'tiendas': prom_tiendas}, desviaciones_mes


def calcular_datos_bloque_metricas(df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion, tiendas_presentes, meses):
    """
    Calcula el consolidado de métricas (productos, flete, costos, comisiones, envíos, CM)
    para una lista de meses especificados [(anio, mes), ...].
    """
    cant_p = {}
    imp_p = {}
    costo_p = {}
    imp_fl = {}
    comis_g = {}
    pub_g = {}
    envios_g = {}

    meses_set = set(meses)
    df_p_sub = df_prods[df_prods.apply(lambda r: (r['Anio'], r['Mes']) in meses_set, axis=1)] if not df_prods.empty else pd.DataFrame()
    df_fl_sub = df_flete[df_flete.apply(lambda r: (r['Anio'], r['Mes']) in meses_set, axis=1)] if not df_flete.empty else pd.DataFrame()

    for t in tiendas_presentes:
        df_t = df_p_sub[df_p_sub['Tienda'] == t] if not df_p_sub.empty else pd.DataFrame()
        c_t = float(df_t['Cantidad'].sum()) if not df_t.empty else 0.0
        i_t = float(df_t['ImporteFacturado'].sum()) if not df_t.empty else 0.0

        costo_t = 0.0
        if not df_t.empty:
            for _, r in df_t.iterrows():
                if 'CostoDirectoTotal' in r and pd.notna(r['CostoDirectoTotal']):
                    costo_t += float(r['CostoDirectoTotal'])
                else:
                    costo_t += (r['Cantidad'] * dict_costos.get((r['IdProducto'], r.get('Anio'), r.get('Mes')), dict_costos.get(r['IdProducto'], 0.0)))

        df_fl_t = df_fl_sub[df_fl_sub['Tienda'] == t] if not df_fl_sub.empty else pd.DataFrame()
        i_fl_t = float(df_fl_t['ImporteFacturado'].sum()) if not df_fl_t.empty else 0.0

        clave_env_comp = cfg_analytics.get_clave_grupo_envio_compartido()
        c_g = sum(obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Cargos-Comisiones'] for (a, m) in meses)
        p_g = sum(obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Publicidad'] for (a, m) in meses)
        e_g = sum(
            obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Envíos'] +
            (obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] * obtener_peso_envio_tienda_mes(datos_distribucion, t, a, m))
            for (a, m) in meses
        )

        cant_p[t] = c_t
        imp_p[t] = i_t
        costo_p[t] = -abs(costo_t)
        imp_fl[t] = i_fl_t
        comis_g[t] = -abs(c_g)
        pub_g[t] = -abs(p_g)
        envios_g[t] = -abs(e_g)

    tot_cant_p = sum(cant_p.values())
    tot_imp_p = sum(imp_p.values())
    tot_costo_p = sum(costo_p.values())
    tot_imp_fl = sum(imp_fl.values())
    tot_comis_g = sum(comis_g.values())
    tot_pub_g = sum(pub_g.values())
    tot_envios_g = sum(envios_g.values())

    dict_imp_tot = {t: imp_p[t] + imp_fl[t] for t in tiendas_presentes}
    dict_gastos_tot = {t: costo_p[t] + comis_g[t] + pub_g[t] + envios_g[t] for t in tiendas_presentes}
    tot_imp_tot = tot_imp_p + tot_imp_fl
    tot_gastos_tot = tot_costo_p + tot_comis_g + tot_pub_g + tot_envios_g

    dict_cm_tot = {t: dict_imp_tot[t] + dict_gastos_tot[t] for t in tiendas_presentes}
    tot_cm = tot_imp_tot + tot_gastos_tot

    dict_pct_cm = {t: (dict_cm_tot[t] / dict_imp_tot[t]) if dict_imp_tot[t] > 0 else 0.0 for t in tiendas_presentes}
    tot_pct_cm = (tot_cm / tot_imp_tot) if tot_imp_tot > 0 else 0.0

    dict_peso_cm = {t: (dict_cm_tot[t] / tot_cm) if tot_cm > 0 else 0.0 for t in tiendas_presentes}

    # Gastos directos de tiendas (Cargos/Comisiones + Publicidad + Envíos en valor positivo)
    dict_gastos_tienda = {t: abs(comis_g[t]) + abs(pub_g[t]) + abs(envios_g[t]) for t in tiendas_presentes}
    tot_gastos_tienda = sum(dict_gastos_tienda.values())
    dict_pct_gastos_tienda = {t: (dict_gastos_tienda[t] / dict_imp_tot[t]) if dict_imp_tot[t] > 0 else 0.0 for t in tiendas_presentes}
    tot_pct_gastos_tienda = (tot_gastos_tienda / tot_imp_tot) if tot_imp_tot > 0 else 0.0

    return {
        'cant_p': cant_p,
        'imp_p': imp_p,
        'costo_p': costo_p,
        'imp_fl': imp_fl,
        'comis_g': comis_g,
        'pub_g': pub_g,
        'envios_g': envios_g,
        'tot_cant_p': tot_cant_p,
        'tot_imp_p': tot_imp_p,
        'tot_costo_p': tot_costo_p,
        'tot_imp_fl': tot_imp_fl,
        'tot_comis_g': tot_comis_g,
        'tot_pub_g': tot_pub_g,
        'tot_envios_g': tot_envios_g,
        'dict_imp_tot': dict_imp_tot,
        'dict_gastos_tot': dict_gastos_tot,
        'tot_imp_tot': tot_imp_tot,
        'tot_gastos_tot': tot_gastos_tot,
        'dict_cm_tot': dict_cm_tot,
        'tot_cm': tot_cm,
        'dict_pct_cm': dict_pct_cm,
        'tot_pct_cm': tot_pct_cm,
        'dict_peso_cm': dict_peso_cm,
        'dict_gastos_tienda': dict_gastos_tienda,
        'tot_gastos_tienda': tot_gastos_tienda,
        'dict_pct_gastos_tienda': dict_pct_gastos_tienda,
        'tot_pct_gastos_tienda': tot_pct_gastos_tienda
    }


def escribir_valores_bloque(ws, start_row, start_col, bd, tiendas_presentes, metrics_definitions=None):
    """
    Escribe las 15 filas de métricas y separadores en la hoja correspondiente.
    """
    if metrics_definitions is None:
        metrics_definitions = METRICS_DEFINITIONS

    row_idx = start_row + 2
    for label, code in metrics_definitions:
        if code == "SPACE":
            row_idx += 1
            continue

        ws.cell(row=row_idx, column=1, value=label)

        if code == "CANT_PROD":
            gen_val = bd['tot_cant_p']
            t_vals = [bd['cant_p'][t] for t in tiendas_presentes]
        elif code == "IMP_PROD":
            gen_val = bd['tot_imp_p']
            t_vals = [bd['imp_p'][t] for t in tiendas_presentes]
        elif code == "IMP_FLETE":
            gen_val = bd['tot_imp_fl']
            t_vals = [bd['imp_fl'][t] for t in tiendas_presentes]
        elif code == "COSTO_ELAB":
            gen_val = bd['tot_costo_p']
            t_vals = [bd['costo_p'][t] for t in tiendas_presentes]
        elif code == "GASTOS_COMIS":
            gen_val = bd['tot_comis_g']
            t_vals = [bd['comis_g'][t] for t in tiendas_presentes]
        elif code == "GASTOS_PUB":
            gen_val = bd['tot_pub_g']
            t_vals = [bd['pub_g'][t] for t in tiendas_presentes]
        elif code == "GASTOS_ENVIOS":
            gen_val = bd['tot_envios_g']
            t_vals = [bd['envios_g'][t] for t in tiendas_presentes]
        elif code == "IMP_TOTAL":
            gen_val = bd['tot_imp_tot']
            t_vals = [bd['dict_imp_tot'][t] for t in tiendas_presentes]
        elif code == "GASTOS_TOTAL":
            gen_val = bd['tot_gastos_tot']
            t_vals = [bd['dict_gastos_tot'][t] for t in tiendas_presentes]
        elif code == "CM":
            gen_val = bd['tot_cm']
            t_vals = [bd['dict_cm_tot'][t] for t in tiendas_presentes]
        elif code == "CM_PCT":
            gen_val = bd['tot_pct_cm']
            t_vals = [bd['dict_pct_cm'][t] for t in tiendas_presentes]
        elif code == "PESO_CM":
            gen_val = 1.0
            t_vals = [bd['dict_peso_cm'][t] for t in tiendas_presentes]

        ws.cell(row=row_idx, column=start_col, value=gen_val)
        for i, tv in enumerate(t_vals):
            ws.cell(row=row_idx, column=start_col + 1 + i, value=tv)

        row_idx += 1


def construir_hoja_dashboard_graficos(ws, tiendas_presentes, meses_periodo, df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion):
    """
    Construye la primera hoja '📊 Dashboard y Gráficos' con:
    1. Esquema simétrico de 11 columnas (Cols A..K):
       - Tabla 1: Evolución de Facturación ($)
       - Tabla 2: Evolución de Gastos de Tiendas ($ y % s/ Facturación)
       - Tabla 3: Evolución de Contribución Marginal ($ y % Margen)
       - Tabla 4: Participación por Canal en Contribución Marginal (%)
    2. Gráficos monocromáticos de alto contraste para impresión y presentación ejecutiva.
    3. Rankings Top 10 Histórico, Últimos 3 Meses y Último Mes.
    """
    meses_crono = sorted(meses_periodo, key=lambda x: (x[0], x[1]))
    num_tiendas = len(tiendas_presentes)
    len_m = len(meses_crono)

    fill_h1 = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_h2 = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    fill_total_col = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")

    font_banner = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    font_sec_title = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_sub_title = Font(name="Calibri", size=10, bold=True, color="2C3E50")
    font_h_table = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold_tot = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    font_body = Font(name="Calibri", size=10)

    thin_border = Side(border_style="thin", color="D9D9D9")
    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # Banner superior expandido sobre cuadrícula de portada (Cols A..X)
    m_min, a_min = meses_crono[0][1], meses_crono[0][0]
    m_max, a_max = meses_crono[-1][1], meses_crono[-1][0]
    str_banner = f"DASHBOARD EJECUTIVO - FACTURACIÓN Y CONTRIBUCIÓN MARGINAL ({m_min:02d}/{a_min} a {m_max:02d}/{a_max})"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=24)
    cell_b = ws.cell(row=1, column=1, value=str_banner)
    cell_b.fill = fill_h1
    cell_b.font = font_banner
    cell_b.alignment = align_center

    # Calcular datos de cada mes en orden cronológico
    datos_por_mes = []
    for (a, m) in meses_crono:
        d = calcular_datos_bloque_metricas(df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion, tiendas_presentes, [(a, m)])
        datos_por_mes.append({'anio': a, 'mes': m, 'datos': d})

    guia_tiendas = " | ".join(f"[{i + 1}] {t.upper()}" for i, t in enumerate(tiendas_presentes))

    # Promedios de período para totales y tiendas
    prom1, _ = calcular_desviaciones_serie(
        datos_por_mes, tiendas_presentes,
        get_val_func=lambda d, t: d['dict_imp_tot'][t],
        get_tot_func=lambda d: d['tot_imp_tot']
    )
    prom2, _ = calcular_desviaciones_serie(
        datos_por_mes, tiendas_presentes,
        get_val_func=lambda d, t: d['dict_gastos_tienda'][t],
        get_tot_func=lambda d: d['tot_gastos_tienda']
    )
    prom3, _ = calcular_desviaciones_serie(
        datos_por_mes, tiendas_presentes,
        get_val_func=lambda d, t: d['dict_cm_tot'][t],
        get_tot_func=lambda d: d['tot_cm']
    )
    prom5, _ = calcular_desviaciones_serie(
        datos_por_mes, tiendas_presentes,
        get_val_func=lambda d, t: d['dict_peso_cm'][t],
        get_tot_func=None
    )

    # ==========================================================
    # SECCIÓN 1: Evolución Facturación ($)
    # ==========================================================
    r1_start = 3
    ws.cell(row=r1_start, column=1, value="1. EVOLUCIÓN DE FACTURACIÓN ($)").font = font_sec_title

    r1_hdr = r1_start + 1
    ws.cell(row=r1_hdr, column=1, value="Mes").alignment = align_center
    ws.cell(row=r1_hdr, column=2, value="Total General").alignment = align_center

    for i, t in enumerate(tiendas_presentes):
        col_store = 4 + i * 2
        ws.cell(row=r1_hdr, column=col_store, value=f"[{i + 1}] {obtener_nombre_tienda(t)}").alignment = align_center

    cols_hdr_t1 = [1, 2] + [4 + i * 2 for i in range(num_tiendas)]
    for c in cols_hdr_t1:
        cell = ws.cell(row=r1_hdr, column=c)
        cell.fill = fill_h2
        cell.font = font_h_table

    # Filas Mensuales
    for idx, item in enumerate(datos_por_mes):
        r = r1_hdr + 1 + idx
        d = item['datos']

        ws.cell(row=r, column=1, value=f"{item['mes']:02d}/{item['anio']}").alignment = align_center
        ws.cell(row=r, column=1).font = font_body
        ws.cell(row=r, column=1).border = border_cell

        cell_tot = ws.cell(row=r, column=2, value=d['tot_imp_tot'])
        cell_tot.font = font_bold_tot
        cell_tot.fill = fill_total_col
        cell_tot.alignment = align_right
        cell_tot.border = border_cell
        cell_tot.number_format = "$#,##0.00"

        for i, t in enumerate(tiendas_presentes):
            col_store = 4 + i * 2
            cell_t = ws.cell(row=r, column=col_store, value=d['dict_imp_tot'][t])
            cell_t.font = font_body
            cell_t.alignment = align_right
            cell_t.border = border_cell
            cell_t.number_format = "$#,##0.00"

    # Fila Promedio Período
    r1_prom = r1_hdr + len_m + 1
    cell_p1_lbl = ws.cell(row=r1_prom, column=1, value="Promedio Período")
    cell_p1_lbl.font = font_bold_tot
    cell_p1_lbl.fill = fill_total_col
    cell_p1_lbl.alignment = align_center
    cell_p1_lbl.border = border_cell

    cell_p1_tot = ws.cell(row=r1_prom, column=2, value=prom1['total'])
    cell_p1_tot.font = font_bold_tot
    cell_p1_tot.fill = fill_total_col
    cell_p1_tot.alignment = align_right
    cell_p1_tot.border = border_cell
    cell_p1_tot.number_format = "$#,##0.00"

    for i, t in enumerate(tiendas_presentes):
        col_store = 4 + i * 2
        cell_p1_t = ws.cell(row=r1_prom, column=col_store, value=prom1['tiendas'][t])
        cell_p1_t.font = font_bold_tot
        cell_p1_t.fill = fill_total_col
        cell_p1_t.alignment = align_right
        cell_p1_t.border = border_cell
        cell_p1_t.number_format = "$#,##0.00"

    # Gráfico Evolución Facturación ($)
    cats1 = Reference(ws, min_col=1, min_row=r1_hdr + 1, max_row=r1_hdr + len_m)
    chart1_col = crear_grafico_evolucion_series(
        ws=ws, title="Evolución Facturación ($) por Tienda",
        cols_series=[4 + i * 2 for i in range(num_tiendas)],
        r_hdr=r1_hdr, len_m=len_m, cats_ref=cats1,
        tiendas_presentes=tiendas_presentes,
        y_title="Facturación ($)", x_title=f"Mes  (Columnas: {guia_tiendas})",
        tiene_total=False, width=16.5, height=7.5
    )
    ws.add_chart(chart1_col, "M3")

    # ==========================================================
    # SECCIÓN 2: Evolución Gastos de Tiendas ($ y %)
    # ==========================================================
    r2_start = r1_prom + 2
    ws.cell(row=r2_start, column=1, value="2. EVOLUCIÓN DE GASTOS DE TIENDAS ($)").font = font_sec_title

    r2_hdr = r2_start + 1
    ws.cell(row=r2_hdr, column=1, value="Mes").alignment = align_center
    ws.cell(row=r2_hdr, column=2, value="Total General").alignment = align_center
    ws.cell(row=r2_hdr, column=3, value="Total General").alignment = align_center

    for i, t in enumerate(tiendas_presentes):
        col_val = 4 + i * 2
        col_pct = 5 + i * 2
        ws.cell(row=r2_hdr, column=col_val, value=f"[{i + 1}] {obtener_nombre_tienda(t)}").alignment = align_center
        ws.cell(row=r2_hdr, column=col_pct, value=f"[{i + 1}] {obtener_nombre_tienda(t)}").alignment = align_center

    for c in range(1, 4 + num_tiendas * 2):
        cell = ws.cell(row=r2_hdr, column=c)
        cell.fill = fill_h2
        cell.font = font_h_table

    # Filas Mensuales
    for idx, item in enumerate(datos_por_mes):
        r = r2_hdr + 1 + idx
        r_t1 = r1_hdr + 1 + idx
        d = item['datos']

        ws.cell(row=r, column=1, value=f"{item['mes']:02d}/{item['anio']}").alignment = align_center
        ws.cell(row=r, column=1).font = font_body
        ws.cell(row=r, column=1).border = border_cell

        cell_tot = ws.cell(row=r, column=2, value=d['tot_gastos_tienda'])
        cell_tot.font = font_bold_tot
        cell_tot.fill = fill_total_col
        cell_tot.alignment = align_right
        cell_tot.border = border_cell
        cell_tot.number_format = "$#,##0.00"

        cell_tot_pct = ws.cell(row=r, column=3, value=f"=B{r}/B{r_t1}")
        cell_tot_pct.font = font_bold_tot
        cell_tot_pct.fill = fill_total_col
        cell_tot_pct.alignment = align_right
        cell_tot_pct.border = border_cell
        cell_tot_pct.number_format = "0.00%"

        for i, t in enumerate(tiendas_presentes):
            col_val = 4 + i * 2
            col_pct = 5 + i * 2
            col_letter = openpyxl.utils.get_column_letter(col_val)

            cell_t = ws.cell(row=r, column=col_val, value=d['dict_gastos_tienda'][t])
            cell_t.font = font_body
            cell_t.alignment = align_right
            cell_t.border = border_cell
            cell_t.number_format = "$#,##0.00"

            cell_t_pct = ws.cell(row=r, column=col_pct, value=f"={col_letter}{r}/{col_letter}{r_t1}")
            cell_t_pct.font = font_body
            cell_t_pct.alignment = align_right
            cell_t_pct.border = border_cell
            cell_t_pct.number_format = "0.00%"

    # Fila Promedio Período
    r2_prom = r2_hdr + len_m + 1
    cell_p2_lbl = ws.cell(row=r2_prom, column=1, value="Promedio Período")
    cell_p2_lbl.font = font_bold_tot
    cell_p2_lbl.fill = fill_total_col
    cell_p2_lbl.alignment = align_center
    cell_p2_lbl.border = border_cell

    cell_p2_tot = ws.cell(row=r2_prom, column=2, value=prom2['total'])
    cell_p2_tot.font = font_bold_tot
    cell_p2_tot.fill = fill_total_col
    cell_p2_tot.alignment = align_right
    cell_p2_tot.border = border_cell
    cell_p2_tot.number_format = "$#,##0.00"

    cell_p2_tot_pct = ws.cell(row=r2_prom, column=3, value=f"=B{r2_prom}/B{r1_prom}")
    cell_p2_tot_pct.font = font_bold_tot
    cell_p2_tot_pct.fill = fill_total_col
    cell_p2_tot_pct.alignment = align_right
    cell_p2_tot_pct.border = border_cell
    cell_p2_tot_pct.number_format = "0.00%"

    for i, t in enumerate(tiendas_presentes):
        col_val = 4 + i * 2
        col_pct = 5 + i * 2
        col_letter = openpyxl.utils.get_column_letter(col_val)

        cell_p2_t = ws.cell(row=r2_prom, column=col_val, value=prom2['tiendas'][t])
        cell_p2_t.font = font_bold_tot
        cell_p2_t.fill = fill_total_col
        cell_p2_t.alignment = align_right
        cell_p2_t.border = border_cell
        cell_p2_t.number_format = "$#,##0.00"

        cell_p2_t_pct = ws.cell(row=r2_prom, column=col_pct, value=f"={col_letter}{r2_prom}/{col_letter}{r1_prom}")
        cell_p2_t_pct.font = font_bold_tot
        cell_p2_t_pct.fill = fill_total_col
        cell_p2_t_pct.alignment = align_right
        cell_p2_t_pct.border = border_cell
        cell_p2_t_pct.number_format = "0.00%"

    # Gráfico Gastos ($) por Tienda
    cats2 = Reference(ws, min_col=1, min_row=r2_hdr + 1, max_row=r2_hdr + len_m)
    chart2_col = crear_grafico_evolucion_series(
        ws=ws, title="Evolución Gastos ($) por Tienda",
        cols_series=[4 + i * 2 for i in range(num_tiendas)],
        r_hdr=r2_hdr, len_m=len_m, cats_ref=cats2,
        tiendas_presentes=tiendas_presentes,
        y_title="Gastos ($)", x_title=f"Mes  (Columnas: {guia_tiendas})",
        tiene_total=False, width=16.5, height=7.5
    )
    ws.add_chart(chart2_col, "M18")

    # ==========================================================
    # SECCIÓN 3: Evolución Contribución Marginal ($ y %)
    # ==========================================================
    r3_start = r2_prom + 2
    ws.cell(row=r3_start, column=1, value="3. EVOLUCIÓN DE CONTRIBUCIÓN MARGINAL ($)").font = font_sec_title

    r3_hdr = r3_start + 1
    ws.cell(row=r3_hdr, column=1, value="Mes").alignment = align_center
    ws.cell(row=r3_hdr, column=2, value="Total General").alignment = align_center
    ws.cell(row=r3_hdr, column=3, value="Total General").alignment = align_center

    for i, t in enumerate(tiendas_presentes):
        col_val = 4 + i * 2
        col_pct = 5 + i * 2
        ws.cell(row=r3_hdr, column=col_val, value=f"[{i + 1}] {obtener_nombre_tienda(t)}").alignment = align_center
        ws.cell(row=r3_hdr, column=col_pct, value=f"[{i + 1}] {obtener_nombre_tienda(t)}").alignment = align_center

    for c in range(1, 4 + num_tiendas * 2):
        cell = ws.cell(row=r3_hdr, column=c)
        cell.fill = fill_h2
        cell.font = font_h_table

    # Filas Mensuales
    for idx, item in enumerate(datos_por_mes):
        r = r3_hdr + 1 + idx
        r_t1 = r1_hdr + 1 + idx
        d = item['datos']

        ws.cell(row=r, column=1, value=f"{item['mes']:02d}/{item['anio']}").alignment = align_center
        ws.cell(row=r, column=1).font = font_body
        ws.cell(row=r, column=1).border = border_cell

        cell_tot = ws.cell(row=r, column=2, value=d['tot_cm'])
        cell_tot.font = font_bold_tot
        cell_tot.fill = fill_total_col
        cell_tot.alignment = align_right
        cell_tot.border = border_cell
        cell_tot.number_format = "$#,##0.00"

        cell_tot_pct = ws.cell(row=r, column=3, value=f"=B{r}/B{r_t1}")
        cell_tot_pct.font = font_bold_tot
        cell_tot_pct.fill = fill_total_col
        cell_tot_pct.alignment = align_right
        cell_tot_pct.border = border_cell
        cell_tot_pct.number_format = "0.0%"

        for i, t in enumerate(tiendas_presentes):
            col_val = 4 + i * 2
            col_pct = 5 + i * 2
            col_letter = openpyxl.utils.get_column_letter(col_val)

            cell_t = ws.cell(row=r, column=col_val, value=d['dict_cm_tot'][t])
            cell_t.font = font_body
            cell_t.alignment = align_right
            cell_t.border = border_cell
            cell_t.number_format = "$#,##0.00"

            cell_t_pct = ws.cell(row=r, column=col_pct, value=f"={col_letter}{r}/{col_letter}{r_t1}")
            cell_t_pct.font = font_body
            cell_t_pct.alignment = align_right
            cell_t_pct.border = border_cell
            cell_t_pct.number_format = "0.0%"

    # Fila Promedio Período
    r3_prom = r3_hdr + len_m + 1
    cell_p3_lbl = ws.cell(row=r3_prom, column=1, value="Promedio Período")
    cell_p3_lbl.font = font_bold_tot
    cell_p3_lbl.fill = fill_total_col
    cell_p3_lbl.alignment = align_center
    cell_p3_lbl.border = border_cell

    cell_p3_tot = ws.cell(row=r3_prom, column=2, value=prom3['total'])
    cell_p3_tot.font = font_bold_tot
    cell_p3_tot.fill = fill_total_col
    cell_p3_tot.alignment = align_right
    cell_p3_tot.border = border_cell
    cell_p3_tot.number_format = "$#,##0.00"

    cell_p3_tot_pct = ws.cell(row=r3_prom, column=3, value=f"=B{r3_prom}/B{r1_prom}")
    cell_p3_tot_pct.font = font_bold_tot
    cell_p3_tot_pct.fill = fill_total_col
    cell_p3_tot_pct.alignment = align_right
    cell_p3_tot_pct.border = border_cell
    cell_p3_tot_pct.number_format = "0.0%"

    for i, t in enumerate(tiendas_presentes):
        col_val = 4 + i * 2
        col_pct = 5 + i * 2
        col_letter = openpyxl.utils.get_column_letter(col_val)

        cell_p3_t = ws.cell(row=r3_prom, column=col_val, value=prom3['tiendas'][t])
        cell_p3_t.font = font_bold_tot
        cell_p3_t.fill = fill_total_col
        cell_p3_t.alignment = align_right
        cell_p3_t.border = border_cell
        cell_p3_t.number_format = "$#,##0.00"

        cell_p3_t_pct = ws.cell(row=r3_prom, column=col_pct, value=f"={col_letter}{r3_prom}/{col_letter}{r1_prom}")
        cell_p3_t_pct.font = font_bold_tot
        cell_p3_t_pct.fill = fill_total_col
        cell_p3_t_pct.alignment = align_right
        cell_p3_t_pct.border = border_cell
        cell_p3_t_pct.number_format = "0.0%"

    # Gráfico CM ($) por Tienda
    cats3 = Reference(ws, min_col=1, min_row=r3_hdr + 1, max_row=r3_hdr + len_m)
    chart3_col = crear_grafico_evolucion_series(
        ws=ws, title="Evolución Contribución Marginal ($) por Tienda",
        cols_series=[4 + i * 2 for i in range(num_tiendas)],
        r_hdr=r3_hdr, len_m=len_m, cats_ref=cats3,
        tiendas_presentes=tiendas_presentes,
        y_title="Contribución ($)", x_title=f"Mes  (Columnas: {guia_tiendas})",
        tiene_total=False, width=16.5, height=7.5
    )
    ws.add_chart(chart3_col, "M33")

    # Gráfico Margen de Contribución (%) (con Total General y Tiendas)
    chart4_col = crear_grafico_evolucion_series(
        ws=ws, title="Evolución Margen de Contribución (%)",
        cols_series=[3] + [5 + i * 2 for i in range(num_tiendas)],
        r_hdr=r3_hdr, len_m=len_m, cats_ref=cats3,
        tiendas_presentes=tiendas_presentes,
        y_title="Margen (%)", x_title=f"Mes  (Columnas: Total | {guia_tiendas})",
        tiene_total=True, width=16.5, height=7.5, y_num_format="0.0%"
    )
    ws.add_chart(chart4_col, "M48")

    # ==========================================================
    # SECCIÓN 4: Participación por Canal en Contribución Marginal (%)
    # ==========================================================
    r5_start = r3_prom + 2
    ws.cell(row=r5_start, column=1, value="4. PARTICIPACIÓN POR CANAL EN CONTRIBUCIÓN MARGINAL (%)").font = font_sec_title

    r5_hdr = r5_start + 1
    ws.cell(row=r5_hdr, column=1, value="Mes").alignment = align_center
    for i, t in enumerate(tiendas_presentes):
        ws.cell(row=r5_hdr, column=2 + i, value=f"[{i + 1}] {obtener_nombre_tienda(t)}").alignment = align_center

    for c in range(1, 2 + num_tiendas):
        cell = ws.cell(row=r5_hdr, column=c)
        cell.fill = fill_h2
        cell.font = font_h_table

    for idx, item in enumerate(datos_por_mes):
        r = r5_hdr + 1 + idx
        d = item['datos']
        ws.cell(row=r, column=1, value=f"{item['mes']:02d}/{item['anio']}").alignment = align_center
        ws.cell(row=r, column=1).font = font_body
        ws.cell(row=r, column=1).border = border_cell

        for i, t in enumerate(tiendas_presentes):
            cell_t = ws.cell(row=r, column=2 + i, value=d['dict_peso_cm'][t])
            cell_t.font = font_body
            cell_t.alignment = align_right
            cell_t.border = border_cell
            cell_t.number_format = "0.0%"

    r5_prom = r5_hdr + len_m + 1
    cell_p5_lbl = ws.cell(row=r5_prom, column=1, value="Promedio Período")
    cell_p5_lbl.font = font_bold_tot
    cell_p5_lbl.fill = fill_total_col
    cell_p5_lbl.alignment = align_center
    cell_p5_lbl.border = border_cell

    for i, t in enumerate(tiendas_presentes):
        cell_p5_t = ws.cell(row=r5_prom, column=2 + i, value=prom5['tiendas'][t])
        cell_p5_t.font = font_bold_tot
        cell_p5_t.fill = fill_total_col
        cell_p5_t.alignment = align_right
        cell_p5_t.border = border_cell
        cell_p5_t.number_format = "0.0%"

    # Gráfico Participación CM (%)
    data5 = Reference(ws, min_col=2, min_row=r5_hdr, max_col=1 + num_tiendas, max_row=r5_hdr + len_m)
    cats5 = Reference(ws, min_col=1, min_row=r5_hdr + 1, max_row=r5_hdr + len_m)
    chart5_col = crear_grafico_evolucion(
        title="Participación por Canal en Contribución Marginal (%)",
        data_ref=data5, cats_ref=cats5, tiendas_presentes=tiendas_presentes,
        y_title="Participación (%)", x_title=f"Mes  (Segmentos: {guia_tiendas})",
        tiene_total=False, grouping="percentStacked", overlap=100, width=16.5, height=7.5
    )
    ws.add_chart(chart5_col, "M63")

    # ==========================================================
    # SECCIONES 5, 6 y 7: RANKINGS TOP 10 TEMPORALES
    # (Histórico período, Últimos 3 meses, Último mes)
    # ==========================================================
    def escribir_bloque_top10(ws_target, start_r, df_sub, dict_c, num_sec, tit_sec, cant_min=5):
        """
        Calcula y renderiza una sección con Top 10 CM ($) a la izquierda (Cols A..G)
        y Top 10 Margen (%) a la derecha (Cols I..O).
        """
        prods_agrup = []
        if not df_sub.empty:
            for id_prod, grp in df_sub.groupby('IdProducto'):
                nom = grp['NombreProducto'].dropna().iloc[-1] if not grp['NombreProducto'].dropna().empty else ""
                c_tot = float(grp['Cantidad'].sum())
                i_tot = float(grp['ImporteFacturado'].sum())
                costo_tot = 0.0
                for _, row in grp.iterrows():
                    if 'CostoDirectoTotal' in row and pd.notna(row['CostoDirectoTotal']):
                        costo_tot += float(row['CostoDirectoTotal'])
                    else:
                        costo_tot += (row['Cantidad'] * dict_c.get((row['IdProducto'], row.get('Anio'), row.get('Mes')), dict_c.get(row['IdProducto'], 0.0)))

                cm_prod = i_tot - abs(costo_tot)
                margen_prod = (cm_prod / i_tot) if i_tot > 0 else 0.0
                prods_agrup.append({
                    'IdProducto': id_prod,
                    'NombreProducto': nom,
                    'Cantidad': c_tot,
                    'ImporteFacturado': i_tot,
                    'CM': cm_prod,
                    'Margen': margen_prod
                })

        df_r = pd.DataFrame(prods_agrup)

        ws_target.cell(row=start_r, column=1, value=f"{num_sec}. {tit_sec.upper()}").font = font_sec_title
        ws_target.cell(row=start_r + 1, column=1, value="TOP 10 PRODUCTOS POR CONTRIBUCIÓN MARGINAL ($)").font = font_sub_title
        ws_target.cell(row=start_r + 1, column=9, value=f"TOP 10 PRODUCTOS POR MEJOR MARGEN % (Mín. {cant_min} unid.)").font = font_sub_title

        cols_headers = ["Rank", "Id Producto", "Nombre Producto", "Cantidad", "Importe ($)", "Cont. Marginal ($)", "Margen (%)"]
        for i_col, h_text in enumerate(cols_headers):
            c_a = ws_target.cell(row=start_r + 2, column=1 + i_col, value=h_text)
            c_a.fill = fill_h2
            c_a.font = font_h_table
            c_a.alignment = align_center

            c_b = ws_target.cell(row=start_r + 2, column=9 + i_col, value=h_text)
            c_b.fill = fill_h2
            c_b.font = font_h_table
            c_b.alignment = align_center

        if not df_r.empty:
            top_cm_df = df_r.sort_values(by='CM', ascending=False).head(10)
            for idx_p, (_, r_p) in enumerate(top_cm_df.iterrows()):
                curr_row = start_r + 3 + idx_p
                ws_target.cell(row=curr_row, column=1, value=f"#{idx_p+1}").alignment = align_center
                ws_target.cell(row=curr_row, column=2, value=str(r_p['IdProducto'])).alignment = align_center
                ws_target.cell(row=curr_row, column=3, value=str(r_p['NombreProducto'])[:30]).alignment = align_left

                cell_cant = ws_target.cell(row=curr_row, column=4, value=r_p['Cantidad'])
                cell_cant.number_format = "#,##0"
                cell_cant.alignment = align_right

                cell_imp = ws_target.cell(row=curr_row, column=5, value=r_p['ImporteFacturado'])
                cell_imp.number_format = "$#,##0.00"
                cell_imp.alignment = align_right

                cell_cm = ws_target.cell(row=curr_row, column=6, value=r_p['CM'])
                cell_cm.number_format = "$#,##0.00"
                cell_cm.alignment = align_right

                cell_mg = ws_target.cell(row=curr_row, column=7, value=r_p['Margen'])
                cell_mg.number_format = "0.0%"
                cell_mg.alignment = align_right

                for col_i in range(1, 8):
                    ws_target.cell(row=curr_row, column=col_i).font = font_body
                    ws_target.cell(row=curr_row, column=col_i).border = border_cell

        if not df_r.empty:
            df_vol = df_r[df_r['Cantidad'] >= cant_min]
            top_mg_df = (df_vol if not df_vol.empty else df_r).sort_values(by='Margen', ascending=False).head(10)
            for idx_p, (_, r_p) in enumerate(top_mg_df.iterrows()):
                curr_row = start_r + 3 + idx_p
                ws_target.cell(row=curr_row, column=9, value=f"#{idx_p+1}").alignment = align_center
                ws_target.cell(row=curr_row, column=10, value=str(r_p['IdProducto'])).alignment = align_center
                ws_target.cell(row=curr_row, column=11, value=str(r_p['NombreProducto'])[:30]).alignment = align_left

                cell_cant = ws_target.cell(row=curr_row, column=12, value=r_p['Cantidad'])
                cell_cant.number_format = "#,##0"
                cell_cant.alignment = align_right

                cell_imp = ws_target.cell(row=curr_row, column=13, value=r_p['ImporteFacturado'])
                cell_imp.number_format = "$#,##0.00"
                cell_imp.alignment = align_right

                cell_cm = ws_target.cell(row=curr_row, column=14, value=r_p['CM'])
                cell_cm.number_format = "$#,##0.00"
                cell_cm.alignment = align_right

                cell_mg = ws_target.cell(row=curr_row, column=15, value=r_p['Margen'])
                cell_mg.number_format = "0.0%"
                cell_mg.alignment = align_right

                for col_i in range(9, 16):
                    ws_target.cell(row=curr_row, column=col_i).font = font_body
                    ws_target.cell(row=curr_row, column=col_i).border = border_cell

        return start_r + 16

    # 5. TOP 10 HISTÓRICO (Período Completo)
    r_pos = max(80, r5_prom + 4)
    r_pos = escribir_bloque_top10(
        ws_target=ws,
        start_r=r_pos,
        df_sub=df_prods,
        dict_c=dict_costos,
        num_sec="5",
        tit_sec=f"TOP 10 HISTÓRICO - PERÍODO COMPLETO ({m_min:02d}/{a_min} a {m_max:02d}/{a_max})",
        cant_min=5
    )

    # 6. TOP 10 ÚLTIMOS 3 MESES
    ult_3 = meses_crono[-3:]
    df_ult_3 = df_prods[df_prods.apply(lambda r: (r['Anio'], r['Mes']) in ult_3, axis=1)]
    m3_i = ult_3[0]
    m3_f = ult_3[-1]
    r_pos = escribir_bloque_top10(
        ws_target=ws,
        start_r=r_pos,
        df_sub=df_ult_3,
        dict_c=dict_costos,
        num_sec="6",
        tit_sec=f"TOP 10 ÚLTIMOS 3 MESES ({m3_i[1]:02d}/{m3_i[0]} a {m3_f[1]:02d}/{m3_f[0]})",
        cant_min=5
    )

    # 7. TOP 10 ÚLTIMO MES
    ult_1 = meses_crono[-1]
    df_ult_1 = df_prods[(df_prods['Anio'] == ult_1[0]) & (df_prods['Mes'] == ult_1[1])]
    escribir_bloque_top10(
        ws_target=ws,
        start_r=r_pos,
        df_sub=df_ult_1,
        dict_c=dict_costos,
        num_sec="7",
        tit_sec=f"TOP 10 ÚLTIMO MES ({ult_1[1]:02d}/{ult_1[0]})",
        cant_min=3
    )

    aplicar_estilos_hoja_dashboard(ws)

    return {
        'r1_hdr': r1_hdr, 'r1_start': r1_start,
        'r2_hdr': r2_hdr, 'r2_start': r2_start,
        'r3_hdr': r3_hdr, 'r3_start': r3_start,
        'r5_hdr': r5_hdr, 'r5_start': r5_start,
        'len_meses': len(meses_crono)
    }


def construir_hoja_graficos_impresion(ws_print, ws_dashboard, tiendas_presentes, meses_periodo, filas_hdr=None):
    """
    Construye la hoja dedicada '🖨️ Gráficos para Impresión' con los 5 gráficos evolutivos
    organizados en cuadrícula ejecutiva de 2 columnas (Facturación/CM a la izquierda, Gastos/Margen a la derecha),
    optimizada para impresión o PDF en A4 Horizontal (Landscape) de 1 página de ancho.
    """
    meses_crono = sorted(meses_periodo, key=lambda x: (x[0], x[1]))
    num_tiendas = len(tiendas_presentes)
    len_m = len(meses_crono)

    fill_h1 = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_h2 = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    font_banner = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    align_center = Alignment(horizontal="center", vertical="center")

    m_min, a_min = meses_crono[0][1], meses_crono[0][0]
    m_max, a_max = meses_crono[-1][1], meses_crono[-1][0]
    guia_tiendas = " | ".join(f"[{i + 1}] {t.upper()}" for i, t in enumerate(tiendas_presentes))

    # Banner Superior Ejecutivo
    ws_print.merge_cells("B1:V1")
    cell_b = ws_print.cell(row=1, column=2, value=f"RESUMEN EJECUTIVO - GRÁFICOS DE GESTIÓN Y EVOLUCIÓN ({m_min:02d}/{a_min} a {m_max:02d}/{a_max})")
    cell_b.fill = fill_h1
    cell_b.font = font_banner
    cell_b.alignment = align_center

    # Subtítulos de Columna
    ws_print.merge_cells("B2:K2")
    c1 = ws_print.cell(row=2, column=2, value="1. FACTURACIÓN Y CONTRIBUCIÓN MARGINAL ($)")
    c1.fill = fill_h2
    c1.font = font_sub_banner
    c1.alignment = align_center

    ws_print.merge_cells("M2:V2")
    c2 = ws_print.cell(row=2, column=13, value="2. GASTOS Y MARGEN DE CONTRIBUCIÓN (%)")
    c2.fill = fill_h2
    c2.font = font_sub_banner
    c2.alignment = align_center

    if filas_hdr is None:
        r1_hdr = 4
        r2_start = r1_hdr + len_m + 3
        r2_hdr = r2_start + 1
        r3_start = r2_hdr + len_m + 3
        r3_hdr = r3_start + 1
        r5_start = r3_hdr + len_m + 3
        r5_hdr = r5_start + 1
    else:
        r1_hdr = filas_hdr['r1_hdr']
        r2_hdr = filas_hdr['r2_hdr']
        r3_hdr = filas_hdr['r3_hdr']
        r5_hdr = filas_hdr.get('r5_hdr', r3_hdr + len_m + 3)

    # Fila 1 de gráficos (Row 3): Facturación ($) a la izquierda, Gastos ($) a la derecha
    cats1 = Reference(ws_dashboard, min_col=1, min_row=r1_hdr + 1, max_row=r1_hdr + len_m)
    ch1 = crear_grafico_evolucion_series(
        ws=ws_dashboard, title="Evolución Facturación ($) por Tienda",
        cols_series=[4 + i * 2 for i in range(num_tiendas)],
        r_hdr=r1_hdr, len_m=len_m, cats_ref=cats1,
        tiendas_presentes=tiendas_presentes,
        y_title="Facturación ($)", x_title=f"Mes  (Columnas: {guia_tiendas})",
        tiene_total=False, width=15.5, height=7.2
    )
    ws_print.add_chart(ch1, "B3")

    cats2 = Reference(ws_dashboard, min_col=1, min_row=r2_hdr + 1, max_row=r2_hdr + len_m)
    ch2 = crear_grafico_evolucion_series(
        ws=ws_dashboard, title="Evolución Gastos ($) por Tienda",
        cols_series=[4 + i * 2 for i in range(num_tiendas)],
        r_hdr=r2_hdr, len_m=len_m, cats_ref=cats2,
        tiendas_presentes=tiendas_presentes,
        y_title="Gastos ($)", x_title=f"Mes  (Columnas: {guia_tiendas})",
        tiene_total=False, width=15.5, height=7.2
    )
    ws_print.add_chart(ch2, "M3")

    # Fila 2 de gráficos (Row 18): Contribución Marginal ($) a la izquierda, Margen (%) a la derecha
    cats3 = Reference(ws_dashboard, min_col=1, min_row=r3_hdr + 1, max_row=r3_hdr + len_m)
    ch3 = crear_grafico_evolucion_series(
        ws=ws_dashboard, title="Evolución Contribución Marginal ($) por Tienda",
        cols_series=[4 + i * 2 for i in range(num_tiendas)],
        r_hdr=r3_hdr, len_m=len_m, cats_ref=cats3,
        tiendas_presentes=tiendas_presentes,
        y_title="Contribución ($)", x_title=f"Mes  (Columnas: {guia_tiendas})",
        tiene_total=False, width=15.5, height=7.2
    )
    ws_print.add_chart(ch3, "B18")

    ch4 = crear_grafico_evolucion_series(
        ws=ws_dashboard, title="Evolución Margen de Contribución (%)",
        cols_series=[3] + [5 + i * 2 for i in range(num_tiendas)],
        r_hdr=r3_hdr, len_m=len_m, cats_ref=cats3,
        tiendas_presentes=tiendas_presentes,
        y_title="Margen (%)", x_title=f"Mes  (Columnas: Total | {guia_tiendas})",
        tiene_total=True, width=15.5, height=7.2, y_num_format="0.0%"
    )
    ws_print.add_chart(ch4, "M18")

    # Fila 3 de gráficos (Row 33): Participación CM (%) a la izquierda
    cats5 = Reference(ws_dashboard, min_col=1, min_row=r5_hdr + 1, max_row=r5_hdr + len_m)
    data5 = Reference(ws_dashboard, min_col=2, min_row=r5_hdr, max_col=1 + num_tiendas, max_row=r5_hdr + len_m)
    ch5 = crear_grafico_evolucion(
        title="Participación por Canal en Contribución Marginal (%)",
        data_ref=data5, cats_ref=cats5, tiendas_presentes=tiendas_presentes,
        y_title="Participación (%)", x_title=f"Mes  (Segmentos: {guia_tiendas})",
        tiene_total=False, grouping="percentStacked", overlap=100, width=15.5, height=7.2
    )
    ws_print.add_chart(ch5, "B33")

    aplicar_estilos_hoja_graficos_impresion(ws_print)
