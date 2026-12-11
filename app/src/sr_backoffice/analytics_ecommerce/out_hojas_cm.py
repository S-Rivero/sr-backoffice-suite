import sys
from pathlib import Path
import openpyxl
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.analytics_ecommerce import proc_datos_cm as resumen_datos
from sr_backoffice.core import estilos_excel as resumen_estilos
from sr_backoffice.analytics_ecommerce import out_dashboard_cm as resumen_dashboard

# Re-exportaciones para retrocompatibilidad total
calcular_datos_bloque_metricas = resumen_dashboard.calcular_datos_bloque_metricas
escribir_valores_bloque = resumen_dashboard.escribir_valores_bloque
METRICS_DEFINITIONS = resumen_dashboard.METRICS_DEFINITIONS
construir_hoja_dashboard_graficos = resumen_dashboard.construir_hoja_dashboard_graficos
construir_hoja_graficos_impresion = resumen_dashboard.construir_hoja_graficos_impresion

obtener_nombre_tienda = resumen_datos.obtener_nombre_tienda
obtener_gastos_tienda_mes = resumen_datos.obtener_gastos_tienda_mes
obtener_peso_envio_tienda_mes = resumen_datos.obtener_peso_envio_tienda_mes

aplicar_estilos_hoja_resumen_ejecutivo = resumen_estilos.aplicar_estilos_hoja_resumen_ejecutivo
aplicar_estilos_hoja_resumen_mensual = resumen_estilos.aplicar_estilos_hoja_resumen_mensual
aplicar_estilos_hoja_resumen_mensual_vertical = resumen_estilos.aplicar_estilos_hoja_resumen_mensual_vertical
aplicar_estilos_hoja_dashboard = resumen_estilos.aplicar_estilos_hoja_dashboard
aplicar_estilos_hoja_resumen = resumen_estilos.aplicar_estilos_hoja_resumen

def construir_hoja_resumen_ejecutivo(ws_resumen, tiendas_presentes, meses_periodo, df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion):
    """
    Construye la hoja inicial 'Resumen' (Resumen Ejecutivo) con métricas consolidadas.
    """
    mes_min, anio_min = meses_periodo[0][1], meses_periodo[0][0]
    mes_max, anio_max = meses_periodo[-1][1], meses_periodo[-1][0]
    str_periodo = f"RESUMEN - Periodo: {mes_min:02d}/{anio_min} - {mes_max:02d}/{anio_max}"
    ws_resumen.append([str_periodo])
    
    header_row = ["Métrica", "", "Total General", ""]
    for t in tiendas_presentes:
        header_row.append(obtener_nombre_tienda(t))
    ws_resumen.append(header_row)

    # Calculos Productos Regulares y Flete
    dict_cant_p = {}
    dict_imp_p = {}
    dict_costo_p = {}
    dict_imp_fl = {}

    tot_cant_p_gen = 0.0
    tot_imp_p_gen = 0.0
    tot_costo_p_gen = 0.0
    tot_imp_fl_gen = 0.0

    for t in tiendas_presentes:
        df_t = df_prods[df_prods['Tienda'] == t]
        c_t = float(df_t['Cantidad'].sum()) if not df_t.empty else 0.0
        i_t = float(df_t['ImporteFacturado'].sum()) if not df_t.empty else 0.0
        
        costo_t = 0.0
        for _, row in df_t.iterrows():
            if 'CostoDirectoTotal' in row and pd.notna(row['CostoDirectoTotal']):
                costo_t += float(row['CostoDirectoTotal'])
            else:
                c_u = dict_costos.get((row['IdProducto'], row.get('Anio'), row.get('Mes')), dict_costos.get(row['IdProducto'], 0.0))
                costo_t += (row['Cantidad'] * c_u)

        df_fl_t = df_flete[df_flete['Tienda'] == t]
        i_fl_t = float(df_fl_t['ImporteFacturado'].sum()) if not df_fl_t.empty else 0.0

        dict_cant_p[t] = c_t
        dict_imp_p[t] = i_t
        dict_costo_p[t] = -abs(costo_t)
        dict_imp_fl[t] = i_fl_t

        tot_cant_p_gen += c_t
        tot_imp_p_gen += i_t
        tot_costo_p_gen += dict_costo_p[t]
        tot_imp_fl_gen += i_fl_t

    # Gastos de Servicios (Cargos y Comisiones, Publicidad, Envios en negativo)
    dict_comis_g = {}
    dict_pub_g = {}
    dict_envios_g = {}

    clave_env_comp = cfg_analytics.get_clave_grupo_envio_compartido()
    for t in tiendas_presentes:
        c_t = sum(obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Cargos-Comisiones'] for (a, m) in meses_periodo) if meses_periodo else 0.0
        p_t = sum(obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Publicidad'] for (a, m) in meses_periodo) if meses_periodo else 0.0
        e_t = sum(
            obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Envíos'] +
            (obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] * obtener_peso_envio_tienda_mes(datos_distribucion, t, a, m))
            for (a, m) in meses_periodo
        ) if meses_periodo else 0.0

        dict_comis_g[t] = -abs(c_t)
        dict_pub_g[t] = -abs(p_t)
        dict_envios_g[t] = -abs(e_t)

    tot_comis_g_gen = sum(dict_comis_g.values())
    tot_pub_g_gen = sum(dict_pub_g.values())
    tot_envios_g_gen = sum(dict_envios_g.values())

    # Bloque 1: Cantidad de Productos, Importe Facturado - Productos, Importe Facturado - Flete
    ws_resumen.append(["Cantidad de Productos", "", tot_cant_p_gen, ""] + [dict_cant_p[t] for t in tiendas_presentes])
    ws_resumen.append(["Importe Facturado - Productos", "", tot_imp_p_gen, ""] + [dict_imp_p[t] for t in tiendas_presentes])
    ws_resumen.append(["Importe Facturado - Flete", "", tot_imp_fl_gen, ""] + [dict_imp_fl[t] for t in tiendas_presentes])

    ws_resumen.append([])  # Fila vacia separadora

    # Bloque 2: Costo de Elaboración, Gastos - Cargos y Comisiones, Gastos - Publicidad, Gastos - Envios (todos negativos)
    ws_resumen.append(["Costo de Elaboración", "", tot_costo_p_gen, ""] + [dict_costo_p[t] for t in tiendas_presentes])
    ws_resumen.append(["Gastos - Cargos y Comisiones", "", tot_comis_g_gen, ""] + [dict_comis_g[t] for t in tiendas_presentes])
    ws_resumen.append(["Gastos - Publicidad", "", tot_pub_g_gen, ""] + [dict_pub_g[t] for t in tiendas_presentes])
    ws_resumen.append(["Gastos - Envios", "", tot_envios_g_gen, ""] + [dict_envios_g[t] for t in tiendas_presentes])

    ws_resumen.append([])  # Fila vacia separadora

    # Bloque 3: Importe Facturado - Total, Gastos - Total (gastos en negativo)
    dict_imp_tot = {t: dict_imp_p[t] + dict_imp_fl[t] for t in tiendas_presentes}
    dict_gastos_tot = {t: dict_costo_p[t] + dict_comis_g[t] + dict_pub_g[t] + dict_envios_g[t] for t in tiendas_presentes}

    tot_imp_tot_gen = tot_imp_p_gen + tot_imp_fl_gen
    tot_gastos_tot_gen = tot_costo_p_gen + tot_comis_g_gen + tot_pub_g_gen + tot_envios_g_gen

    ws_resumen.append(["Importe Facturado - Total", "", tot_imp_tot_gen, ""] + [dict_imp_tot[t] for t in tiendas_presentes])
    ws_resumen.append(["Gastos - Total", "", tot_gastos_tot_gen, ""] + [dict_gastos_tot[t] for t in tiendas_presentes])

    ws_resumen.append([])  # Fila vacia separadora

    # Bloque 4: Contribución Marginal, Contribución Marginal (%), Peso sobre Contribución Marginal
    dict_cm_tot = {t: dict_imp_tot[t] + dict_gastos_tot[t] for t in tiendas_presentes}
    tot_cm_gen = tot_imp_tot_gen + tot_gastos_tot_gen

    pct_cm_gen = (tot_cm_gen / tot_imp_tot_gen) if tot_imp_tot_gen > 0 else 0.0
    dict_pct_cm = {t: (dict_cm_tot[t] / dict_imp_tot[t]) if dict_imp_tot[t] > 0 else 0.0 for t in tiendas_presentes}
    dict_peso_cm = {t: (dict_cm_tot[t] / tot_cm_gen) if tot_cm_gen > 0 else 0.0 for t in tiendas_presentes}

    ws_resumen.append(["Contribucion Marginal", "", tot_cm_gen, ""] + [dict_cm_tot[t] for t in tiendas_presentes])
    ws_resumen.append(["Contribucion Marginal (%)", "", pct_cm_gen, ""] + [dict_pct_cm[t] for t in tiendas_presentes])
    ws_resumen.append([])  # Fila vacia separadora
    ws_resumen.append(["Peso sobre Contribucion Marginal", "", 1.0, ""] + [dict_peso_cm[t] for t in tiendas_presentes])

    aplicar_estilos_hoja_resumen_ejecutivo(ws_resumen)

def construir_hoja_resumen_detallado(df_periodo, tiendas_presentes, dict_costos, ws, datos_gastos=None, meses_periodo=None, datos_distribucion=None):
    """
    Construye la hoja 'Resumen Detallado' separando FLETE debajo de la fila TOTAL GENERAL sin calcular ContMarginal para Flete,
    e incluyendo los gastos de servicios debajo.
    """
    df_prods = df_periodo[df_periodo['IdProducto'].astype(str).str.strip().str.upper() != 'FLETE'].copy()
    df_flete = df_periodo[df_periodo['IdProducto'].astype(str).str.strip().str.upper() == 'FLETE'].copy()

    fill_h1 = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_h2 = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    font_h1_total = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_h2_total = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_h1_other = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_h2_other = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    font_body = Font(name="Calibri", size=10)
    font_total = Font(name="Calibri", size=14, bold=True)
    font_flete = Font(name="Calibri", size=10, italic=True, bold=True)
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_flete = PatternFill(start_color="F9F9F9", end_color="F9F9F9", fill_type="solid")

    thin_border = Side(border_style="thin", color="D9D9D9")
    double_bottom = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    border_total = Border(top=top_thin, bottom=double_bottom, left=thin_border, right=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # Columnas fijas de productos
    ws.cell(row=1, column=1, value="PRODUCTOS")
    ws.cell(row=2, column=1, value="IdProducto")
    ws.cell(row=2, column=2, value="NombreProducto")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws.cell(row=1, column=1).fill = fill_h1
    ws.cell(row=1, column=1).font = font_h1_total
    ws.cell(row=1, column=1).alignment = align_left

    ws.cell(row=2, column=1).fill = fill_h2
    ws.cell(row=2, column=1).font = font_h2_total
    ws.cell(row=2, column=1).alignment = align_center

    ws.cell(row=2, column=2).fill = fill_h2
    ws.cell(row=2, column=2).font = font_h2_total
    ws.cell(row=2, column=2).alignment = align_left

    # ----------------------------------------------------
    # PRE-CÁLCULO DE VENTAS Y GASTOS POR TIENDA Y MES (PARA PRORRATEO)
    # ----------------------------------------------------
    dict_tot_imp_tienda_m = {}
    dict_gastos_tienda_m = {}
    dict_tot_imp_tienda = {}
    dict_tot_gastos_tienda = {}

    clave_env_comp = cfg_analytics.get_clave_grupo_envio_compartido()
    for t in tiendas_presentes:
        df_prods_t = df_prods[df_prods['Tienda'] == t]
        tot_imp_t = 0.0
        tot_g_t = 0.0
        if meses_periodo:
            for (a, m) in meses_periodo:
                df_tm = df_prods_t[(df_prods_t['Anio'] == a) & (df_prods_t['Mes'] == m)]
                imp_tm = float(df_tm['ImporteFacturado'].sum()) if not df_tm.empty else 0.0
                dict_tot_imp_tienda_m[(t, a, m)] = imp_tm
                tot_imp_t += imp_tm

                c_p = obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Cargos-Comisiones'] if datos_gastos else 0.0
                pub_p = obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Publicidad'] if datos_gastos else 0.0
                e_p = (
                    obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Envíos'] +
                    (obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] * obtener_peso_envio_tienda_mes(datos_distribucion, t, a, m))
                ) if datos_gastos else 0.0
                g_m = float(c_p + pub_p + e_p)
                dict_gastos_tienda_m[(t, a, m)] = g_m
                tot_g_t += g_m
        dict_tot_imp_tienda[t] = tot_imp_t
        dict_tot_gastos_tienda[t] = tot_g_t

    grand_tot_imp = sum(dict_tot_imp_tienda.values())
    grand_tot_gastos = sum(dict_tot_gastos_tienda.values())

    spacing_cols = [3]

    # BLOQUE 1: TOTAL GENERAL PERIODO (PRIMERO!)
    ws.cell(row=1, column=4, value="TOTAL PERIODO (Excluye Flete)")
    ws.merge_cells(start_row=1, start_column=4, end_row=1, end_column=11)
    for c in range(4, 12):
        ws.cell(row=1, column=c).fill = fill_h1
        ws.cell(row=1, column=c).font = font_h1_total
        ws.cell(row=1, column=c).alignment = align_center

    total_metrics = ["Total Cantidad", "Total Importe", "Costo Elaboración", "Peso del producto %", "Gasto Tienda", "Precio Prom. Total", "Total ContMarginal", "% Marginal Total"]
    for i, met in enumerate(total_metrics):
        cell_m = ws.cell(row=2, column=4 + i, value=met)
        cell_m.fill = fill_h2
        cell_m.font = font_h2_total
        cell_m.alignment = align_center

    spacing_cols.append(12)
    curr_col = 13

    # BLOQUES POR TIENDA (dinámicos según configuración)
    col_metrics = ["Cantidad", "Importe", "Costo Elaboración", "Peso del producto %", "Gasto Tienda", "Precio Prom.", "ContMarginal", "% Marginal"]

    for t in tiendas_presentes:
        str_tienda = f"TIENDA {t.upper()}"
        ws.cell(row=1, column=curr_col, value=str_tienda)
        ws.merge_cells(start_row=1, start_column=curr_col, end_row=1, end_column=curr_col + 7)
        for c in range(curr_col, curr_col + 8):
            ws.cell(row=1, column=c).fill = fill_h1
            ws.cell(row=1, column=c).font = font_h1_other
            ws.cell(row=1, column=c).alignment = align_center

        for i, met in enumerate(col_metrics):
            cell_m = ws.cell(row=2, column=curr_col + i, value=met)
            cell_m.fill = fill_h2
            cell_m.font = font_h2_other
            cell_m.alignment = align_center

        curr_col += 8
        spacing_cols.append(curr_col)
        curr_col += 1

    # Datos por Producto Regular
    all_ids = sorted(list(set(df_prods['IdProducto'])))
    nombres_dict = df_prods.groupby('IdProducto')['NombreProducto'].last().to_dict()

    piv_cant = df_prods.pivot_table(index='IdProducto', columns='Tienda', values='Cantidad', aggfunc='sum', fill_value=0)
    piv_imp = df_prods.pivot_table(index='IdProducto', columns='Tienda', values='ImporteFacturado', aggfunc='sum', fill_value=0)
    piv_costo = None
    if 'CostoDirectoTotal' in df_prods.columns:
        piv_costo = df_prods.pivot_table(index='IdProducto', columns='Tienda', values='CostoDirectoTotal', aggfunc='sum', fill_value=0.0)

    row_idx = 3
    for id_p in all_ids:
        nombre_p = nombres_dict.get(id_p, "")
        ws.cell(row=row_idx, column=1, value=id_p).alignment = align_center
        ws.cell(row=row_idx, column=2, value=nombre_p).alignment = align_left
        ws.cell(row=row_idx, column=1).font = font_body
        ws.cell(row=row_idx, column=2).font = font_body
        ws.cell(row=row_idx, column=1).border = border_cell
        ws.cell(row=row_idx, column=2).border = border_cell

        costo_u = dict_costos.get(id_p, 0.0)

        # Calcular Totales Acumulados para el producto regular
        tot_p_cant = 0.0
        tot_p_imp = 0.0
        tot_p_costo = 0.0
        tot_p_gasto = 0.0

        dict_prod_tienda = {}
        for t in tiendas_presentes:
            c_t = float(piv_cant.loc[id_p, t]) if (id_p in piv_cant.index and t in piv_cant.columns) else 0.0
            i_t = float(piv_imp.loc[id_p, t]) if (id_p in piv_imp.index and t in piv_imp.columns) else 0.0
            if piv_costo is not None and id_p in piv_costo.index and t in piv_costo.columns:
                costo_t = -float(piv_costo.loc[id_p, t])
            else:
                costo_t = -(c_t * costo_u)

            # Prorrateo mensual de gastos para la tienda t
            gasto_t = 0.0
            if meses_periodo:
                for (a, m) in meses_periodo:
                    df_ptm = df_prods[(df_prods['IdProducto'] == id_p) & (df_prods['Tienda'] == t) & (df_prods['Anio'] == a) & (df_prods['Mes'] == m)]
                    imp_ptm = float(df_ptm['ImporteFacturado'].sum()) if not df_ptm.empty else 0.0
                    tot_imp_tm = dict_tot_imp_tienda_m.get((t, a, m), 0.0)
                    if tot_imp_tm > 0 and imp_ptm != 0.0:
                        peso_ptm = imp_ptm / tot_imp_tm
                        gasto_t -= (dict_gastos_tienda_m.get((t, a, m), 0.0) * peso_ptm)

            peso_t = (i_t / dict_tot_imp_tienda[t]) if dict_tot_imp_tienda.get(t, 0.0) > 0 else 0.0
            prom_t = (i_t / c_t) if c_t > 0 else 0.0
            cm_t = i_t + costo_t + gasto_t
            pct_t = (cm_t / i_t) if i_t > 0 else 0.0

            dict_prod_tienda[t] = {
                'cant': c_t,
                'imp': i_t,
                'costo': costo_t,
                'peso': peso_t,
                'gasto': gasto_t,
                'prom': prom_t,
                'cm': cm_t,
                'pct': pct_t
            }

            tot_p_cant += c_t
            tot_p_imp += i_t
            tot_p_costo += costo_t
            tot_p_gasto += gasto_t

        tot_p_cm = tot_p_imp + tot_p_costo + tot_p_gasto
        tot_p_peso = (tot_p_imp / grand_tot_imp) if grand_tot_imp > 0 else 0.0
        tot_precio_prom = (tot_p_imp / tot_p_cant) if tot_p_cant > 0 else 0.0
        tot_pct_m = (tot_p_cm / tot_p_imp) if tot_p_imp > 0 else 0.0

        # Escribir Bloque Total General (Cols 4-11)
        c_tot_cant = ws.cell(row=row_idx, column=4, value=tot_p_cant)
        c_tot_imp = ws.cell(row=row_idx, column=5, value=tot_p_imp)
        c_tot_costo = ws.cell(row=row_idx, column=6, value=tot_p_costo)
        c_tot_peso = ws.cell(row=row_idx, column=7, value=tot_p_peso)
        c_tot_gasto = ws.cell(row=row_idx, column=8, value=tot_p_gasto)
        c_tot_prom = ws.cell(row=row_idx, column=9, value=tot_precio_prom)
        c_tot_cm = ws.cell(row=row_idx, column=10, value=tot_p_cm)
        c_tot_pct = ws.cell(row=row_idx, column=11, value=tot_pct_m)

        c_tot_cant.number_format = "#,##0"
        c_tot_imp.number_format = "$#,##0.00"
        c_tot_costo.number_format = "$#,##0.00"
        c_tot_peso.number_format = "0.0%"
        c_tot_gasto.number_format = "$#,##0.00"
        c_tot_prom.number_format = "$#,##0.00"
        c_tot_cm.number_format = "$#,##0.00"
        c_tot_pct.number_format = "0.0%"

        for cell in (c_tot_cant, c_tot_imp, c_tot_costo, c_tot_peso, c_tot_gasto, c_tot_prom, c_tot_cm, c_tot_pct):
            cell.font = font_body
            cell.border = border_cell
            cell.alignment = align_right

        # Escribir Bloques por Tienda
        curr_col = 13
        for t in tiendas_presentes:
            d_t = dict_prod_tienda[t]
            c_cant = ws.cell(row=row_idx, column=curr_col, value=d_t['cant'])
            c_imp = ws.cell(row=row_idx, column=curr_col+1, value=d_t['imp'])
            c_costo = ws.cell(row=row_idx, column=curr_col+2, value=d_t['costo'])
            c_peso = ws.cell(row=row_idx, column=curr_col+3, value=d_t['peso'])
            c_gasto = ws.cell(row=row_idx, column=curr_col+4, value=d_t['gasto'])
            c_prom = ws.cell(row=row_idx, column=curr_col+5, value=d_t['prom'])
            c_cm = ws.cell(row=row_idx, column=curr_col+6, value=d_t['cm'])
            c_pct = ws.cell(row=row_idx, column=curr_col+7, value=d_t['pct'])

            c_cant.number_format = "#,##0"
            c_imp.number_format = "$#,##0.00"
            c_costo.number_format = "$#,##0.00"
            c_peso.number_format = "0.0%"
            c_gasto.number_format = "$#,##0.00"
            c_prom.number_format = "$#,##0.00"
            c_cm.number_format = "$#,##0.00"
            c_pct.number_format = "0.0%"

            for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
                cell.font = font_body
                cell.border = border_cell
                cell.alignment = align_right

            curr_col += 8
            curr_col += 1 # Saltar columna de espacio

        row_idx += 1

    # Fila TOTAL GENERAL (Excluye Flete)
    r_tot = row_idx
    c_tot_lbl = ws.cell(row=r_tot, column=1, value="TOTAL GENERAL (PRODUCTOS)")
    ws.cell(row=r_tot, column=2, value="")
    c_tot_lbl.font = font_total
    ws.cell(row=r_tot, column=2).font = font_total
    c_tot_lbl.fill = fill_total
    ws.cell(row=r_tot, column=2).fill = fill_total
    c_tot_lbl.border = border_total
    ws.cell(row=r_tot, column=2).border = border_total
    c_tot_lbl.alignment = align_left

    tot_gen_cant = 0.0
    tot_gen_imp = 0.0
    tot_gen_costo = 0.0
    tot_gen_gasto = 0.0
    tot_gen_cm = 0.0

    curr_col = 13

    for t in tiendas_presentes:
        df_t = df_prods[df_prods['Tienda'] == t]
        sum_cant = float(df_t['Cantidad'].sum())
        sum_imp = float(df_t['ImporteFacturado'].sum())
        if 'CostoDirectoTotal' in df_t.columns and not df_t.empty:
            sum_costo = -float(df_t['CostoDirectoTotal'].sum())
        else:
            sum_costo = 0.0
            for _, r_data in df_t.iterrows():
                cu = dict_costos.get(r_data['IdProducto'], 0.0)
                sum_costo -= (r_data['Cantidad'] * cu)

        sum_gasto = -dict_tot_gastos_tienda.get(t, 0.0)
        sum_cm = sum_imp + sum_costo + sum_gasto
        sum_prom = (sum_imp / sum_cant) if sum_cant > 0 else 0.0
        sum_peso = 1.0 if sum_imp > 0 else 0.0
        sum_pct = (sum_cm / sum_imp) if sum_imp > 0 else 0.0

        c_cant = ws.cell(row=r_tot, column=curr_col, value=sum_cant)
        c_imp = ws.cell(row=r_tot, column=curr_col+1, value=sum_imp)
        c_costo = ws.cell(row=r_tot, column=curr_col+2, value=sum_costo)
        c_peso = ws.cell(row=r_tot, column=curr_col+3, value=sum_peso)
        c_gasto = ws.cell(row=r_tot, column=curr_col+4, value=sum_gasto)
        c_prom = ws.cell(row=r_tot, column=curr_col+5, value=sum_prom)
        c_cm = ws.cell(row=r_tot, column=curr_col+6, value=sum_cm)
        c_pct = ws.cell(row=r_tot, column=curr_col+7, value=sum_pct)

        c_cant.number_format = "#,##0"
        c_imp.number_format = "$#,##0.00"
        c_costo.number_format = "$#,##0.00"
        c_peso.number_format = "0.0%"
        c_gasto.number_format = "$#,##0.00"
        c_prom.number_format = "$#,##0.00"
        c_cm.number_format = "$#,##0.00"
        c_pct.number_format = "0.0%"

        for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
            cell.font = font_total
            cell.fill = fill_total
            cell.border = border_total
            cell.alignment = align_right

        tot_gen_cant += sum_cant
        tot_gen_imp += sum_imp
        tot_gen_costo += sum_costo
        tot_gen_gasto += sum_gasto
        tot_gen_cm += sum_cm

        curr_col += 9

    # Escribir Fila TOTAL GENERAL en Bloque Total (Cols 4-11)
    tot_gen_prom = (tot_gen_imp / tot_gen_cant) if tot_gen_cant > 0 else 0.0
    tot_gen_peso = 1.0 if tot_gen_imp > 0 else 0.0
    tot_gen_pct = (tot_gen_cm / tot_gen_imp) if tot_gen_imp > 0 else 0.0

    c_tot_cant = ws.cell(row=r_tot, column=4, value=tot_gen_cant)
    c_tot_imp = ws.cell(row=r_tot, column=5, value=tot_gen_imp)
    c_tot_costo = ws.cell(row=r_tot, column=6, value=tot_gen_costo)
    c_tot_peso = ws.cell(row=r_tot, column=7, value=tot_gen_peso)
    c_tot_gasto = ws.cell(row=r_tot, column=8, value=tot_gen_gasto)
    c_tot_prom = ws.cell(row=r_tot, column=9, value=tot_gen_prom)
    c_tot_cm = ws.cell(row=r_tot, column=10, value=tot_gen_cm)
    c_tot_pct = ws.cell(row=r_tot, column=11, value=tot_gen_pct)

    c_tot_cant.number_format = "#,##0"
    c_tot_imp.number_format = "$#,##0.00"
    c_tot_costo.number_format = "$#,##0.00"
    c_tot_peso.number_format = "0.0%"
    c_tot_gasto.number_format = "$#,##0.00"
    c_tot_prom.number_format = "$#,##0.00"
    c_tot_cm.number_format = "$#,##0.00"
    c_tot_pct.number_format = "0.0%"

    for cell in (c_tot_cant, c_tot_imp, c_tot_costo, c_tot_peso, c_tot_gasto, c_tot_prom, c_tot_cm, c_tot_pct):
        cell.font = font_total
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_right

    # 1 Fila de Espacio en Blanco antes de FLETE
    row_idx = r_tot + 2

    # Fila FLETE (sin calculo de ContMarginal)
    c_fl_id = ws.cell(row=row_idx, column=1, value="FLETE")
    c_fl_nom = ws.cell(row=row_idx, column=2, value="FLETE / ENVIO")
    c_fl_id.font = font_flete
    c_fl_nom.font = font_flete
    c_fl_id.fill = fill_flete
    c_fl_nom.fill = fill_flete
    c_fl_id.border = border_cell
    c_fl_nom.border = border_cell
    c_fl_id.alignment = align_center
    c_fl_nom.alignment = align_left

    tot_fl_cant = float(df_flete['Cantidad'].sum()) if not df_flete.empty else 0.0
    tot_fl_imp = float(df_flete['ImporteFacturado'].sum()) if not df_flete.empty else 0.0
    tot_fl_prom = (tot_fl_imp / tot_fl_cant) if tot_fl_cant != 0 else 0.0

    c_fl_tot_cant = ws.cell(row=row_idx, column=4, value=tot_fl_cant)
    c_fl_tot_imp = ws.cell(row=row_idx, column=5, value=tot_fl_imp)
    c_fl_tot_costo = ws.cell(row=row_idx, column=6, value=0.0)
    c_fl_tot_peso = ws.cell(row=row_idx, column=7, value="")
    c_fl_tot_gasto = ws.cell(row=row_idx, column=8, value="")
    c_fl_tot_prom = ws.cell(row=row_idx, column=9, value=tot_fl_prom)
    c_fl_tot_cm = ws.cell(row=row_idx, column=10, value="")
    c_fl_tot_pct = ws.cell(row=row_idx, column=11, value="")

    c_fl_tot_cant.number_format = "#,##0"
    c_fl_tot_imp.number_format = "$#,##0.00"
    c_fl_tot_costo.number_format = "$#,##0.00"
    c_fl_tot_prom.number_format = "$#,##0.00"

    for cell in (c_fl_tot_cant, c_fl_tot_imp, c_fl_tot_costo, c_fl_tot_peso, c_fl_tot_gasto, c_fl_tot_prom, c_fl_tot_cm, c_fl_tot_pct):
        cell.font = font_flete
        cell.fill = fill_flete
        cell.border = border_cell
        cell.alignment = align_right

    curr_col = 13
    for t in tiendas_presentes:
        df_fl_t = df_flete[df_flete['Tienda'] == t]
        cant_fl_t = float(df_fl_t['Cantidad'].sum()) if not df_fl_t.empty else 0.0
        imp_fl_t = float(df_fl_t['ImporteFacturado'].sum()) if not df_fl_t.empty else 0.0
        prom_fl_t = (imp_fl_t / cant_fl_t) if cant_fl_t != 0 else 0.0

        c_cant = ws.cell(row=row_idx, column=curr_col, value=cant_fl_t)
        c_imp = ws.cell(row=row_idx, column=curr_col+1, value=imp_fl_t)
        c_costo = ws.cell(row=row_idx, column=curr_col+2, value=0.0)
        c_peso = ws.cell(row=row_idx, column=curr_col+3, value="")
        c_gasto = ws.cell(row=row_idx, column=curr_col+4, value="")
        c_prom = ws.cell(row=row_idx, column=curr_col+5, value=prom_fl_t)
        c_cm = ws.cell(row=row_idx, column=curr_col+6, value="")
        c_pct = ws.cell(row=row_idx, column=curr_col+7, value="")

        c_cant.number_format = "#,##0"
        c_imp.number_format = "$#,##0.00"
        c_costo.number_format = "$#,##0.00"
        c_prom.number_format = "$#,##0.00"

        for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
            cell.font = font_flete
            cell.fill = fill_flete
            cell.border = border_cell
            cell.alignment = align_right

        curr_col += 9

    # ----------------------------------------------------
    # BLOQUE GASTOS (debajo de Flete/Totales)
    # ----------------------------------------------------
    fill_gastos = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    font_gastos_title = Font(name="Calibri", size=13, bold=True, color="1F4E78")
    font_gastos = Font(name="Calibri", size=10, bold=True)

    row_idx += 2

    items_gastos = [
        ("GASTOS_COMIS", "Gastos - Cargos y Comisiones", "COMIS"),
        ("GASTOS_PUB", "Gastos - Publicidad", "PUB"),
        ("GASTOS_ENVIOS", "Gastos - Envios", "ENVIOS"),
        ("GASTOS_TOTAL", "Gastos - Total", "TOTAL")
    ]

    dict_comis_periodo = {}
    dict_pub_periodo = {}
    dict_envios_periodo = {}
    dict_tot_periodo = {}

    for t in tiendas_presentes:
        c_p = sum(obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Cargos-Comisiones'] for (a, m) in meses_periodo) if meses_periodo and datos_gastos else 0.0
        p_p = sum(obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Publicidad'] for (a, m) in meses_periodo) if meses_periodo and datos_gastos else 0.0
        e_p = sum(
            obtener_gastos_tienda_mes(datos_gastos, t, a, m)['Envíos'] +
            (obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] * obtener_peso_envio_tienda_mes(datos_distribucion, t, a, m))
            for (a, m) in meses_periodo
        ) if meses_periodo and datos_gastos else 0.0

        dict_comis_periodo[t] = -abs(c_p)
        dict_pub_periodo[t] = -abs(p_p)
        dict_envios_periodo[t] = -abs(e_p)
        dict_tot_periodo[t] = -abs(c_p + p_p + e_p)

    tot_gen_comis = sum(dict_comis_periodo.values())
    tot_gen_pub = sum(dict_pub_periodo.values())
    tot_gen_envios = sum(dict_envios_periodo.values())
    tot_gen_gastos = sum(dict_tot_periodo.values())

    for g_id, g_nom, g_key in items_gastos:
        c_g_id = ws.cell(row=row_idx, column=1, value=g_id)
        c_g_nom = ws.cell(row=row_idx, column=2, value=g_nom)

        c_g_id.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
        c_g_nom.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
        c_g_id.fill = fill_gastos
        c_g_nom.fill = fill_gastos
        c_g_id.border = border_cell
        c_g_nom.border = border_cell
        c_g_id.alignment = align_center
        c_g_nom.alignment = align_left

        if g_key == "COMIS":
            tot_g_val = tot_gen_comis
        elif g_key == "PUB":
            tot_g_val = tot_gen_pub
        elif g_key == "ENVIOS":
            tot_g_val = tot_gen_envios
        else: # TOTAL
            tot_g_val = tot_gen_gastos

        c_tot_cant = ws.cell(row=row_idx, column=4, value="")
        c_tot_imp = ws.cell(row=row_idx, column=5, value="")
        c_tot_costo = ws.cell(row=row_idx, column=6, value="")
        c_tot_peso = ws.cell(row=row_idx, column=7, value="")
        c_tot_gasto = ws.cell(row=row_idx, column=8, value=tot_g_val)
        c_tot_prom = ws.cell(row=row_idx, column=9, value="")
        c_tot_cm = ws.cell(row=row_idx, column=10, value="")
        c_tot_pct = ws.cell(row=row_idx, column=11, value="")

        c_tot_gasto.number_format = "$#,##0.00"

        for cell in (c_tot_cant, c_tot_imp, c_tot_costo, c_tot_peso, c_tot_gasto, c_tot_prom, c_tot_cm, c_tot_pct):
            cell.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
            cell.fill = fill_gastos
            cell.border = border_cell
            cell.alignment = align_right

        curr_col = 13
        for t in tiendas_presentes:
            if g_key == "COMIS":
                val_t = dict_comis_periodo[t]
            elif g_key == "PUB":
                val_t = dict_pub_periodo[t]
            elif g_key == "ENVIOS":
                val_t = dict_envios_periodo[t]
            else: # TOTAL
                val_t = dict_tot_periodo[t]

            c_cant = ws.cell(row=row_idx, column=curr_col, value="")
            c_imp = ws.cell(row=row_idx, column=curr_col+1, value="")
            c_costo = ws.cell(row=row_idx, column=curr_col+2, value="")
            c_peso = ws.cell(row=row_idx, column=curr_col+3, value="")
            c_gasto = ws.cell(row=row_idx, column=curr_col+4, value=val_t)
            c_prom = ws.cell(row=row_idx, column=curr_col+5, value="")
            c_cm = ws.cell(row=row_idx, column=curr_col+6, value="")
            c_pct = ws.cell(row=row_idx, column=curr_col+7, value="")

            c_gasto.number_format = "$#,##0.00"

            for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
                cell.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
                cell.fill = fill_gastos
                cell.border = border_cell
                cell.alignment = align_right

            curr_col += 9

        row_idx += 1

    # Autoajuste preciso de columnas ignorando títulos de fila 1
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        if col_idx in spacing_cols:
            ws.column_dimensions[col_letter].width = 3
        else:
            max_len = 0
            for row in range(2, ws.max_row + 1):
                val_str = str(ws.cell(row=row, column=col_idx).value or '')
                max_len = max(max_len, len(val_str))
            
            if col_idx == 2: # NombreProducto
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 20), 45)
            else:
                ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

def construir_hoja_tienda(df_tienda, tienda_nombre, meses_periodo, dict_costos, ws, datos_gastos=None, datos_distribucion=None):
    """
    Construye la hoja de detalles para una Tienda especifica sin calcular ContMarginal para FLETE,
    e incluyendo los gastos de servicios debajo.
    """
    df_prods = df_tienda[df_tienda['IdProducto'].astype(str).str.strip().str.upper() != 'FLETE'].copy()
    df_flete = df_tienda[df_tienda['IdProducto'].astype(str).str.strip().str.upper() == 'FLETE'].copy()

    fill_h1 = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_h2 = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    font_h1_total = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_h2_total = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_h1_other = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_h2_other = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    font_body = Font(name="Calibri", size=10)
    font_total = Font(name="Calibri", size=14, bold=True)
    font_flete = Font(name="Calibri", size=10, italic=True, bold=True)
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_flete = PatternFill(start_color="F9F9F9", end_color="F9F9F9", fill_type="solid")

    thin_border = Side(border_style="thin", color="D9D9D9")
    double_bottom = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    border_total = Border(top=top_thin, bottom=double_bottom, left=thin_border, right=thin_border)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # Columnas fijas de productos
    ws.cell(row=1, column=1, value=f"PRODUCTOS - TIENDA {tienda_nombre.upper()}")
    ws.cell(row=2, column=1, value="IdProducto")
    ws.cell(row=2, column=2, value="NombreProducto")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws.cell(row=1, column=1).fill = fill_h1
    ws.cell(row=1, column=1).font = font_h1_total
    ws.cell(row=1, column=1).alignment = align_left

    ws.cell(row=2, column=1).fill = fill_h2
    ws.cell(row=2, column=1).font = font_h2_total
    ws.cell(row=2, column=1).alignment = align_center

    ws.cell(row=2, column=2).fill = fill_h2
    ws.cell(row=2, column=2).font = font_h2_total
    ws.cell(row=2, column=2).alignment = align_left

    # ----------------------------------------------------
    # PRE-CÁLCULO DE VENTAS Y GASTOS POR MES (PARA PRORRATEO)
    # ----------------------------------------------------
    dict_tot_imp_m = {}
    dict_gastos_m = {}

    clave_env_comp = cfg_analytics.get_clave_grupo_envio_compartido()
    for (a, m) in meses_periodo:
        df_m = df_prods[(df_prods['Anio'] == a) & (df_prods['Mes'] == m)]
        tot_imp_m = float(df_m['ImporteFacturado'].sum()) if not df_m.empty else 0.0
        dict_tot_imp_m[(a, m)] = tot_imp_m

        c_m = obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m)['Cargos-Comisiones'] if datos_gastos else 0.0
        pub_m = obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m)['Publicidad'] if datos_gastos else 0.0
        e_m = (
            obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m)['Envíos'] +
            (obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] * obtener_peso_envio_tienda_mes(datos_distribucion, tienda_nombre, a, m))
        ) if datos_gastos else 0.0
        dict_gastos_m[(a, m)] = float(c_m + pub_m + e_m)

    tot_imp_tienda_periodo = sum(dict_tot_imp_m.values())
    tot_gastos_tienda_periodo = sum(dict_gastos_m.values())

    spacing_cols = [3]

    # BLOQUE 1: TOTAL PERIODO (PRIMERO!)
    ws.cell(row=1, column=4, value="TOTAL PERIODO (Excluye Flete)")
    ws.merge_cells(start_row=1, start_column=4, end_row=1, end_column=11)
    for c in range(4, 12):
        ws.cell(row=1, column=c).fill = fill_h1
        ws.cell(row=1, column=c).font = font_h1_total
        ws.cell(row=1, column=c).alignment = align_center

    total_metrics = ["Total Cantidad", "Total Importe", "Costo Elaboración", "Peso del producto %", "Gasto Tienda", "Precio Prom. Total", "Total ContMarginal", "% Marginal Total"]
    for i, met in enumerate(total_metrics):
        cell_m = ws.cell(row=2, column=4 + i, value=met)
        cell_m.fill = fill_h2
        cell_m.font = font_h2_total
        cell_m.alignment = align_center

    spacing_cols.append(12)
    curr_col = 13

    # BLOQUES MENSUALES (04-2026, 05-2026, etc.)
    col_metrics = ["Cantidad", "Importe", "Costo Elaboración", "Peso del producto %", "Gasto Tienda", "Precio Prom.", "ContMarginal", "% Marginal"]

    for (a, m) in meses_periodo:
        str_mes = f"{m:02d}-{a}"
        ws.cell(row=1, column=curr_col, value=str_mes)
        ws.merge_cells(start_row=1, start_column=curr_col, end_row=1, end_column=curr_col + 7)
        for c in range(curr_col, curr_col + 8):
            ws.cell(row=1, column=c).fill = fill_h1
            ws.cell(row=1, column=c).font = font_h1_other
            ws.cell(row=1, column=c).alignment = align_center

        for i, met in enumerate(col_metrics):
            cell_m = ws.cell(row=2, column=curr_col + i, value=met)
            cell_m.fill = fill_h2
            cell_m.font = font_h2_other
            cell_m.alignment = align_center

        curr_col += 8
        spacing_cols.append(curr_col)
        curr_col += 1

    # Datos por Producto Regular
    all_ids = sorted(list(set(df_prods['IdProducto'])))
    nombres_dict = df_prods.groupby('IdProducto')['NombreProducto'].last().to_dict()

    row_idx = 3
    for id_p in all_ids:
        nombre_p = nombres_dict.get(id_p, "")
        ws.cell(row=row_idx, column=1, value=id_p).alignment = align_center
        ws.cell(row=row_idx, column=2, value=nombre_p).alignment = align_left
        ws.cell(row=row_idx, column=1).font = font_body
        ws.cell(row=row_idx, column=2).font = font_body
        ws.cell(row=row_idx, column=1).border = border_cell
        ws.cell(row=row_idx, column=2).border = border_cell

        costo_u = dict_costos.get(id_p, 0.0)

        # Calcular Totales del Producto regular en la tienda
        tot_p_cant = 0.0
        tot_p_imp = 0.0
        tot_p_costo = 0.0
        tot_p_gasto = 0.0

        dict_prod_mes = {}
        for (a, m) in meses_periodo:
            df_pm = df_prods[(df_prods['IdProducto'] == id_p) & (df_prods['Anio'] == a) & (df_prods['Mes'] == m)]
            cant = float(df_pm['Cantidad'].sum()) if not df_pm.empty else 0.0
            imp = float(df_pm['ImporteFacturado'].sum()) if not df_pm.empty else 0.0
            if 'CostoDirectoTotal' in df_pm.columns and not df_pm.empty:
                costo_m = -float(df_pm['CostoDirectoTotal'].sum())
            else:
                c_u_mes = dict_costos.get((id_p, a, m), costo_u)
                costo_m = -(cant * c_u_mes)

            tot_imp_m = dict_tot_imp_m.get((a, m), 0.0)
            if tot_imp_m > 0 and imp != 0.0:
                peso_m = imp / tot_imp_m
                gasto_m = -(dict_gastos_m.get((a, m), 0.0) * peso_m)
            else:
                peso_m = 0.0
                gasto_m = 0.0

            precio_prom = (imp / cant) if cant > 0 else 0.0
            cm = imp + costo_m + gasto_m
            pct_m = (cm / imp) if imp > 0 else 0.0

            dict_prod_mes[(a, m)] = {
                'cant': cant,
                'imp': imp,
                'costo': costo_m,
                'peso': peso_m,
                'gasto': gasto_m,
                'prom': precio_prom,
                'cm': cm,
                'pct': pct_m
            }

            tot_p_cant += cant
            tot_p_imp += imp
            tot_p_costo += costo_m
            tot_p_gasto += gasto_m

        tot_p_cm = tot_p_imp + tot_p_costo + tot_p_gasto
        tot_p_peso = (tot_p_imp / tot_imp_tienda_periodo) if tot_imp_tienda_periodo > 0 else 0.0
        tot_precio_prom = (tot_p_imp / tot_p_cant) if tot_p_cant > 0 else 0.0
        tot_pct_m = (tot_p_cm / tot_p_imp) if tot_p_imp > 0 else 0.0

        # Escribir Bloque Total Periodo (Cols 4-11)
        c_tot_cant = ws.cell(row=row_idx, column=4, value=tot_p_cant)
        c_tot_imp = ws.cell(row=row_idx, column=5, value=tot_p_imp)
        c_tot_costo = ws.cell(row=row_idx, column=6, value=tot_p_costo)
        c_tot_peso = ws.cell(row=row_idx, column=7, value=tot_p_peso)
        c_tot_gasto = ws.cell(row=row_idx, column=8, value=tot_p_gasto)
        c_tot_prom = ws.cell(row=row_idx, column=9, value=tot_precio_prom)
        c_tot_cm = ws.cell(row=row_idx, column=10, value=tot_p_cm)
        c_tot_pct = ws.cell(row=row_idx, column=11, value=tot_pct_m)

        c_tot_cant.number_format = "#,##0"
        c_tot_imp.number_format = "$#,##0.00"
        c_tot_costo.number_format = "$#,##0.00"
        c_tot_peso.number_format = "0.0%"
        c_tot_gasto.number_format = "$#,##0.00"
        c_tot_prom.number_format = "$#,##0.00"
        c_tot_cm.number_format = "$#,##0.00"
        c_tot_pct.number_format = "0.0%"

        for cell in (c_tot_cant, c_tot_imp, c_tot_costo, c_tot_peso, c_tot_gasto, c_tot_prom, c_tot_cm, c_tot_pct):
            cell.font = font_body
            cell.border = border_cell
            cell.alignment = align_right

        # Escribir Bloques Mensuales
        curr_col = 13
        for (a, m) in meses_periodo:
            d_pm = dict_prod_mes[(a, m)]
            c_cant = ws.cell(row=row_idx, column=curr_col, value=d_pm['cant'])
            c_imp = ws.cell(row=row_idx, column=curr_col+1, value=d_pm['imp'])
            c_costo = ws.cell(row=row_idx, column=curr_col+2, value=d_pm['costo'])
            c_peso = ws.cell(row=row_idx, column=curr_col+3, value=d_pm['peso'])
            c_gasto = ws.cell(row=row_idx, column=curr_col+4, value=d_pm['gasto'])
            c_prom = ws.cell(row=row_idx, column=curr_col+5, value=d_pm['prom'])
            c_cm = ws.cell(row=row_idx, column=curr_col+6, value=d_pm['cm'])
            c_pct = ws.cell(row=row_idx, column=curr_col+7, value=d_pm['pct'])

            c_cant.number_format = "#,##0"
            c_imp.number_format = "$#,##0.00"
            c_costo.number_format = "$#,##0.00"
            c_peso.number_format = "0.0%"
            c_gasto.number_format = "$#,##0.00"
            c_prom.number_format = "$#,##0.00"
            c_cm.number_format = "$#,##0.00"
            c_pct.number_format = "0.0%"

            for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
                cell.font = font_body
                cell.border = border_cell
                cell.alignment = align_right

            curr_col += 8
            curr_col += 1 # Saltar columna de espacio

        row_idx += 1

    # Fila TOTAL GENERAL (Excluye Flete)
    r_tot = row_idx
    c_tot_lbl = ws.cell(row=r_tot, column=1, value="TOTAL GENERAL (PRODUCTOS)")
    ws.cell(row=r_tot, column=2, value="")
    c_tot_lbl.font = font_total
    ws.cell(row=r_tot, column=2).font = font_total
    c_tot_lbl.fill = fill_total
    ws.cell(row=r_tot, column=2).fill = fill_total
    c_tot_lbl.border = border_total
    ws.cell(row=r_tot, column=2).border = border_total
    c_tot_lbl.alignment = align_left

    tot_gen_cant = 0.0
    tot_gen_imp = 0.0
    tot_gen_costo = 0.0
    tot_gen_gasto = 0.0
    tot_gen_cm = 0.0

    curr_col = 13
    for (a, m) in meses_periodo:
        df_m = df_prods[(df_prods['Anio'] == a) & (df_prods['Mes'] == m)]
        sum_cant = float(df_m['Cantidad'].sum()) if not df_m.empty else 0.0
        sum_imp = float(df_m['ImporteFacturado'].sum()) if not df_m.empty else 0.0
        
        if 'CostoDirectoTotal' in df_m.columns and not df_m.empty:
            sum_costo = -float(df_m['CostoDirectoTotal'].sum())
        else:
            sum_costo = 0.0
            for _, r_data in df_m.iterrows():
                cu = dict_costos.get((r_data['IdProducto'], a, m), dict_costos.get(r_data['IdProducto'], 0.0))
                sum_costo -= (r_data['Cantidad'] * cu)

        sum_gasto = -dict_gastos_m.get((a, m), 0.0)
        sum_cm = sum_imp + sum_costo + sum_gasto
        sum_prom = (sum_imp / sum_cant) if sum_cant > 0 else 0.0
        sum_peso = 1.0 if sum_imp > 0 else 0.0
        sum_pct = (sum_cm / sum_imp) if sum_imp > 0 else 0.0

        c_cant = ws.cell(row=r_tot, column=curr_col, value=sum_cant)
        c_imp = ws.cell(row=r_tot, column=curr_col+1, value=sum_imp)
        c_costo = ws.cell(row=r_tot, column=curr_col+2, value=sum_costo)
        c_peso = ws.cell(row=r_tot, column=curr_col+3, value=sum_peso)
        c_gasto = ws.cell(row=r_tot, column=curr_col+4, value=sum_gasto)
        c_prom = ws.cell(row=r_tot, column=curr_col+5, value=sum_prom)
        c_cm = ws.cell(row=r_tot, column=curr_col+6, value=sum_cm)
        c_pct = ws.cell(row=r_tot, column=curr_col+7, value=sum_pct)

        c_cant.number_format = "#,##0"
        c_imp.number_format = "$#,##0.00"
        c_costo.number_format = "$#,##0.00"
        c_peso.number_format = "0.0%"
        c_gasto.number_format = "$#,##0.00"
        c_prom.number_format = "$#,##0.00"
        c_cm.number_format = "$#,##0.00"
        c_pct.number_format = "0.0%"

        for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
            cell.font = font_total
            cell.fill = fill_total
            cell.border = border_total
            cell.alignment = align_right

        tot_gen_cant += sum_cant
        tot_gen_imp += sum_imp
        tot_gen_costo += sum_costo
        tot_gen_gasto += sum_gasto
        tot_gen_cm += sum_cm

        curr_col += 9

    # Escribir Bloque Total Periodo en Fila TOTAL GENERAL (Cols 4-11)
    tot_gen_prom = (tot_gen_imp / tot_gen_cant) if tot_gen_cant > 0 else 0.0
    tot_gen_peso = 1.0 if tot_gen_imp > 0 else 0.0
    tot_gen_pct = (tot_gen_cm / tot_gen_imp) if tot_gen_imp > 0 else 0.0

    c_tot_cant = ws.cell(row=r_tot, column=4, value=tot_gen_cant)
    c_tot_imp = ws.cell(row=r_tot, column=5, value=tot_gen_imp)
    c_tot_costo = ws.cell(row=r_tot, column=6, value=tot_gen_costo)
    c_tot_peso = ws.cell(row=r_tot, column=7, value=tot_gen_peso)
    c_tot_gasto = ws.cell(row=r_tot, column=8, value=tot_gen_gasto)
    c_tot_prom = ws.cell(row=r_tot, column=9, value=tot_gen_prom)
    c_tot_cm = ws.cell(row=r_tot, column=10, value=tot_gen_cm)
    c_tot_pct = ws.cell(row=r_tot, column=11, value=tot_gen_pct)

    c_tot_cant.number_format = "#,##0"
    c_tot_imp.number_format = "$#,##0.00"
    c_tot_costo.number_format = "$#,##0.00"
    c_tot_peso.number_format = "0.0%"
    c_tot_gasto.number_format = "$#,##0.00"
    c_tot_prom.number_format = "$#,##0.00"
    c_tot_cm.number_format = "$#,##0.00"
    c_tot_pct.number_format = "0.0%"

    for cell in (c_tot_cant, c_tot_imp, c_tot_costo, c_tot_peso, c_tot_gasto, c_tot_prom, c_tot_cm, c_tot_pct):
        cell.font = font_total
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_right

    # 1 Fila de Espacio en Blanco antes de FLETE
    row_idx = r_tot + 2

    # Fila FLETE (sin calculo de ContMarginal)
    c_fl_id = ws.cell(row=row_idx, column=1, value="FLETE")
    c_fl_nom = ws.cell(row=row_idx, column=2, value="FLETE / ENVIO")
    c_fl_id.font = font_flete
    c_fl_nom.font = font_flete
    c_fl_id.fill = fill_flete
    c_fl_nom.fill = fill_flete
    c_fl_id.border = border_cell
    c_fl_nom.border = border_cell
    c_fl_id.alignment = align_center
    c_fl_nom.alignment = align_left

    tot_fl_cant = float(df_flete['Cantidad'].sum()) if not df_flete.empty else 0.0
    tot_fl_imp = float(df_flete['ImporteFacturado'].sum()) if not df_flete.empty else 0.0
    tot_fl_prom = (tot_fl_imp / tot_fl_cant) if tot_fl_cant != 0 else 0.0

    c_fl_tot_cant = ws.cell(row=row_idx, column=4, value=tot_fl_cant)
    c_fl_tot_imp = ws.cell(row=row_idx, column=5, value=tot_fl_imp)
    c_fl_tot_costo = ws.cell(row=row_idx, column=6, value=0.0)
    c_fl_tot_peso = ws.cell(row=row_idx, column=7, value="")
    c_fl_tot_gasto = ws.cell(row=row_idx, column=8, value="")
    c_fl_tot_prom = ws.cell(row=row_idx, column=9, value=tot_fl_prom)
    c_fl_tot_cm = ws.cell(row=row_idx, column=10, value="")
    c_fl_tot_pct = ws.cell(row=row_idx, column=11, value="")

    c_fl_tot_cant.number_format = "#,##0"
    c_fl_tot_imp.number_format = "$#,##0.00"
    c_fl_tot_costo.number_format = "$#,##0.00"
    c_fl_tot_prom.number_format = "$#,##0.00"

    for cell in (c_fl_tot_cant, c_fl_tot_imp, c_fl_tot_costo, c_fl_tot_peso, c_fl_tot_gasto, c_fl_tot_prom, c_fl_tot_cm, c_fl_tot_pct):
        cell.font = font_flete
        cell.fill = fill_flete
        cell.border = border_cell
        cell.alignment = align_right

    curr_col = 13
    for (a, m) in meses_periodo:
        df_fl_m = df_flete[(df_flete['Anio'] == a) & (df_flete['Mes'] == m)]
        fl_cant = float(df_fl_m['Cantidad'].sum()) if not df_fl_m.empty else 0.0
        fl_imp = float(df_fl_m['ImporteFacturado'].sum()) if not df_fl_m.empty else 0.0
        fl_prom = (fl_imp / fl_cant) if fl_cant != 0 else 0.0

        c_cant = ws.cell(row=row_idx, column=curr_col, value=fl_cant)
        c_imp = ws.cell(row=row_idx, column=curr_col+1, value=fl_imp)
        c_costo = ws.cell(row=row_idx, column=curr_col+2, value=0.0)
        c_peso = ws.cell(row=row_idx, column=curr_col+3, value="")
        c_gasto = ws.cell(row=row_idx, column=curr_col+4, value="")
        c_prom = ws.cell(row=row_idx, column=curr_col+5, value=fl_prom)
        c_cm = ws.cell(row=row_idx, column=curr_col+6, value="")
        c_pct = ws.cell(row=row_idx, column=curr_col+7, value="")

        c_cant.number_format = "#,##0"
        c_imp.number_format = "$#,##0.00"
        c_costo.number_format = "$#,##0.00"
        c_prom.number_format = "$#,##0.00"

        for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
            cell.font = font_flete
            cell.fill = fill_flete
            cell.border = border_cell
            cell.alignment = align_right

        curr_col += 9

    # ----------------------------------------------------
    # BLOQUE GASTOS (debajo de Flete/Totales)
    # ----------------------------------------------------
    fill_gastos = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    font_gastos_title = Font(name="Calibri", size=13, bold=True, color="1F4E78")
    font_gastos = Font(name="Calibri", size=10, bold=True)

    row_idx += 2

    items_gastos = [
        ("GASTOS_COMIS", "Gastos - Cargos y Comisiones", "COMIS"),
        ("GASTOS_PUB", "Gastos - Publicidad", "PUB"),
        ("GASTOS_ENVIOS", "Gastos - Envios", "ENVIOS"),
        ("GASTOS_TOTAL", "Gastos - Total", "TOTAL")
    ]

    c_periodo_comis = sum(obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m)['Cargos-Comisiones'] for (a, m) in meses_periodo) if meses_periodo and datos_gastos else 0.0
    p_periodo_pub = sum(obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m)['Publicidad'] for (a, m) in meses_periodo) if meses_periodo and datos_gastos else 0.0
    e_periodo_envios = sum(
        obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m)['Envíos'] +
        (obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] * obtener_peso_envio_tienda_mes(datos_distribucion, tienda_nombre, a, m))
        for (a, m) in meses_periodo
    ) if meses_periodo and datos_gastos else 0.0
    t_periodo_total = c_periodo_comis + p_periodo_pub + e_periodo_envios

    for g_id, g_nom, g_key in items_gastos:
        c_g_id = ws.cell(row=row_idx, column=1, value=g_id)
        c_g_nom = ws.cell(row=row_idx, column=2, value=g_nom)

        c_g_id.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
        c_g_nom.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
        c_g_id.fill = fill_gastos
        c_g_nom.fill = fill_gastos
        c_g_id.border = border_cell
        c_g_nom.border = border_cell
        c_g_id.alignment = align_center
        c_g_nom.alignment = align_left

        if g_key == "COMIS":
            tot_g_val = -abs(c_periodo_comis)
        elif g_key == "PUB":
            tot_g_val = -abs(p_periodo_pub)
        elif g_key == "ENVIOS":
            tot_g_val = -abs(e_periodo_envios)
        else: # TOTAL
            tot_g_val = -abs(t_periodo_total)

        c_tot_cant = ws.cell(row=row_idx, column=4, value="")
        c_tot_imp = ws.cell(row=row_idx, column=5, value="")
        c_tot_costo = ws.cell(row=row_idx, column=6, value="")
        c_tot_peso = ws.cell(row=row_idx, column=7, value="")
        c_tot_gasto = ws.cell(row=row_idx, column=8, value=tot_g_val)
        c_tot_prom = ws.cell(row=row_idx, column=9, value="")
        c_tot_cm = ws.cell(row=row_idx, column=10, value="")
        c_tot_pct = ws.cell(row=row_idx, column=11, value="")

        c_tot_gasto.number_format = "$#,##0.00"

        for cell in (c_tot_cant, c_tot_imp, c_tot_costo, c_tot_peso, c_tot_gasto, c_tot_prom, c_tot_cm, c_tot_pct):
            cell.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
            cell.fill = fill_gastos
            cell.border = border_cell
            cell.alignment = align_right

        curr_col = 13
        for (a, m) in meses_periodo:
            g_t_m = obtener_gastos_tienda_mes(datos_gastos, tienda_nombre, a, m) if datos_gastos else {'Cargos-Comisiones': 0.0, 'Publicidad': 0.0, 'Envíos': 0.0, 'total_mes': 0.0}
            comp_m_raw = obtener_gastos_tienda_mes(datos_gastos, clave_env_comp, a, m)['total_mes'] if datos_gastos else 0.0
            peso_fl_m = obtener_peso_envio_tienda_mes(datos_distribucion, tienda_nombre, a, m) if datos_distribucion else 0.0

            e_shared_m = comp_m_raw * peso_fl_m

            if g_key == "COMIS":
                val_m = -abs(g_t_m['Cargos-Comisiones'])
            elif g_key == "PUB":
                val_m = -abs(g_t_m['Publicidad'])
            elif g_key == "ENVIOS":
                val_m = -abs(g_t_m['Envíos'] + e_shared_m)
            else: # TOTAL
                val_m = -abs(g_t_m['Cargos-Comisiones'] + g_t_m['Publicidad'] + g_t_m['Envíos'] + e_shared_m)

            c_cant = ws.cell(row=row_idx, column=curr_col, value="")
            c_imp = ws.cell(row=row_idx, column=curr_col+1, value="")
            c_costo = ws.cell(row=row_idx, column=curr_col+2, value="")
            c_peso = ws.cell(row=row_idx, column=curr_col+3, value="")
            c_gasto = ws.cell(row=row_idx, column=curr_col+4, value=val_m)
            c_prom = ws.cell(row=row_idx, column=curr_col+5, value="")
            c_cm = ws.cell(row=row_idx, column=curr_col+6, value="")
            c_pct = ws.cell(row=row_idx, column=curr_col+7, value="")

            c_gasto.number_format = "$#,##0.00"

            for cell in (c_cant, c_imp, c_costo, c_peso, c_gasto, c_prom, c_cm, c_pct):
                cell.font = font_gastos_title if g_id == "GASTOS_TOTAL" else font_gastos
                cell.fill = fill_gastos
                cell.border = border_cell
                cell.alignment = align_right

            curr_col += 9

        row_idx += 1

    # Autoajuste preciso de columnas ignorando títulos de fila 1
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        if col_idx in spacing_cols:
            ws.column_dimensions[col_letter].width = 3
        else:
            max_len = 0
            for row in range(2, ws.max_row + 1):
                val_str = str(ws.cell(row=row, column=col_idx).value or '')
                max_len = max(max_len, len(val_str))
            
            if col_idx == 2: # NombreProducto
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 20), 45)
            else:
                ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

def construir_hoja_lista_costos(dict_costos, ws_costos):
    """
    Construye la hoja 'Lista de Costos'. Soporta múltiples listas en línea de tiempo si dict_costos es DictCostosEvolutivo.
    """
    if hasattr(dict_costos, 'linea_tiempo') and len(dict_costos.linea_tiempo) > 1:
        headers = ["Id de producto"]
        for nodo in dict_costos.linea_tiempo:
            v_d = nodo.get('vigencia_desde') or 'Inicio'
            v_h = nodo.get('vigencia_hasta') or 'Actualidad'
            headers.append(f"Costo ({v_d} a {v_h})")
        ws_costos.append(headers)

        all_skus = set()
        for nodo in dict_costos.linea_tiempo:
            all_skus.update(nodo.get('costos', {}).keys())

        for sku in sorted(all_skus):
            row = [sku]
            for nodo in dict_costos.linea_tiempo:
                val = nodo.get('costos', {}).get(sku, "-")
                row.append(float(val) if isinstance(val, (int, float)) else val)
            ws_costos.append(row)
    else:
        ws_costos.append(["Id de producto", "Costo Directo"])
        for id_prod, costo_dir in sorted(dict_costos.items()):
            ws_costos.append([id_prod, float(costo_dir)])

    aplicar_estilos_hoja_resumen(ws_costos)

def construir_hoja_resumen_mensual(ws, tiendas_presentes, meses_periodo, df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion):
    """
    Construye la hoja 'Resumen Mensual'.
    - Si len(meses_periodo) > 2: Display vertical: TOTAL PERIODO arriba, 2 filas vacías,
      y luego cada mes detallado hacia abajo en orden cronológico descendente.
    - Si len(meses_periodo) <= 2: Display horizontal: TOTAL PERIODO y meses lado a lado.
    """
    num_tiendas = len(tiendas_presentes)

    metrics_definitions = [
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

    mes_min, anio_min = min(meses_periodo, key=lambda x: (x[0], x[1]))[1], min(meses_periodo, key=lambda x: (x[0], x[1]))[0]
    mes_max, anio_max = max(meses_periodo, key=lambda x: (x[0], x[1]))[1], max(meses_periodo, key=lambda x: (x[0], x[1]))[0]
    str_total_periodo = f"TOTAL PERIODO - Desde: {mes_min:02d}/{anio_min} / Hasta: {mes_max:02d}/{anio_max}"

    datos_tot = calcular_datos_bloque_metricas(df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion, tiendas_presentes, meses_periodo)

    if len(meses_periodo) > 2:
        # MODO VERTICAL
        # Bloque 0: TOTAL PERIODO
        start_row = 1
        start_col = 3
        end_col = start_col + num_tiendas
        ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=end_col)
        ws.cell(row=start_row, column=start_col, value=str_total_periodo)
        ws.cell(row=start_row + 1, column=1, value="Métrica")
        ws.cell(row=start_row + 1, column=start_col, value="Total General")
        for i, t in enumerate(tiendas_presentes):
            ws.cell(row=start_row + 1, column=start_col + 1 + i, value=obtener_nombre_tienda(t))
        escribir_valores_bloque(ws, start_row, start_col, datos_tot, tiendas_presentes, metrics_definitions)

        # Bloques Mensuales en orden descendente
        for idx_m, (a, m) in enumerate(meses_periodo):
            b_row = 1 + (idx_m + 1) * 20
            str_mes = f"MES: {m:02d}/{a}"
            ws.merge_cells(start_row=b_row, start_column=start_col, end_row=b_row, end_column=end_col)
            ws.cell(row=b_row, column=start_col, value=str_mes)
            ws.cell(row=b_row + 1, column=1, value="Métrica")
            ws.cell(row=b_row + 1, column=start_col, value="Total General")
            for i, t in enumerate(tiendas_presentes):
                ws.cell(row=b_row + 1, column=start_col + 1 + i, value=obtener_nombre_tienda(t))
            datos_m = calcular_datos_bloque_metricas(df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion, tiendas_presentes, [(a, m)])
            escribir_valores_bloque(ws, b_row, start_col, datos_m, tiendas_presentes, metrics_definitions)

        aplicar_estilos_hoja_resumen_mensual_vertical(ws, num_tiendas=num_tiendas, total_bloques=1 + len(meses_periodo))
    else:
        # MODO HORIZONTAL
        spacing_cols = [2]
        start_col = 3
        end_col = start_col + num_tiendas
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        ws.cell(row=1, column=start_col, value=str_total_periodo)
        ws.cell(row=2, column=1, value="Métrica")
        ws.cell(row=2, column=start_col, value="Total General")
        for i, t in enumerate(tiendas_presentes):
            ws.cell(row=2, column=start_col + 1 + i, value=obtener_nombre_tienda(t))
        escribir_valores_bloque(ws, 1, start_col, datos_tot, tiendas_presentes, metrics_definitions)
        spacing_cols.append(end_col + 1)
        curr_col = end_col + 2

        for (a, m) in meses_periodo:
            str_mes_lbl = f"MES: {m:02d}/{a}"
            end_col_m = curr_col + num_tiendas
            ws.merge_cells(start_row=1, start_column=curr_col, end_row=1, end_column=end_col_m)
            ws.cell(row=1, column=curr_col, value=str_mes_lbl)
            ws.cell(row=2, column=curr_col, value="Total General")
            for i, t in enumerate(tiendas_presentes):
                ws.cell(row=2, column=curr_col + 1 + i, value=obtener_nombre_tienda(t))
            datos_m = calcular_datos_bloque_metricas(df_prods, df_flete, dict_costos, datos_gastos, datos_distribucion, tiendas_presentes, [(a, m)])
            escribir_valores_bloque(ws, 1, curr_col, datos_m, tiendas_presentes, metrics_definitions)
            spacing_cols.append(end_col_m + 1)
            curr_col = end_col_m + 2

        aplicar_estilos_hoja_resumen_mensual(ws, spacing_cols=spacing_cols)
