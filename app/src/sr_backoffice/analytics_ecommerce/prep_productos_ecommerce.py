"""
prep_productos_ecommerce.py
---------------------------
Transforma los reportes mensuales de 'Estadísticas de Productos por Comprobante'
en una base intermedia normalizada, limpia y granular (línea de producto por comprobante).

Características y Reglas:
1. Filtra exclusivamente Puntos de Venta 6 y 7 (y excepciones declarativas en PV 3).
2. Clasificación de Tiendas 100% data-driven vía `core/config_negocio.py`:
   - Mapeo por `tiendas[].analytics.vendedores` / `vendedor_min` (con fallback por `plataforma`).
   - Criterio residual por fecha de corte (previo a 07/2026 -> tienda web principal; 07/2026+ -> marketplace).
3. Asegura consistencia de signos algebraicos (NC negativas, facturas positivas).
4. Parametrización de período ('desde' y 'hasta') para integración con la APP:
   - Procesa selectivamente solo los archivos y registros dentro del rango.
   - Por defecto: desde '01/2025' hasta el mes actual.

Salida:
- datos/99_Sistema_No_Tocar/_cache/analytics_ecommerce/ecommerce/<AA_MM>-<AA_MM>-Ingresos_productos.xlsx
- datos/99_Sistema_No_Tocar/_cache/analytics_ecommerce/ecommerce/<AA_MM>-<AA_MM>-Ingresos_productos.csv
"""

import os
import sys
import re
import argparse
from datetime import datetime, date
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    import pypdf
except ImportError:
    pypdf = None

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.core.paths import get_path

PUNTOS_VENTA_PERMITIDOS = {6, 7}
FECHA_CORTE_RESIDUAL = cfg_analytics.FECHA_CORTE_RESIDUAL


def mapear_producto_externo(desc: str, mapeo_custom: dict = None) -> tuple:
    """
    Aplica el mapeo declarativo `reglas_excepcionales.mapeo_exacto_facturas_a` (si coincide)
    o normaliza conceptos de flete. Caso contrario preserva la descripción original.
    """
    desc_clean = str(desc or "").strip()
    if mapeo_custom and desc_clean in mapeo_custom:
        return mapeo_custom[desc_clean]
    if "FLETE" in desc_clean.upper():
        return "FLETE", "FLETE TOTAL"
    return desc_clean, desc_clean


def _parse_chunk_pdf(c: str, prefijos_extra: list = None):
    m_prices = re.search(r'([\d\.]+,\d{2})\s+([\d\.]+,\d{2})\s*$', c.strip())
    if not m_prices:
        return None
    p_u_str, p_tot_str = m_prices.group(1), m_prices.group(2)
    before_prices = c.strip()[:m_prices.start()].strip()

    tokens = ["FLETE"]
    for pref in prefijos_extra or []:
        p_u = str(pref or "").strip().upper()
        if p_u and p_u not in tokens:
            tokens.append(p_u)
    alt_pref = "|".join(re.escape(t) for t in tokens)
    m_qty = list(re.finditer(rf'(?:{alt_pref})?\s*(\b\d{{1,3}},\d{{2}})\s*', before_prices, re.IGNORECASE))
    if not m_qty:
        return None
    last_qty_m = m_qty[-1]
    qty_str = last_qty_m.group(1)
    desc = before_prices[last_qty_m.end():].strip()

    try:
        qty = float(qty_str.replace(',', '.'))
        pu = float(p_u_str.replace('.', '').replace(',', '.'))
        tot = float(p_tot_str.replace('.', '').replace(',', '.'))
        return qty, desc, pu, tot
    except Exception:
        return None


def parsear_pdfs_externos(periodo_desde: str, periodo_hasta: str, ruta_folder: str = None) -> list:
    """
    Lee los comprobantes PDF en `1_Entrada/facturas_externas` para la tienda configurada
    con `plataforma == 'custom_pdf'` y extrae sus líneas de producto.
    Opera como no-op limpio si no existe tienda `custom_pdf` o la carpeta no existe.
    """
    t_ext = cfg_analytics.get_tienda_custom_pdf()
    if t_ext is None:
        return []

    if pypdf is None:
        print("  [AVISO] pypdf no está instalado; no se pueden leer los PDFs externos.")
        return []

    folder = Path(ruta_folder or get_path("conciliaciones_mp", "1_Entrada/facturas_externas"))
    if not folder.exists():
        return []

    cod_ext = str(t_ext.get("codigo", "EXT")).strip().upper()
    nom_ext = str(t_ext.get("nombre", cod_ext)).strip()
    vend_ext = cfg_analytics.get_vendedor_principal_tienda(cod_ext) or 1009
    mapeo_custom = cfg_analytics.get_mapeo_exacto_facturas_a()

    archivos = sorted(folder.glob("*.pdf"))
    records = []

    for p in archivos:
        try:
            reader = pypdf.PdfReader(str(p))
            text = ""
            for pg in reader.pages:
                text += (pg.extract_text() or "") + "\n"

            m_fact = re.search(r'00003-(\d+)', text)
            nro = int(m_fact.group(1)) if m_fact else 0

            m_f = re.search(r'Fecha:\s*(\d{1,2}/\d{1,2}/\d{4})', text)
            if not m_f:
                continue
            fec_dt = datetime.strptime(m_f.group(1), "%d/%m/%Y")
            periodo = fec_dt.strftime("%Y-%m")

            if periodo < periodo_desde or periodo > periodo_hasta:
                continue

            chunks = text.split("Unidades")
            for c in chunks[:-1]:
                res = _parse_chunk_pdf(c, prefijos_extra=[nom_ext])
                if res:
                    qty, desc, pu, tot = res
                    cod, can_desc = mapear_producto_externo(desc, mapeo_custom=mapeo_custom)
                    records.append({
                        "Fecha": fec_dt.strftime("%Y-%m-%d"),
                        "Periodo": periodo,
                        "Anio": fec_dt.year,
                        "Mes": fec_dt.month,
                        "Comprobante": f"FCE 00003-{nro:08d}",
                        "TipoComprobante": "FCE",
                        "PtoVenta": 3,
                        "NroComprobante": nro,
                        "CodigoVendedor": vend_ext,
                        "Tienda": cod_ext,
                        "ReglaAsignacion": "PDF_FACTURA_EXTERNA",
                        "CodigoProducto": cod,
                        "DescripcionProducto": can_desc,
                        "Unidades": qty,
                        "PrecioUnitario": pu,
                        "Total": tot,
                        "ArchivoOrigen": p.name
                    })
        except Exception as e:
            print(f"  [AVISO] Error al procesar PDF externo {p.name}: {e}")

    return records


def parsear_pdfs_facturasa_tiendas(periodo_desde: str, periodo_hasta: str, ruta_folder: str = None) -> list:
    """
    Lee los comprobantes PDF en `1_Entrada/facturas_a_tiendas` y extrae las líneas
    de producto aplicando `reglas_excepcionales.mapeo_exacto_facturas_a`.
    Si no coincide, mantiene la descripción original.
    """
    if pypdf is None:
        return []

    folder = Path(ruta_folder or get_path("conciliaciones_mp", "1_Entrada/facturas_a_tiendas"))
    if not folder.exists():
        return []

    mapeo_fa = cfg_analytics.get_mapeo_exacto_facturas_a()
    t_ext = cfg_analytics.get_tienda_custom_pdf()
    prefijos_pdf = [str(t_ext.get("nombre", "")).strip()] if t_ext else []

    archivos = sorted(folder.glob("*.pdf"))
    records = []

    for p in archivos:
        try:
            reader = pypdf.PdfReader(str(p))
            text = ""
            for pg in reader.pages:
                text += (pg.extract_text() or "") + "\n"

            m_fact = re.search(r'00003-(\d+)', text)
            nro = int(m_fact.group(1)) if m_fact else 0

            m_f = re.search(r'Fecha:\s*(\d{1,2}/\d{1,2}/\d{4})', text)
            if not m_f:
                continue
            fec_dt = datetime.strptime(m_f.group(1), "%d/%m/%Y")
            periodo = fec_dt.strftime("%Y-%m")

            if periodo < periodo_desde or periodo > periodo_hasta:
                continue

            tienda, _ = cfg_analytics.clasificar_factura_a_desde_texto(text)
            vend_cod = cfg_analytics.get_vendedor_principal_tienda(tienda)

            chunks = text.split("Unidades")
            for c in chunks[:-1]:
                res = _parse_chunk_pdf(c, prefijos_extra=prefijos_pdf)
                if res:
                    qty, desc, pu, tot = res
                    if desc in mapeo_fa:
                        cod, can_desc = mapeo_fa[desc]
                    else:
                        cod = desc
                        can_desc = desc
                    records.append({
                        "Fecha": fec_dt.strftime("%Y-%m-%d"),
                        "Periodo": periodo,
                        "Anio": fec_dt.year,
                        "Mes": fec_dt.month,
                        "Comprobante": f"FCE 00003-{nro:08d}",
                        "TipoComprobante": "FCE",
                        "PtoVenta": 3,
                        "NroComprobante": nro,
                        "CodigoVendedor": vend_cod,
                        "Tienda": tienda,
                        "ReglaAsignacion": "PDF_FACTURA_A_TIENDA",
                        "CodigoProducto": cod,
                        "DescripcionProducto": can_desc,
                        "Unidades": qty,
                        "PrecioUnitario": pu,
                        "Total": tot,
                        "ArchivoOrigen": p.name
                    })
        except Exception as e:
            print(f"  [AVISO] Error al procesar Factura A {p.name}: {e}")

    return records


def normalizar_periodo(texto: str) -> str:
    """
    Normaliza formatos de fecha/período como '01/2025', '2025-01', '01-2025'
    al formato canónico 'AAAA-MM'.
    """
    if not texto:
        return ""
    texto_limpio = str(texto).strip()
    
    # Formato MM/AAAA o MM-AAAA
    m_mes_anio = re.match(r"^(\d{1,2})[/-](\d{4})$", texto_limpio)
    if m_mes_anio:
        mes = int(m_mes_anio.group(1))
        anio = int(m_mes_anio.group(2))
        return f"{anio:04d}-{mes:02d}"
        
    # Formato AAAA/MM o AAAA-MM
    m_anio_mes = re.match(r"^(\d{4})[/-](\d{1,2})$", texto_limpio)
    if m_anio_mes:
        anio = int(m_anio_mes.group(1))
        mes = int(m_anio_mes.group(2))
        return f"{anio:04d}-{mes:02d}"
        
    # Formato YY_MM (ej. 25_01)
    m_yy_mm = re.match(r"^(\d{2})_(\d{2})$", texto_limpio)
    if m_yy_mm:
        anio = 2000 + int(m_yy_mm.group(1))
        mes = int(m_yy_mm.group(2))
        return f"{anio:04d}-{mes:02d}"
        
    raise ValueError(f"Formato de período no reconocido: '{texto}'. Use 'MM/AAAA' o 'AAAA-MM'.")


def periodo_a_aa_mm(periodo_str: str) -> str:
    """Convierte '2025-01' o '01/2025' a formato '25_01'."""
    norm = normalizar_periodo(periodo_str)
    return f"{norm[2:4]}_{norm[5:7]}"


def extraer_periodo_archivo(nombre_archivo: str) -> str:
    """
    Deduce el período 'AAAA-MM' a partir del nombre de archivo.
    Ejemplos:
      '25_01.xlsx' -> '2025-01'
      '26_09-<COD>.xlsx' -> '2026-09'
    Para archivos acumulados o con rangos (ej: '25_01-08_26.xlsx'), retorna None
    para que se procese evaluando las fechas de cada comprobante.
    """
    t_ext = cfg_analytics.get_tienda_custom_pdf()
    sufijo_ext = f"-{str(t_ext.get('codigo', '')).strip().upper()}.XLSX" if t_ext else ""

    if "-" in nombre_archivo and (not sufijo_ext or not nombre_archivo.upper().endswith(sufijo_ext)):
        return None
    if sufijo_ext and nombre_archivo.upper().endswith(sufijo_ext) and nombre_archivo.count("-") > 1:
        return None

    pat_suf = f"(?:{re.escape(sufijo_ext[:-5])})?" if sufijo_ext else ""
    m = re.match(rf"^(\d{{2}})_(\d{{2}}){pat_suf}\.xlsx$", nombre_archivo, re.IGNORECASE)
    if m:
        anio = 2000 + int(m.group(1))
        mes = int(m.group(2))
        if 1 <= mes <= 12:
            return f"{anio:04d}-{mes:02d}"
    return None


def clasificar_tienda(vend_num, fecha_dt: date, nombre_archivo: str = "") -> tuple:
    """
    Aplica las reglas declarativas de negocio para determinar Tienda y Regla de Asignación.
    Retorna: (tienda, regla_asignacion)
    """
    return cfg_analytics.clasificar_vendedor_tienda(vend_num, fecha_dt, nombre_archivo)


def parsear_archivo_estadisticas(path_excel: Path, periodo_desde: str, periodo_hasta: str) -> tuple:
    """
    Lee un archivo Excel y retorna:
    - records: lista de dicts con las filas normalizadas que pasaron los filtros.
    - descartadas_pv: cantidad de transacciones ignoradas por punto de venta.
    - descartadas_vend: cantidad de transacciones ignoradas por vendedor (1000-1008).
    - descartadas_fecha: cantidad de transacciones fuera del rango de fechas.
    """
    wb = openpyxl.load_workbook(path_excel, read_only=True, data_only=True)
    ws = wb.active
    
    records = []
    descartadas_pv = 0
    descartadas_vend = 0
    descartadas_fecha = 0
    
    current_prod_cod = ""
    current_prod_desc = ""
    nombre_archivo = path_excel.name
    
    for row in ws.iter_rows(values_only=True):
        val0 = str(row[0]).strip() if row[0] is not None else ""
        val1 = str(row[1]).strip() if row[1] is not None else ""
        
        # 1. Detección de encabezado de producto
        if val0.startswith("Producto:"):
            prod_full = val0.replace("Producto:", "").strip()
            parts = prod_full.split(" ", 1)
            current_prod_cod = parts[0].strip()
            current_prod_desc = parts[1].strip() if len(parts) > 1 else ""
            continue
            
        # 2. Ignorar encabezados de tabla o subtotales
        if val0 == "Fecha" or "Totales producto" in val0 or "Totales producto" in val1:
            continue
            
        # 3. Filas de transacción
        if row[0] is not None and row[1] is not None and ("-" in val1 or "FEB" in val1 or "NC" in val1 or "ND" in val1 or "FCE" in val1):
            # Parsear fecha
            if isinstance(row[0], (datetime, date)):
                fecha_obj = row[0] if isinstance(row[0], datetime) else datetime.combine(row[0], datetime.min.time())
            else:
                try:
                    fecha_obj = pd.to_datetime(row[0])
                except Exception:
                    continue
                    
            periodo_fila = fecha_obj.strftime("%Y-%m")
            
            # Filtro por rango de período
            if periodo_fila < periodo_desde or periodo_fila > periodo_hasta:
                descartadas_fecha += 1
                continue
                
            comp_str = val1
            
            # Extraer tipo de comprobante, punto de venta y número correlativo
            m_comp = re.match(r"^([A-Z]+)\s+(\d+)-(\d+)", comp_str)
            if m_comp:
                tipo_comp = m_comp.group(1)
                pto_vta = int(m_comp.group(2))
                nro_comp = int(m_comp.group(3))
            else:
                m_pv = re.search(r"(\d{4,5})-(\d+)", comp_str)
                if m_pv:
                    m_tipo = re.match(r"^([A-Z]+)", comp_str)
                    tipo_comp = m_tipo.group(1) if m_tipo else "OTRO"
                    pto_vta = int(m_pv.group(1))
                    nro_comp = int(m_pv.group(2))
                else:
                    descartadas_pv += 1
                    continue

            # Código de Vendedor
            vend_raw = row[5]
            vend_num = None
            if vend_raw is not None and str(vend_raw).strip():
                try:
                    vend_num = int(float(vend_raw))
                except Exception:
                    vend_num = None

            # Regla 1: Ignorar vendedores entre 1000 y 1008
            if vend_num is not None and 1000 <= vend_num <= 1008:
                descartadas_vend += 1
                continue

            # Regla 2: Filtro de Puntos de Venta
            # - PV 6 y 7 siempre permitidos
            # - PV 3 permitido para tienda custom_pdf (si existe)
            # - PV 3 permitido desde 08/2026 para vendedores configurados de tiendas
            t_ext = cfg_analytics.get_tienda_custom_pdf()
            cod_ext = str(t_ext.get("codigo", "")).strip().upper() if t_ext else ""
            vends_ext = {cfg_analytics.get_vendedor_principal_tienda(cod_ext)} if cod_ext else set()
            vends_habilitados = set(cfg_analytics.get_mapa_vendedores_codigo().keys())

            pv_valido = False
            if pto_vta in PUNTOS_VENTA_PERMITIDOS:
                pv_valido = True
            elif pto_vta == 3:
                if cod_ext and (vend_num in vends_ext or f"-{cod_ext}" in nombre_archivo.upper()):
                    pv_valido = True
                elif fecha_obj.date() >= date(2026, 8, 1) and vend_num in vends_habilitados:
                    pv_valido = True

            if not pv_valido:
                descartadas_pv += 1
                continue

            # Asignación de Tienda y Regla
            tienda, regla = clasificar_tienda(vend_num, fecha_obj.date(), nombre_archivo)
            
            # Unidades, Precio Unitario y Total
            try:
                unidades = float(row[6]) if row[6] is not None else 0.0
            except Exception:
                unidades = 0.0
                
            try:
                precio_u = float(row[8]) if row[8] is not None else 0.0
            except Exception:
                precio_u = 0.0
                
            try:
                total_linea = float(row[9]) if row[9] is not None else (unidades * precio_u)
            except Exception:
                total_linea = 0.0
                
            # Coherencia matemática de signos según tipo de comprobante
            if tipo_comp.startswith("NC"):
                unidades = -abs(unidades)
                total_linea = -abs(total_linea)
            else:
                unidades = abs(unidades)
                total_linea = abs(total_linea)
                
            records.append({
                "Fecha": fecha_obj.strftime("%Y-%m-%d"),
                "Periodo": periodo_fila,
                "Anio": fecha_obj.year,
                "Mes": fecha_obj.month,
                "Comprobante": comp_str,
                "TipoComprobante": tipo_comp,
                "PtoVenta": pto_vta,
                "NroComprobante": nro_comp,
                "CodigoVendedor": vend_num if vend_num is not None else "",
                "Tienda": tienda,
                "ReglaAsignacion": regla,
                "CodigoProducto": current_prod_cod,
                "DescripcionProducto": current_prod_desc,
                "Unidades": unidades,
                "PrecioUnitario": round(precio_u, 4),
                "Total": round(total_linea, 2),
                "ArchivoOrigen": nombre_archivo
            })
            
    wb.close()
    return records, descartadas_pv, descartadas_vend, descartadas_fecha


def guardar_excel_estilizado(df: pd.DataFrame, path_excel: Path):
    """
    Guarda el DataFrame en un libro Excel con formato profesional, inmovilización de paneles
    y formatos numéricos adecuados.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detalle_Normalizado"
    ws.views.sheetView[0].showGridLines = True
    
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    font_body = Font(name="Calibri", size=10)
    fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    
    border_thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    
    # Escribir encabezados
    headers = list(df.columns)
    ws.append(headers)
    ws.row_dimensions[1].height = 28
    
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_thin
        
    # Escribir filas
    for r_idx, row_vals in enumerate(df.itertuples(index=False), start=2):
        ws.append(list(row_vals))
        ws.row_dimensions[r_idx].height = 19
        use_zebra = (r_idx % 2 == 0)
        
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_body
            cell.border = border_thin
            if use_zebra:
                cell.fill = fill_zebra
                
            # Formatos específicos por columna
            col_name = headers[c_idx - 1]
            if col_name in ("Fecha", "Periodo", "Comprobante", "TipoComprobante", "Tienda", "ReglaAsignacion", "ArchivoOrigen"):
                if col_name in ("Fecha", "Periodo", "TipoComprobante", "Tienda"):
                    cell.alignment = align_center
                else:
                    cell.alignment = align_left
            elif col_name in ("Anio", "Mes", "PtoVenta", "NroComprobante", "CodigoVendedor"):
                cell.alignment = align_center
            elif col_name == "Unidades":
                cell.alignment = align_right
                cell.number_format = "#,##0"
            elif col_name in ("PrecioUnitario", "Total"):
                cell.alignment = align_right
                cell.number_format = "$#,##0.00"
            else:
                cell.alignment = align_left
                
    # Autoajuste de anchos de columna
    for c_idx, col_name in enumerate(headers, start=1):
        max_len = max(len(str(col_name)), 10)
        sample_vals = df[col_name].dropna().astype(str).head(100)
        if not sample_vals.empty:
            max_val_len = sample_vals.map(len).max()
            max_len = max(max_len, min(max_val_len + 3, 45))
        col_letter = get_column_letter(c_idx)
        ws.column_dimensions[col_letter].width = max_len
        
    # Inmovilizar fila de encabezado
    ws.freeze_panes = "A2"
    
    path_excel.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path_excel)


def preparar_ingresos_ecommerce(
    periodo_desde: str = "2025-01",
    periodo_hasta: str = None,
    path_salida_excel: str = None,
    archivo_especifico: str = None
) -> pd.DataFrame:
    """
    Función principal lista para ser llamada desde la APP o ejecutada directamente.
    
    Parámetros:
    - periodo_desde: inicio del análisis ('AAAA-MM' o 'MM/AAAA'). Por defecto '2025-01'.
    - periodo_hasta: fin del análisis ('AAAA-MM' o 'MM/AAAA'). Por defecto el mes actual.
    - path_salida_excel: ruta opcional de destino para el archivo Excel.
    - archivo_especifico: procesar solo un archivo puntual en lugar de toda la carpeta.
    """
    # 1. Normalizar períodos
    norm_desde = normalizar_periodo(periodo_desde) if periodo_desde else "2025-01"
    norm_hasta = normalizar_periodo(periodo_hasta) if periodo_hasta else datetime.now().strftime("%Y-%m")
    
    if norm_desde > norm_hasta:
        raise ValueError(f"El período 'desde' ({norm_desde}) no puede ser posterior al 'hasta' ({norm_hasta}).")
        
    # 2. Resolver rutas con core.paths (Propuesta 1)
    dir_entrada = get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf")
    dir_intermedio = get_path("analytics_ecommerce", "_cache/ecommerce")
    
    print("=" * 70)
    print("   PREPARADOR DE INGRESOS E-COMMERCE POR PRODUCTO (INTERMEDIO)")
    print("=" * 70)
    print(f"Período de Análisis : {norm_desde}  -->  {norm_hasta}")
    print(f"Carpeta de Entrada  : {dir_entrada}")
    print(f"Carpeta Destino     : {dir_intermedio}")
    print("-" * 70)
    
    # 3. Identificar y filtrar archivos por período
    t_ext = cfg_analytics.get_tienda_custom_pdf()
    tag_ext = f"-{str(t_ext.get('codigo', '')).strip().upper()}" if t_ext else ""

    if archivo_especifico:
        archivos_candidatos = [Path(archivo_especifico)]
    else:
        todos_los_archivos = sorted(dir_entrada.glob("*.xlsx"))
        archivos_candidatos = []
        for f in todos_los_archivos:
            # Omitir el archivo consolidado de tienda custom_pdf para leer directamente sus PDFs
            if tag_ext and tag_ext in f.name.upper():
                continue
            per_f = extraer_periodo_archivo(f.name)
            # Solo incluir archivos que coincidan con el rango
            if per_f:
                if norm_desde <= per_f <= norm_hasta:
                    archivos_candidatos.append(f)
            else:
                # Si el nombre no sigue el patrón YY_MM, lo incluimos para evaluar fechas internas
                archivos_candidatos.append(f)
                
    if not archivos_candidatos:
        print(f"[AVISO] No se encontraron archivos de entrada para el período {norm_desde} a {norm_hasta}.")
        return pd.DataFrame()
        
    print(f"Archivos seleccionados para procesar ({len(archivos_candidatos)}):")
    for f in archivos_candidatos:
        print(f"  * {f.name}")
    print("-" * 70)
    
    # 4. Procesar archivos
    todos_los_registros = []
    total_descartadas_pv = 0
    total_descartadas_vend = 0
    total_descartadas_fecha = 0
    
    for f in archivos_candidatos:
        records, d_pv, d_vend, d_fecha = parsear_archivo_estadisticas(f, norm_desde, norm_hasta)
        todos_los_registros.extend(records)
        total_descartadas_pv += d_pv
        total_descartadas_vend += d_vend
        total_descartadas_fecha += d_fecha
        print(f"  -> {f.name:<22}: {len(records):>5} líneas | {d_pv:>3} desc. PV | {d_vend:>3} desc. Vend | {d_fecha:>3} desc. Fecha")
        
    # 4.1 Procesar PDFs de Facturas Externas (tienda custom_pdf si está configurada)
    if t_ext is not None:
        print(f"\nProcesando PDFs de Facturas Externas ({t_ext.get('nombre', t_ext.get('codigo'))})...")
    records_ext = parsear_pdfs_externos(norm_desde, norm_hasta)
    todos_los_registros.extend(records_ext)
    n_ext_facs = pd.DataFrame(records_ext)["NroComprobante"].nunique() if records_ext else 0
    tot_ext = pd.DataFrame(records_ext)["Total"].sum() if records_ext else 0.0
    if t_ext is not None or records_ext:
        print(f"  -> Facturas Externas (PDFs)  : {len(records_ext):>5} líneas | {n_ext_facs:>3} facturas | Neto: ${tot_ext:,.2f}")

    # 4.2 Procesar PDFs de Facturas A de Tiendas
    print("Procesando PDFs de Facturas A de Tiendas...")
    records_fa = parsear_pdfs_facturasa_tiendas(norm_desde, norm_hasta)
    todos_los_registros.extend(records_fa)
    n_fa_facs = pd.DataFrame(records_fa)["NroComprobante"].nunique() if records_fa else 0
    tot_fa = pd.DataFrame(records_fa)["Total"].sum() if records_fa else 0.0
    print(f"  -> Facturas A Tiendas (PDFs) : {len(records_fa):>5} líneas | {n_fa_facs:>3} facturas | Neto: ${tot_fa:,.2f}")

    if not todos_los_registros:
        print("\n[AVISO] No se generaron registros para los criterios especificados.")
        return pd.DataFrame()
        
    df_resultado = pd.DataFrame(todos_los_registros)
    
    # Ordenar cronológicamente y por número de factura
    df_resultado.sort_values(
        by=["Fecha", "PtoVenta", "NroComprobante", "CodigoProducto"],
        inplace=True
    )
    
    # 5. Determinar nombres de salida con período AA_MM(desde)-AA_MM(hasta)-Ingresos_productos
    p_desde_real = df_resultado["Periodo"].min()
    p_hasta_real = df_resultado["Periodo"].max()
    tag_periodo = f"{periodo_a_aa_mm(p_desde_real)}-{periodo_a_aa_mm(p_hasta_real)}"

    if path_salida_excel:
        path_salida_xlsx = Path(path_salida_excel)
    else:
        path_salida_xlsx = dir_intermedio / f"{tag_periodo}-Ingresos_productos.xlsx"
        
    path_salida_csv = path_salida_xlsx.with_suffix(".csv")

    # 6. Exportar archivos
    print("\nGenerando archivos de salida intermedios...")
    guardar_excel_estilizado(df_resultado, path_salida_xlsx)
    print(f"  [OK] Excel: {path_salida_xlsx}")
    
    df_resultado.to_csv(path_salida_csv, index=False, sep=";", encoding="utf-8-sig")
    print(f"  [OK] CSV  : {path_salida_csv}")
    
    # 6. Resumen en consola
    print("\n" + "=" * 70)
    print("   RESUMEN DE CONSOLIDACION")
    print("=" * 70)
    print(f"Total líneas retenidas  : {len(df_resultado):,}")
    print(f"Total desc. Puntos Venta: {total_descartadas_pv:,} (PV != 6 y 7, salvo excepciones)")
    print(f"Total desc. Vendedor    : {total_descartadas_vend:,} (Vendedores 1000-1008)")
    print(f"Total desc. por Fecha   : {total_descartadas_fecha:,}")
    print(f"Comprobantes únicos     : {df_resultado['Comprobante'].nunique():,}")
    print(f"Unidades netas totales  : {df_resultado['Unidades'].sum():,.0f}")
    print(f"Monto neto facturado    : ${df_resultado['Total'].sum():,.2f}")
    print("-" * 70)
    
    resumen_tiendas = df_resultado.groupby("Tienda").agg(
        Comprobantes=("Comprobante", "nunique"),
        Unidades=("Unidades", "sum"),
        Facturacion=("Total", "sum")
    ).reset_index()
    
    print("Distribución por Tienda:")
    for _, row in resumen_tiendas.iterrows():
        pct = (row["Facturacion"] / df_resultado["Total"].sum()) * 100 if df_resultado["Total"].sum() != 0 else 0
        print(f"  - {row['Tienda']:<4}: {row['Comprobantes']:>5} comp. | {row['Unidades']:>6.0f} un. | ${row['Facturacion']:>13,.2f} ({pct:>5.1f}%)")
    print("=" * 70)
    
    return df_resultado


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Prepara la base intermedia de Ingresos E-Commerce por Producto."
    )
    parser.add_argument(
        "--desde",
        default="01/2025",
        help="Período de inicio (MM/AAAA o AAAA-MM). Por defecto: '01/2025'."
    )
    parser.add_argument(
        "--hasta",
        default=None,
        help="Período de fin (MM/AAAA o AAAA-MM). Por defecto: mes actual."
    )
    parser.add_argument(
        "--salida",
        default=None,
        help="Ruta personalizada para el archivo Excel de salida (opcional)."
    )
    parser.add_argument(
        "--archivo",
        default=None,
        help="Ruta de un archivo Excel específico a procesar de forma puntual (opcional)."
    )
    
    args = parser.parse_args()
    
    try:
        preparar_ingresos_ecommerce(
            periodo_desde=args.desde,
            periodo_hasta=args.hasta,
            path_salida_excel=args.salida,
            archivo_especifico=args.archivo
        )
    except Exception as e:
        print(f"\n[ERROR CRITICO] Falló la preparación de ingresos: {e}")
        sys.exit(1)
