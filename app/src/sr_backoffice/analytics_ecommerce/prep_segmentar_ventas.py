"""
prep_segmentar_ventas.py
------------------------
Lee los Subdiarios de Ventas (Libro IVA Ventas) de `subdiarios_iva / 1_Entrada/erp`,
y segmenta los comprobantes en dos DataFrames principales:
  1. Facturacion General: Comprobantes comerciales B2B generales (excluyendo PV 1),
     incluyendo comprobantes emitidos en PV 6 que posean CUIT/CUIL en lugar de DNI
     y que no pertenezcan a Facturas A de Tiendas ni Facturas Externas.
  2. Ecommerce: Comprobantes de ventas digitales:
     - Ventas Consumidor Final (Puntos de Venta 6 y 7 con DNI)
     - Facturas A de Tiendas (FCE PV 3 reclasificadas desde `1_Entrada/facturas_a_tiendas`)
     - Facturas Externas (FCE PV 3 de tienda `custom_pdf`, si está configurada en `1_Entrada/facturas_externas`)

Parámetros Dinámicos:
  Filtro por rango desde - hasta:
  - Default 'desde': 01 2025 (2025-01 / 25_01)
  - Default 'hasta': último período disponible en subdiarios

Cálculo del Monto NETO Facturado:
  Neto Total = Columna 4 (Neto Gravado 21%) + Columna 6 (Neto Gravado reducido) + Columna 8 (Exento / No Gravado / Exportación)
  (Se descartan IVA y Bruto).

Formato de Salida Compacto en `_cache/segmentados`:
  AA_MM(DESDE)-AA_MM(HASTA) - DESCRIPCION.xlsx
  Ejemplo: '25_01-26_08 - Ventas_Segmentadas.xlsx'
"""

import os
import sys
import re
import glob
import argparse
from pathlib import Path
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# Dependencia para parseo de PDFs
try:
    import pypdf
except ImportError:
    pypdf = None

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.core.paths import get_path

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

# Período base por defecto establecido por negocio
DEFAULT_DESDE = "2025-01"


# ==============================================================================
# HELPERS DE VALIDACIÓN Y PERÍODOS
# ==============================================================================

def tiene_cuit_cuil(cuit_val) -> bool:
    """
    Determina si un documento corresponde a CUIT/CUIL (11 dígitos numéricos).
    Distingue CUIT/CUIL (empresas/responsables B2B) de DNI (consumidor final B2C, 7 u 8 dígitos).
    """
    if pd.isna(cuit_val):
        return False
    c_clean = re.sub(r"\D", "", str(cuit_val).strip())
    return len(c_clean) == 11


def normalizar_periodo(texto: str) -> str:
    """
    Normaliza un texto de período a 'AAAA-MM' o 'AAAA' (si es año completo).
    Admite '2026-06', '2026_06', '06/2026', '6/2026', '01 2025', '26_06', '202606', '2026'.
    """
    if not texto:
        return ""
    texto_limpio = str(texto).strip()
    m_anio = re.match(r"^(\d{4})$", texto_limpio)
    if m_anio:
        return f"{int(m_anio.group(1)):04d}"
    m_mes_anio = re.match(r"^(\d{1,2})[-/\s](\d{4})$", texto_limpio)
    if m_mes_anio:
        return f"{int(m_mes_anio.group(2)):04d}-{int(m_mes_anio.group(1)):02d}"
    m_anio_mes = re.match(r"^(\d{4})[-/_\s](\d{1,2})$", texto_limpio)
    if m_anio_mes:
        return f"{int(m_anio_mes.group(1)):04d}-{int(m_anio_mes.group(2)):02d}"
    m_yy_mm = re.match(r"^(\d{2})_(\d{2})$", texto_limpio)
    if m_yy_mm:
        return f"{2000 + int(m_yy_mm.group(1)):04d}-{int(m_yy_mm.group(2)):02d}"
    m_digits = re.match(r"^(\d{4})(\d{2})$", texto_limpio)
    if m_digits:
        return f"{int(m_digits.group(1)):04d}-{int(m_digits.group(2)):02d}"
    raise ValueError(f"Formato de período no reconocido: '{texto}'. Use 'AAAA-MM', 'MM/AAAA', 'MM AAAA' o 'AAAA_MM'.")


def periodo_a_aa_mm(periodo_str: str) -> str:
    """Convierte '2025-01' o '01 2025' a formato '25_01'."""
    norm = normalizar_periodo(periodo_str)
    return f"{norm[2:4]}_{norm[5:7]}"


def extraer_periodo_de_nombre_archivo(nombre_archivo: str) -> str:
    """Extrae el período 'AAAA-MM' del nombre de un archivo (ej. '2026_06 - Subdiario Ventas.xlsx')."""
    m = re.search(r"(\d{4})[_-](\d{2})", nombre_archivo)
    if m:
        return f"{m.group(1)}-{m.group(2)}"
    return ""


def _listar_archivos_subdiario_ventas(origen: Path) -> list:
    """Lista archivos .xls y .xlsx de subdiarios de ventas (incluyendo subcarpetas por año)."""
    cands = sorted(
        list(origen.rglob("*.xlsx")) + list(origen.rglob("*.xls")),
        key=lambda p: p.name.lower(),
    )
    archivos = []
    for f in cands:
        low = f.name.lower()
        if low.startswith("~$") or "resultado" in low or "compras" in low:
            continue
        archivos.append(f)
    return archivos


def obtener_periodos_disponibles(ruta_origen=None) -> list:
    """Retorna la lista ordenada de períodos 'AAAA-MM' disponibles en los archivos de subdiarios."""
    origen = Path(ruta_origen or get_path("subdiarios_iva", "1_Entrada/erp"))
    if origen.is_file():
        per = extraer_periodo_de_nombre_archivo(origen.name)
        return [per] if per else []
    if origen.is_dir():
        archivos = _listar_archivos_subdiario_ventas(origen)
        periodos = []
        for f in archivos:
            per = extraer_periodo_de_nombre_archivo(f.name)
            if per:
                periodos.append(per)
        return sorted(list(set(periodos)))
    return []


# ==============================================================================
# LECTURA Y MAPEO DE FACTURAS A (PDFs TIENDAS) Y FACTURAS EXTERNAS (custom_pdf)
# ==============================================================================

def cargar_mapeo_facturas_a_tiendas(ruta_folder=None):
    """
    Lee los PDFs de Facturas A en `1_Entrada/facturas_a_tiendas` y construye
    un mapa indexado por (PtoVenta, NroComprobante) -> {'tienda': <COD>, 'or': str, 'archivo': str}.
    """
    if pypdf is None:
        print("  [WARN] pypdf no está instalado; no se pueden leer PDFs de Facturas A.")
        return {}

    folder = Path(ruta_folder or get_path("conciliaciones_mp", "1_Entrada/facturas_a_tiendas"))

    if not folder.exists():
        print(f"  [AVISO] La carpeta de Facturas A no existe: {folder}")
        return {}

    archivos_pdf = sorted(folder.glob("*.pdf"), key=lambda p: p.name)
    mapa_fa = {}

    for f in archivos_pdf:
        try:
            reader = pypdf.PdfReader(str(f))
            if not reader.pages:
                continue
            txt = reader.pages[0].extract_text() or ""

            # Extraer número de comprobante (N° 00003-00030431 o desde nombre de archivo)
            m_fact = re.search(r'N[.°\s]*(\d{5}-\d{8})', txt)
            if m_fact:
                pv_s, nro_s = m_fact.group(1).split("-")
                pv, num = int(pv_s), int(nro_s)
            else:
                m_fn = re.search(r'(\d{4,5})-(\d{6,8})', f.name)
                if m_fn:
                    pv, num = int(m_fn.group(1)), int(m_fn.group(2))
                else:
                    continue

            # Determinar tienda por OR / reglas declarativas de negocio
            tienda, or_str = cfg_analytics.clasificar_factura_a_desde_texto(txt)

            mapa_fa[(pv, num)] = {
                "tienda": tienda,
                "or": or_str,
                "archivo": f.name
            }
        except Exception as e:
            print(f"  [AVISO] Error al leer {f.name}: {e}")

    print(f"  -> Indexados {len(mapa_fa)} comprobantes de Facturas A de Tiendas.")
    return mapa_fa


def cargar_mapeo_facturas_externas(ruta_folder=None):
    """
    Lee los PDFs de Facturas Externas (`plataforma == 'custom_pdf'`) en
    `1_Entrada/facturas_externas` y construye un mapa indexado por
    (PtoVenta, NroComprobante) -> {'tienda': <Nombre>, 'codigo': <COD>, 'archivo': str}.
    Opera como no-op limpio si no hay tienda `custom_pdf` configurada o la carpeta no existe.
    """
    t_ext = cfg_analytics.get_tienda_custom_pdf()
    if t_ext is None:
        return {}

    nombre_ext = str(t_ext.get("nombre", t_ext.get("codigo", "Externa"))).strip()
    cod_ext = str(t_ext.get("codigo", "EXT")).strip().upper()

    folder = Path(ruta_folder or get_path("conciliaciones_mp", "1_Entrada/facturas_externas"))

    if not folder.exists():
        print(f"  [AVISO] La carpeta de Facturas Externas no existe: {folder}")
        return {}

    archivos_pdf = sorted(folder.glob("*.pdf"), key=lambda p: p.name)
    mapa_ext = {}

    for f in archivos_pdf:
        # Intentar extraer directamente del nombre de archivo (ej. 101 - FCE-00003-00029148.pdf)
        m_fn = re.search(r'FCE-(\d{5})-(\d{6,8})', f.name)
        if m_fn:
            pv, num = int(m_fn.group(1)), int(m_fn.group(2))
            mapa_ext[(pv, num)] = {"tienda": nombre_ext, "codigo": cod_ext, "archivo": f.name}
            continue

        # Si no coincide en el nombre, leer el PDF
        if pypdf is not None:
            try:
                reader = pypdf.PdfReader(str(f))
                if reader.pages:
                    txt = reader.pages[0].extract_text() or ""
                    m_fact = re.search(r'N[.°\s]*(\d{5}-\d{8})', txt)
                    if m_fact:
                        pv_s, nro_s = m_fact.group(1).split("-")
                        mapa_ext[(int(pv_s), int(nro_s))] = {
                            "tienda": nombre_ext,
                            "codigo": cod_ext,
                            "archivo": f.name,
                        }
            except Exception:
                pass

    print(f"  -> Indexados {len(mapa_ext)} comprobantes de Facturas Externas ({cod_ext}).")
    return mapa_ext


# ==============================================================================
# LECTURA Y SEGMENTACIÓN DE SUBDIARIOS DE VENTAS
# ==============================================================================

def parse_comprobante_pv(comp_str):
    """Extrae Tipo de Comprobante, Punto de Venta y Número."""
    if not comp_str or pd.isna(comp_str):
        return "OTRO", None, None
        
    s = str(comp_str).strip()
    m = re.match(r"^([A-Z]+)\s+(\d+)-(\d+)", s)
    if m:
        return m.group(1), int(m.group(2)), int(m.group(3))
        
    m_tipo = re.match(r"^([A-Z]+)\s+", s)
    tipo = m_tipo.group(1) if m_tipo else "OTRO"
    m_pv = re.search(r"(\d{4,5})-(\d+)", s)
    if m_pv:
        return tipo, int(m_pv.group(1)), int(m_pv.group(2))
        
    return tipo, None, None


def leer_archivo_subdiario_ventas(filepath):
    """
    Lee un archivo individual de Subdiario de Ventas (.xlsx o .xls nativo del ERP),
    limpia filas vacías y extrae datos clave.
    Calcula el Neto Total = Col Neto (Gravado) + Col +6 (Alic. Reducida) + Col +8 (Exento/Exportación).
    Omite comprobantes anulados (importe 0 / '*** ANULADA ***') y comprobantes del Punto de Venta 1.
    """
    p_file = Path(filepath)
    if p_file.suffix.lower() == ".xls":
        try:
            df_raw = pd.read_excel(p_file, header=None, engine="calamine")
        except Exception:
            df_raw = pd.read_excel(p_file, header=None)
    else:
        df_raw = pd.read_excel(p_file, header=None, engine="openpyxl")

    if df_raw.empty or df_raw.shape[1] < 5:
        return pd.DataFrame()

    # Detectar dinámicamente si hay columna 0 vacía (formato .xls nativo del ERP: Fecha en col 1)
    col_offset = 0
    header_row_pos = None
    for pos in range(min(20, len(df_raw))):
        fila = df_raw.iloc[pos]
        for c_i in range(min(3, df_raw.shape[1] - 1)):
            v0 = str(fila[c_i]).strip().lower() if pd.notna(fila[c_i]) else ""
            v1 = str(fila[c_i + 1]).strip().lower() if pd.notna(fila[c_i + 1]) else ""
            if "fecha" in v0 and "comprobante" in v1:
                col_offset = c_i
                header_row_pos = pos
                break
        if header_row_pos is not None:
            break

    if header_row_pos is not None:
        df_sub = df_raw.iloc[header_row_pos + 1:].copy()
        df_clean = df_sub[df_sub[col_offset].notna() & df_sub[col_offset + 1].notna()].copy()
    else:
        # Si no hay encabezado explícito (ej: 2026_10 .xls sin cabecera), detectar offset por el primer comprobante (\d+-\d+)
        for pos in range(min(30, len(df_raw))):
            fila = df_raw.iloc[pos]
            encontrado = False
            for c_i in range(1, min(4, df_raw.shape[1])):
                val = fila[c_i]
                if pd.notna(val) and re.search(r"\d{4,5}-\d+", str(val)):
                    col_offset = c_i - 1
                    encontrado = True
                    break
            if encontrado:
                break
        df_clean = df_raw[df_raw[col_offset].notna() & df_raw[col_offset + 1].notna()].copy()
        if not df_clean.empty:
            primera_celda = str(df_clean.iloc[0, col_offset]).lower()
            start_idx = 1 if any(k in primera_celda for k in ["fecha", "periodo", "subdiario"]) else 0
            df_clean = df_clean.iloc[start_idx:].copy()

    if df_clean.empty:
        return pd.DataFrame()

    records = []
    for idx, row in df_clean.iterrows():
        fecha_raw = row[col_offset]
        try:
            if isinstance(fecha_raw, (pd.Timestamp, datetime)):
                fecha_dt = fecha_raw
            elif isinstance(fecha_raw, (int, float)) and not pd.isna(fecha_raw) and 20000 < float(fecha_raw) < 70000:
                fecha_dt = pd.to_datetime(float(fecha_raw), unit="D", origin="1899-12-30")
            else:
                fecha_dt = pd.to_datetime(fecha_raw, dayfirst=True)
        except Exception:
            continue

        comp_raw = str(row[col_offset + 1]).strip()
        tipo_comp, pto_vta, nro_comp = parse_comprobante_pv(comp_raw)

        # Ignorar puntos de venta no válidos o Punto de Venta 1
        if pto_vta is None or pto_vta == 1:
            continue

        cliente = str(row[col_offset + 2]).strip() if pd.notna(row[col_offset + 2]) else ""
        cuit = str(row[col_offset + 3]).strip() if pd.notna(row[col_offset + 3]) else ""

        # Omitir comprobantes anulados (sin monto impositivo ni movimiento real)
        es_anulada = "ANULADA" in cliente.upper() or "ANULADA" in comp_raw.upper()
        if es_anulada:
            continue

        # Neto Total = Col +4 (Gravado 21%) + Col +6 (Gravado 10.5% / Perc) + Col +8 (Exento / No Gravado / Exportación)
        try:
            idx_c4 = col_offset + 4
            idx_c6 = col_offset + 6
            idx_c8 = col_offset + 8
            col4 = float(row[idx_c4]) if len(row) > idx_c4 and pd.notna(row[idx_c4]) else 0.0
            col6 = float(row[idx_c6]) if len(row) > idx_c6 and pd.notna(row[idx_c6]) else 0.0
            col8 = float(row[idx_c8]) if len(row) > idx_c8 and pd.notna(row[idx_c8]) else 0.0
            neto_val = col4 + col6 + col8
        except Exception:
            neto_val = 0.0
            
        periodo = fecha_dt.strftime("%Y-%m")
        mes_nombre = f"{MESES_ES.get(fecha_dt.month, '')} {fecha_dt.year}"
        
        records.append({
            "Fecha": fecha_dt,
            "Periodo": periodo,
            "Año": fecha_dt.year,
            "Mes": fecha_dt.month,
            "MesNombre": mes_nombre,
            "Comprobante": comp_raw,
            "TipoComprobante": tipo_comp,
            "PtoVenta": pto_vta,
            "NroComprobante": nro_comp,
            "Cliente": cliente,
            "CUIT": cuit,
            "Neto": neto_val,
            "NetoGravado": col4,
            "ExentoExportacion": col8,
            "OrigenArchivo": Path(filepath).name
        })
        
    return pd.DataFrame(records)


def cargar_subdiarios_ventas(ruta_origen=None, periodo_desde=None, periodo_hasta=None):
    """
    Carga los archivos de Subdiarios de Ventas en el rango cronológico [periodo_desde, periodo_hasta],
    indexa los PDFs de Facturas A y Facturas Externas (`custom_pdf`), y segmenta en dos DataFrames
    principales: `(df_general, df_ecommerce)`.
    
    Regla de clasificación PV 6:
      - Si posee CUIT/CUIL (11 dígitos) y no es Factura A manual ni Factura Externa -> Facturación General.
      - Si posee DNI (Consumidor Final) -> Ecommerce.
    """
    origen = Path(ruta_origen or get_path("subdiarios_iva", "1_Entrada/erp"))
    
    # Determinar límites de filtrado cronológico (default desde: 01 2025 -> 2025-01)
    p_desde = normalizar_periodo(periodo_desde) if periodo_desde else DEFAULT_DESDE
    p_hasta = normalizar_periodo(periodo_hasta) if periodo_hasta else None

    if not p_hasta:
        cands_per = obtener_periodos_disponibles(origen)
        p_hasta = cands_per[-1] if cands_per else "2026-08"

    if origen.is_file():
        archivos = [origen]
    elif origen.is_dir():
        cands = _listar_archivos_subdiario_ventas(origen)
        archivos = []
        for f in cands:
            per_f = extraer_periodo_de_nombre_archivo(f.name)
            if per_f:
                if p_desde <= per_f <= p_hasta:
                    archivos.append(f)
            else:
                archivos.append(f)
    else:
        print(f"[ERROR] Ruta no encontrada: {origen}")
        return pd.DataFrame(), pd.DataFrame()

    if not archivos:
        print(f"[WARN] No se encontraron archivos de subdiarios para procesar en [{p_desde} a {p_hasta}].")
        return pd.DataFrame(), pd.DataFrame()

    todos_registros = []
    for f in archivos:
        df_sub = leer_archivo_subdiario_ventas(f)
        if not df_sub.empty:
            df_sub = df_sub[(df_sub["Periodo"] >= p_desde) & (df_sub["Periodo"] <= p_hasta)].copy()
            if not df_sub.empty:
                todos_registros.append(df_sub)

    if not todos_registros:
        print(f"[WARN] No se encontraron registros válidos en [{p_desde} a {p_hasta}].")
        return pd.DataFrame(), pd.DataFrame()

    df_total = pd.concat(todos_registros, ignore_index=True)

    # Cargar mapas de Facturas A y Facturas Externas (custom_pdf)
    print("\n   - Cargando comprobantes especiales de Ecommerce (Facturas A y Facturas Externas)...")
    mapa_fa = cargar_mapeo_facturas_a_tiendas()
    mapa_ext = cargar_mapeo_facturas_externas()

    # Clasificación por comprobante
    def clasificar_comprobante(row):
        pv = row["PtoVenta"]
        nro = row["NroComprobante"]
        cuit = row.get("CUIT", "")
        key = (pv, nro)

        # 1. Comprobantes de Facturas Externas (FCE PV 3)
        if key in mapa_ext:
            return pd.Series(["Ecommerce", mapa_ext[key]["tienda"], "FCE Factura Externa"])

        # 2. Facturas A de Tiendas (FCE PV 3)
        if key in mapa_fa:
            t_cod = mapa_fa[key]["tienda"]
            t_nombre = cfg_analytics.obtener_nombre_tienda(t_cod)
            return pd.Series(["Ecommerce", t_nombre, "FCE Factura A Tienda"])

        # 3. Comprobantes PV 6 con CUIT/CUIL en vez de DNI (no agregados manualmente) -> Facturación General B2B
        if pv == 6 and tiene_cuit_cuil(cuit):
            return pd.Series(["General", "Facturación General", "Subdiario PV 6 (CUIT/CUIL)"])

        # 4. Ventas por Puntos de Venta 6 y 7 (Consumidor Final B2C con DNI)
        if pv in (6, 7):
            return pd.Series(["Ecommerce", "Consumidor Final (PV 6/7)", "Subdiario PV 6/7"])

        # 5. Resto -> Facturación General B2B
        return pd.Series(["General", "Facturación General", "Subdiario General"])

    df_total[["Segmento", "Tienda", "OrigenComprobante"]] = df_total.apply(clasificar_comprobante, axis=1)

    # Separación en los dos DataFrames solicitados
    df_ecommerce = df_total[df_total["Segmento"] == "Ecommerce"].copy().reset_index(drop=True)
    df_general = df_total[df_total["Segmento"] == "General"].copy().reset_index(drop=True)

    return df_general, df_ecommerce


# ==============================================================================
# GENERACIÓN DE REPORTE INTERMEDIO EXCEL
# ==============================================================================

def generar_excel_intermedio_segmentado(df_general, df_ecommerce, path_salida, tag_periodo=None):
    """
    Genera el reporte intermedio en Excel con formato ejecutivo Toner Saver (impresión B&W):
      1. Resumen Mensual Comparativo (con métricas de promedios, gutters y totales)
      2. Resumen Trimestral Comparativo
      3. Facturacion General (Detalle)
      4. Ecommerce (Detalle)
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    # Tipografías Segoe UI (escaladas +1 punto: Título 12pt, Encabezados y Datos 10pt)
    font_main_title = Font(name="Segoe UI", size=12, bold=True, color="000000")
    font_grp_header = Font(name="Segoe UI", size=10, bold=True, color="000000")
    font_col_header = Font(name="Segoe UI", size=10, bold=True, color="000000")
    font_row_regular = Font(name="Segoe UI", size=10, color="000000")
    font_tot_bold = Font(name="Segoe UI", size=10, bold=True, color="000000")
    
    # Paleta Toner Saver (Opción 2)
    fill_title = PatternFill("solid", fgColor="E0E0E0")       # Gris claro 15%
    fill_general = PatternFill("solid", fgColor="EBEBEB")     # Gris claro suave
    fill_ecommerce = PatternFill("solid", fgColor="DFDFDF")   # Gris tenue
    fill_total_hdr = PatternFill("solid", fgColor="D0D0D0")   # Gris neutro
    fill_zebra = PatternFill("solid", fgColor="FAFAFA")       # Casi blanco para lectura fácil
    fill_total_row = PatternFill("solid", fgColor="E6E6E6")   # Gris suave para resaltar total
    
    # Bordes
    border_color_cell = "B0B0B0"
    border_color_strong = "505050"
    thin_side = Side(style="thin", color=border_color_cell)
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(
        left=thin_side, right=thin_side,
        top=Side(style="thin", color=border_color_strong),
        bottom=Side(style="double", color=border_color_strong)
    )
    
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    # ----------------------------------------------------
    # HOJA 1: Resumen Mensual Comparativo (Toner Saver B&W)
    # ----------------------------------------------------
    ws_res = wb.create_sheet(title="Resumen Mensual Comparativo")
    ws_res.views.sheetView[0].showGridLines = True
    
    # Título Principal (Fila 1)
    ws_res.merge_cells("A1:N1")
    texto_titulo_m = f"INGRESOS NETOS (MENSUAL) - FACTURACION GENERAL vs ECOMMERCE [{tag_periodo}]" if tag_periodo else "INGRESOS NETOS (MENSUAL) - FACTURACION GENERAL vs ECOMMERCE"
    c_title = ws_res.cell(row=1, column=1, value=texto_titulo_m)
    c_title.font = font_main_title
    c_title.fill = fill_title
    c_title.alignment = align_center
    c_title.border = Border(top=Side(style="thin", color=border_color_strong), bottom=Side(style="thin", color=border_color_strong))
    ws_res.row_dimensions[1].height = 28
    ws_res.row_dimensions[2].height = 6
    
    # Encabezados de Grupos (Fila 3)
    ws_res.merge_cells("A3:B3")
    c_g1 = ws_res.cell(row=3, column=1, value="PERIODO")
    c_g1.font = font_grp_header; c_g1.fill = fill_title; c_g1.alignment = align_center; c_g1.border = border_cell
    ws_res.cell(row=3, column=2).border = border_cell
    
    # Col C: Gutter espaciador (ancho 3, vacía, sin bordes)
    
    ws_res.merge_cells("D3:F3")
    c_g2 = ws_res.cell(row=3, column=4, value="FACTURACION GENERAL")
    c_g2.font = font_grp_header; c_g2.fill = fill_general; c_g2.alignment = align_center; c_g2.border = border_cell
    ws_res.cell(row=3, column=5).border = border_cell
    ws_res.cell(row=3, column=6).border = border_cell
    
    # Col G: Gutter espaciador (ancho 3, vacía, sin bordes)
    
    ws_res.merge_cells("H3:J3")
    c_g3 = ws_res.cell(row=3, column=8, value="ECOMMERCE")
    c_g3.font = font_grp_header; c_g3.fill = fill_ecommerce; c_g3.alignment = align_center; c_g3.border = border_cell
    ws_res.cell(row=3, column=9).border = border_cell
    ws_res.cell(row=3, column=10).border = border_cell
    
    # Col K: Gutter espaciador (ancho 3, vacía, sin bordes)
    
    ws_res.merge_cells("L3:N3")
    c_g4 = ws_res.cell(row=3, column=12, value="TOTAL CONSOLIDADO")
    c_g4.font = font_grp_header; c_g4.fill = fill_total_hdr; c_g4.alignment = align_center; c_g4.border = border_cell
    ws_res.cell(row=3, column=13).border = border_cell
    ws_res.cell(row=3, column=14).border = border_cell
    ws_res.row_dimensions[3].height = 22
    
    # Subencabezados de Columnas (Fila 4)
    headers_map = {
        1: ("Periodo", fill_title),
        2: ("Mes", fill_title),
        4: ("Cant. Fact.", fill_general),
        5: ("Neto ($)", fill_general),
        6: ("Promedio ($)", fill_general),
        8: ("Cant. Fact.", fill_ecommerce),
        9: ("Neto ($)", fill_ecommerce),
        10: ("Promedio ($)", fill_ecommerce),
        12: ("Total Fact.", fill_total_hdr),
        13: ("Monto Neto Total ($)", fill_total_hdr),
        14: ("Promedio ($)", fill_total_hdr),
    }
    for col_idx, (h_text, h_fill) in headers_map.items():
        cell = ws_res.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_col_header
        cell.fill = h_fill
        cell.alignment = align_center
        cell.border = border_cell
    ws_res.row_dimensions[4].height = 22
    
    # Filas de Datos Cronológicas (Fila 5 en adelante, continuas sin cortes)
    periodos_todos = sorted(list(set(df_general["Periodo"].unique()).union(set(df_ecommerce["Periodo"].unique()))))
    
    start_r = 5
    current_r = start_r
    for i, per in enumerate(periodos_todos):
        fill_cur = fill_zebra if i % 2 == 1 else None
        
        sub_gen = df_general[df_general["Periodo"] == per]
        sub_ecom = df_ecommerce[df_ecommerce["Periodo"] == per]
        
        mes_txt = sub_gen["MesNombre"].iloc[0] if not sub_gen.empty else (sub_ecom["MesNombre"].iloc[0] if not sub_ecom.empty else per)
        
        cnt_gen = len(sub_gen)
        neto_gen = sub_gen["Neto"].sum()
        
        cnt_ecom = len(sub_ecom)
        neto_ecom = sub_ecom["Neto"].sum()
        
        # Período y Mes
        ws_res.cell(row=current_r, column=1, value=per).alignment = align_center
        ws_res.cell(row=current_r, column=2, value=mes_txt).alignment = align_left
        
        # Facturación General
        c4 = ws_res.cell(row=current_r, column=4, value=cnt_gen)
        c4.alignment = align_right; c4.number_format = "#,##0"
        
        c5 = ws_res.cell(row=current_r, column=5, value=neto_gen)
        c5.alignment = align_right; c5.number_format = "$#,##0.00"
        
        c6 = ws_res.cell(row=current_r, column=6, value=f"=IF(D{current_r}>0, E{current_r}/D{current_r}, 0)")
        c6.alignment = align_right; c6.number_format = "$#,##0.00"
        
        # Ecommerce
        c8 = ws_res.cell(row=current_r, column=8, value=cnt_ecom)
        c8.alignment = align_right; c8.number_format = "#,##0"
        
        c9 = ws_res.cell(row=current_r, column=9, value=neto_ecom)
        c9.alignment = align_right; c9.number_format = "$#,##0.00"
        
        c10 = ws_res.cell(row=current_r, column=10, value=f"=IF(H{current_r}>0, I{current_r}/H{current_r}, 0)")
        c10.alignment = align_right; c10.number_format = "$#,##0.00"
        
        # Total Fórmulas
        c12 = ws_res.cell(row=current_r, column=12, value=f"=D{current_r}+H{current_r}")
        c12.alignment = align_right; c12.number_format = "#,##0"
        
        c13 = ws_res.cell(row=current_r, column=13, value=f"=E{current_r}+I{current_r}")
        c13.alignment = align_right; c13.number_format = "$#,##0.00"
        
        c14 = ws_res.cell(row=current_r, column=14, value=f"=IF(L{current_r}>0, M{current_r}/L{current_r}, 0)")
        c14.alignment = align_right; c14.number_format = "$#,##0.00"
        
        for c_idx in [1, 2, 4, 5, 6, 8, 9, 10, 12, 13, 14]:
            cell = ws_res.cell(row=current_r, column=c_idx)
            cell.font = font_row_regular
            cell.border = border_cell
            if fill_cur: cell.fill = fill_cur
            
        ws_res.row_dimensions[current_r].height = 20
        current_r += 1
        
    end_data_r = current_r - 1
    
    # Fila de respiro antes del total
    ws_res.row_dimensions[current_r].height = 6
    current_r += 1
    
    # Fila de Totales Acumulados
    ws_res.merge_cells(f"A{current_r}:B{current_r}")
    c_tot = ws_res.cell(row=current_r, column=1, value="TOTAL ACUMULADO")
    c_tot.alignment = align_center
    
    ws_res.cell(row=current_r, column=4, value=f"=SUM(D{start_r}:D{end_data_r})").number_format = "#,##0"
    ws_res.cell(row=current_r, column=5, value=f"=SUM(E{start_r}:E{end_data_r})").number_format = "$#,##0.00"
    ws_res.cell(row=current_r, column=6, value=f"=IF(D{current_r}>0, E{current_r}/D{current_r}, 0)").number_format = "$#,##0.00"
    
    ws_res.cell(row=current_r, column=8, value=f"=SUM(H{start_r}:H{end_data_r})").number_format = "#,##0"
    ws_res.cell(row=current_r, column=9, value=f"=SUM(I{start_r}:I{end_data_r})").number_format = "$#,##0.00"
    ws_res.cell(row=current_r, column=10, value=f"=IF(H{current_r}>0, I{current_r}/H{current_r}, 0)").number_format = "$#,##0.00"
    
    ws_res.cell(row=current_r, column=12, value=f"=SUM(L{start_r}:L{end_data_r})").number_format = "#,##0"
    ws_res.cell(row=current_r, column=13, value=f"=SUM(M{start_r}:M{end_data_r})").number_format = "$#,##0.00"
    ws_res.cell(row=current_r, column=14, value=f"=IF(L{current_r}>0, M{current_r}/L{current_r}, 0)").number_format = "$#,##0.00"
    
    for c_idx in [1, 2, 4, 5, 6, 8, 9, 10, 12, 13, 14]:
        cell = ws_res.cell(row=current_r, column=c_idx)
        cell.font = font_tot_bold
        cell.fill = fill_total_row
        cell.border = border_total
        if c_idx >= 4: cell.alignment = align_right
        
    ws_res.row_dimensions[current_r].height = 24

    # Ajustar Anchos de Columna (con Gutters de ancho 3)
    col_widths_map = {
        "A": 13, "B": 19, "C": 3,
        "D": 15, "E": 23, "F": 20, "G": 3,
        "H": 15, "I": 23, "J": 20, "K": 3,
        "L": 15, "M": 24, "N": 20
    }
    for col_letter, w in col_widths_map.items():
        ws_res.column_dimensions[col_letter].width = w

    # Configuración de Impresión (Landscape / Ajustar a 1 página)
    ws_res.page_setup.orientation = ws_res.ORIENTATION_LANDSCAPE
    ws_res.page_setup.paperSize = ws_res.PAPERSIZE_A4
    ws_res.sheet_properties.pageSetUpPr.fitToPage = True
    ws_res.page_setup.fitToWidth = 1
    ws_res.page_setup.fitToHeight = 1
    ws_res.print_options.gridLines = True

    # ----------------------------------------------------
    # HOJA 2: Resumen Trimestral Comparativo (Toner Saver B&W)
    # ----------------------------------------------------
    _escribir_hoja_resumen_trimestral(
        wb, df_general, df_ecommerce,
        fill_title, fill_general, fill_ecommerce, fill_total_hdr, fill_zebra, fill_total_row,
        font_main_title, font_grp_header, font_col_header, font_row_regular, font_tot_bold,
        border_cell, border_total, border_color_strong, col_widths_map, tag_periodo=tag_periodo
    )

    # ----------------------------------------------------
    # HOJA 3: Facturación General (Detalle)
    # ----------------------------------------------------
    _escribir_hoja_detalle(wb, "Facturacion General", df_general, fill_general, font_col_header, font_row_regular, fill_zebra, border_cell, es_ecommerce=False)

    # ----------------------------------------------------
    # HOJA 4: Ecommerce (Detalle)
    # ----------------------------------------------------
    _escribir_hoja_detalle(wb, "Ecommerce", df_ecommerce, fill_ecommerce, font_col_header, font_row_regular, fill_zebra, border_cell, es_ecommerce=True)

    # Guardar archivo con manejo de reintento si está abierto
    os.makedirs(os.path.dirname(os.path.abspath(path_salida)), exist_ok=True)
    try:
        wb.save(path_salida)
        print(f"\n[OK] Reporte intermedio generado exitosamente en:\n  -> {path_salida}")
    except PermissionError:
        path_p = Path(path_salida)
        path_alt = path_p.with_name(f"{path_p.stem}_v2.xlsx")
        wb.save(str(path_alt))
        print(f"\n[AVISO] El archivo original estaba en uso. Guardado exitosamente en:\n  -> {path_alt}")


def _escribir_hoja_resumen_trimestral(
    wb, df_general, df_ecommerce,
    fill_title, fill_general, fill_ecommerce, fill_total_hdr, fill_zebra, fill_total_row,
    font_main_title, font_grp_header, font_col_header, font_row_regular, font_tot_bold,
    border_cell, border_total, border_color_strong, col_widths_map, tag_periodo=None
):
    ws_q = wb.create_sheet(title="Resumen Trimestral Comparativo")
    ws_q.views.sheetView[0].showGridLines = True

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # Título Principal (Fila 1)
    ws_q.merge_cells("A1:N1")
    texto_titulo_q = f"INGRESOS NETOS (TRIMESTRAL) - FACTURACION GENERAL vs ECOMMERCE [{tag_periodo}]" if tag_periodo else "INGRESOS NETOS (TRIMESTRAL) - FACTURACION GENERAL vs ECOMMERCE"
    c_title = ws_q.cell(row=1, column=1, value=texto_titulo_q)
    c_title.font = font_main_title
    c_title.fill = fill_title
    c_title.alignment = align_center
    c_title.border = Border(top=Side(style="thin", color=border_color_strong), bottom=Side(style="thin", color=border_color_strong))
    ws_q.row_dimensions[1].height = 28
    ws_q.row_dimensions[2].height = 6

    # Encabezados de Grupos (Fila 3)
    ws_q.merge_cells("A3:B3")
    c_g1 = ws_q.cell(row=3, column=1, value="PERIODO")
    c_g1.font = font_grp_header; c_g1.fill = fill_title; c_g1.alignment = align_center; c_g1.border = border_cell
    ws_q.cell(row=3, column=2).border = border_cell

    # Col C: Gutter espaciador
    ws_q.merge_cells("D3:F3")
    c_g2 = ws_q.cell(row=3, column=4, value="FACTURACION GENERAL")
    c_g2.font = font_grp_header; c_g2.fill = fill_general; c_g2.alignment = align_center; c_g2.border = border_cell
    ws_q.cell(row=3, column=5).border = border_cell
    ws_q.cell(row=3, column=6).border = border_cell

    # Col G: Gutter espaciador
    ws_q.merge_cells("H3:J3")
    c_g3 = ws_q.cell(row=3, column=8, value="ECOMMERCE")
    c_g3.font = font_grp_header; c_g3.fill = fill_ecommerce; c_g3.alignment = align_center; c_g3.border = border_cell
    ws_q.cell(row=3, column=9).border = border_cell
    ws_q.cell(row=3, column=10).border = border_cell

    # Col K: Gutter espaciador
    ws_q.merge_cells("L3:N3")
    c_g4 = ws_q.cell(row=3, column=12, value="TOTAL CONSOLIDADO")
    c_g4.font = font_grp_header; c_g4.fill = fill_total_hdr; c_g4.alignment = align_center; c_g4.border = border_cell
    ws_q.cell(row=3, column=13).border = border_cell
    ws_q.cell(row=3, column=14).border = border_cell
    ws_q.row_dimensions[3].height = 22

    # Subencabezados de Columnas (Fila 4)
    headers_map = {
        1: ("Trimestre", fill_title),
        2: ("Detalle Meses", fill_title),
        4: ("Cant. Fact.", fill_general),
        5: ("Neto ($)", fill_general),
        6: ("Promedio ($)", fill_general),
        8: ("Cant. Fact.", fill_ecommerce),
        9: ("Neto ($)", fill_ecommerce),
        10: ("Promedio ($)", fill_ecommerce),
        12: ("Total Fact.", fill_total_hdr),
        13: ("Monto Neto Total ($)", fill_total_hdr),
        14: ("Promedio ($)", fill_total_hdr),
    }
    for col_idx, (h_text, h_fill) in headers_map.items():
        cell = ws_q.cell(row=4, column=col_idx, value=h_text)
        cell.font = font_col_header
        cell.fill = h_fill
        cell.alignment = align_center
        cell.border = border_cell
    ws_q.row_dimensions[4].height = 22

    # Agrupación por Trimestre
    df_g_temp = df_general.copy()
    df_e_temp = df_ecommerce.copy()
    for df in [df_g_temp, df_e_temp]:
        df['Year'] = df['Fecha'].dt.year
        df['Q'] = ((df['Fecha'].dt.month - 1) // 3) + 1
        df['Q_Key'] = df['Year'].astype(str) + "-Q" + df['Q'].astype(str)

    all_q_keys = sorted(list(set(df_g_temp['Q_Key'].unique()).union(set(df_e_temp['Q_Key'].unique()))))

    nombres_q = {
        1: "Ene - Mar",
        2: "Abr - Jun",
        3: "Jul - Sep",
        4: "Oct - Dic"
    }

    start_r = 5
    current_r = start_r

    for i, q_k in enumerate(all_q_keys):
        fill_cur = fill_zebra if i % 2 == 1 else None
        year = int(q_k.split("-Q")[0])
        q_num = int(q_k.split("-Q")[1])
        q_label = f"{q_num}T {year}"

        sub_gen = df_g_temp[df_g_temp['Q_Key'] == q_k]
        sub_ecom = df_e_temp[df_e_temp['Q_Key'] == q_k]

        meses_p = sorted(list(set(sub_gen['Fecha'].dt.month.unique()).union(set(sub_ecom['Fecha'].dt.month.unique()))))
        nombres_mes_abrev = {
            1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
            7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic"
        }
        if len(meses_p) == 1:
            m_unico = meses_p[0]
            detalle_label = f"{nombres_mes_abrev.get(m_unico, '')} {year} (Mes único)"
        elif len(meses_p) < 3:
            m_ini = nombres_mes_abrev.get(meses_p[0], "")
            m_fin = nombres_mes_abrev.get(meses_p[-1], "")
            detalle_label = f"{m_ini} - {m_fin} {year} (Parcial)"
        else:
            detalle_label = f"{nombres_q[q_num]} {year}"

        cnt_gen = len(sub_gen)
        neto_gen = sub_gen['Neto'].sum()
        cnt_ecom = len(sub_ecom)
        neto_ecom = sub_ecom['Neto'].sum()

        ws_q.cell(row=current_r, column=1, value=q_label).alignment = align_center
        ws_q.cell(row=current_r, column=2, value=detalle_label).alignment = align_left

        c4 = ws_q.cell(row=current_r, column=4, value=cnt_gen)
        c4.alignment = align_right; c4.number_format = "#,##0"

        c5 = ws_q.cell(row=current_r, column=5, value=neto_gen)
        c5.alignment = align_right; c5.number_format = "$#,##0.00"

        c6 = ws_q.cell(row=current_r, column=6, value=f"=IF(D{current_r}>0, E{current_r}/D{current_r}, 0)")
        c6.alignment = align_right; c6.number_format = "$#,##0.00"

        c8 = ws_q.cell(row=current_r, column=8, value=cnt_ecom)
        c8.alignment = align_right; c8.number_format = "#,##0"

        c9 = ws_q.cell(row=current_r, column=9, value=neto_ecom)
        c9.alignment = align_right; c9.number_format = "$#,##0.00"

        c10 = ws_q.cell(row=current_r, column=10, value=f"=IF(H{current_r}>0, I{current_r}/H{current_r}, 0)")
        c10.alignment = align_right; c10.number_format = "$#,##0.00"

        c12 = ws_q.cell(row=current_r, column=12, value=f"=D{current_r}+H{current_r}")
        c12.alignment = align_right; c12.number_format = "#,##0"

        c13 = ws_q.cell(row=current_r, column=13, value=f"=E{current_r}+I{current_r}")
        c13.alignment = align_right; c13.number_format = "$#,##0.00"

        c14 = ws_q.cell(row=current_r, column=14, value=f"=IF(L{current_r}>0, M{current_r}/L{current_r}, 0)")
        c14.alignment = align_right; c14.number_format = "$#,##0.00"

        for c_idx in [1, 2, 4, 5, 6, 8, 9, 10, 12, 13, 14]:
            cell = ws_q.cell(row=current_r, column=c_idx)
            cell.font = font_row_regular
            cell.border = border_cell
            if fill_cur: cell.fill = fill_cur

        ws_q.row_dimensions[current_r].height = 20
        current_r += 1

    end_data_r = current_r - 1

    # Fila de respiro antes del total
    ws_q.row_dimensions[current_r].height = 6
    current_r += 1

    # Fila de Totales Acumulados (A:B combinadas)
    ws_q.merge_cells(f"A{current_r}:B{current_r}")
    c_tot = ws_q.cell(row=current_r, column=1, value="TOTAL ACUMULADO")
    c_tot.alignment = align_center

    ws_q.cell(row=current_r, column=4, value=f"=SUM(D{start_r}:D{end_data_r})").number_format = "#,##0"
    ws_q.cell(row=current_r, column=5, value=f"=SUM(E{start_r}:E{end_data_r})").number_format = "$#,##0.00"
    ws_q.cell(row=current_r, column=6, value=f"=IF(D{current_r}>0, E{current_r}/D{current_r}, 0)").number_format = "$#,##0.00"

    ws_q.cell(row=current_r, column=8, value=f"=SUM(H{start_r}:H{end_data_r})").number_format = "#,##0"
    ws_q.cell(row=current_r, column=9, value=f"=SUM(I{start_r}:I{end_data_r})").number_format = "$#,##0.00"
    ws_q.cell(row=current_r, column=10, value=f"=IF(H{current_r}>0, I{current_r}/H{current_r}, 0)").number_format = "$#,##0.00"

    ws_q.cell(row=current_r, column=12, value=f"=SUM(L{start_r}:L{end_data_r})").number_format = "#,##0"
    ws_q.cell(row=current_r, column=13, value=f"=SUM(M{start_r}:M{end_data_r})").number_format = "$#,##0.00"
    ws_q.cell(row=current_r, column=14, value=f"=IF(L{current_r}>0, M{current_r}/L{current_r}, 0)").number_format = "$#,##0.00"

    for c_idx in [1, 2, 4, 5, 6, 8, 9, 10, 12, 13, 14]:
        cell = ws_q.cell(row=current_r, column=c_idx)
        cell.font = font_tot_bold
        cell.fill = fill_total_row
        cell.border = border_total
        if c_idx >= 4: cell.alignment = align_right

    ws_q.row_dimensions[current_r].height = 24

    for col_letter, w in col_widths_map.items():
        ws_q.column_dimensions[col_letter].width = w

    ws_q.page_setup.orientation = ws_q.ORIENTATION_LANDSCAPE
    ws_q.page_setup.paperSize = ws_q.PAPERSIZE_A4
    ws_q.sheet_properties.pageSetUpPr.fitToPage = True
    ws_q.page_setup.fitToWidth = 1
    ws_q.page_setup.fitToHeight = 1
    ws_q.print_options.gridLines = True


def _escribir_hoja_detalle(wb, sheet_name, df_data, fill_hdr, font_hdr, font_reg, fill_zebra, border_cell, es_ecommerce=False):
    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = True
    
    if es_ecommerce:
        headers = [
            "Fecha", "Período", "Comprobante", "Tipo", "Pto. Venta", "Nro.",
            "Tienda", "Canal / Origen",
            "Cliente / Razón Social", "CUIT / Doc.", "Neto Gravado ($)", "Exento/Export. ($)", "Monto Neto Total ($)", "Archivo Origen"
        ]
    else:
        headers = [
            "Fecha", "Período", "Comprobante", "Tipo", "Pto. Venta", "Nro.",
            "Cliente / Razón Social", "CUIT / Doc.", "Neto Gravado ($)", "Exento/Export. ($)", "Monto Neto Total ($)", "Archivo Origen"
        ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_cell
    ws.row_dimensions[1].height = 22
    
    df_sorted = df_data.sort_values(by=["Fecha", "PtoVenta", "NroComprobante"]) if not df_data.empty else df_data
    
    for r_idx, (_, r) in enumerate(df_sorted.iterrows(), 2):
        fill_cur = fill_zebra if r_idx % 2 == 1 else None
        
        ws.cell(row=r_idx, column=1, value=r["Fecha"].strftime("%d/%m/%Y")).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=2, value=r["Periodo"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=3, value=r["Comprobante"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=4, value=r["TipoComprobante"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=5, value=r["PtoVenta"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=6, value=r["NroComprobante"]).alignment = Alignment(horizontal="right")
        
        if es_ecommerce:
            ws.cell(row=r_idx, column=7, value=r.get("Tienda", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r_idx, column=8, value=r.get("OrigenComprobante", "")).alignment = Alignment(horizontal="center")
            offset = 2
        else:
            offset = 0

        ws.cell(row=r_idx, column=7 + offset, value=r["Cliente"]).alignment = Alignment(horizontal="left")
        ws.cell(row=r_idx, column=8 + offset, value=str(r["CUIT"])).alignment = Alignment(horizontal="center")
        
        c9 = ws.cell(row=r_idx, column=9 + offset, value=r.get("NetoGravado", 0.0))
        c9.alignment = Alignment(horizontal="right"); c9.number_format = "$#,##0.00"
        
        c10 = ws.cell(row=r_idx, column=10 + offset, value=r.get("ExentoExportacion", 0.0))
        c10.alignment = Alignment(horizontal="right"); c10.number_format = "$#,##0.00"
        
        c11 = ws.cell(row=r_idx, column=11 + offset, value=r["Neto"])
        c11.alignment = Alignment(horizontal="right"); c11.number_format = "$#,##0.00"
        
        ws.cell(row=r_idx, column=12 + offset, value=r["OrigenArchivo"]).alignment = Alignment(horizontal="left")
        
        total_cols = len(headers)
        for c_idx in range(1, total_cols + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_reg
            cell.border = border_cell
            if fill_cur: cell.fill = fill_cur
        ws.row_dimensions[r_idx].height = 20
        
    if es_ecommerce:
        col_widths = [14, 12, 24, 10, 12, 12, 22, 22, 35, 18, 18, 18, 20, 30]
    else:
        col_widths = [14, 12, 24, 10, 12, 12, 35, 18, 18, 18, 20, 30]
        
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ==============================================================================
# EJECUCIÓN PRINCIPAL
# ==============================================================================

def ejecutar_procesamiento_subdiarios(
    ruta_entrada=None,
    ruta_salida=None,
    periodo_desde=None,
    periodo_hasta=None,
    descripcion="Ventas_Segmentadas"
):
    erp_nombre = cfg_analytics.get_erp_nombre()
    print("=" * 70)
    print(f"   PROCESADOR DE SUBDIARIOS DE VENTAS ({erp_nombre}): GENERAL vs ECOMMERCE")
    print("=" * 70)
    
    ruta_in = ruta_entrada or str(get_path("subdiarios_iva", "1_Entrada/erp"))
    print(f"Directorio / Archivo de entrada: {ruta_in}")
    
    # 1. Resolver períodos disponibles y límites por defecto
    periodos_disponibles = obtener_periodos_disponibles(ruta_in)
    
    # Resolver 'desde' (default 01 2025 -> 2025-01)
    p_desde_norm = normalizar_periodo(periodo_desde) if periodo_desde else DEFAULT_DESDE
    
    # Resolver 'hasta' (default último período disponible en los archivos)
    if periodo_hasta:
        p_hasta_norm = normalizar_periodo(periodo_hasta)
    else:
        p_hasta_norm = periodos_disponibles[-1] if periodos_disponibles else "2026-08"

    if p_desde_norm > p_hasta_norm:
        raise ValueError(f"El período 'desde' ({p_desde_norm}) no puede ser posterior a 'hasta' ({p_hasta_norm}).")
        
    tag_desde = periodo_a_aa_mm(p_desde_norm)
    tag_hasta = periodo_a_aa_mm(p_hasta_norm)
    tag_periodo = f"{tag_desde}-{tag_hasta}"
    
    print(f"Rango de período procesado     : [{p_desde_norm} a {p_hasta_norm}] (Tag: {tag_periodo})")
    
    print("\n1. Leyendo y segmentando comprobantes (Neto = Gravado + Exento/Exportación)...")
    df_general, df_ecommerce = cargar_subdiarios_ventas(
        ruta_origen=ruta_in,
        periodo_desde=p_desde_norm,
        periodo_hasta=p_hasta_norm
    )

    if df_general.empty and df_ecommerce.empty:
        print(f"[ERROR] No se encontraron comprobantes para el rango [{p_desde_norm} a {p_hasta_norm}].")
        return df_general, df_ecommerce
    
    print(f"\n   -> Facturación General (Neta B2B):   {len(df_general)} comprobantes | Neto: ${df_general['Neto'].sum():,.2f}")
    print(f"   -> Ecommerce Consolidado:            {len(df_ecommerce)} comprobantes | Neto: ${df_ecommerce['Neto'].sum():,.2f}")
    
    # Desglose de Ecommerce
    ext_count = len(df_ecommerce[df_ecommerce['OrigenComprobante'] == 'FCE Factura Externa'])
    ext_neto = df_ecommerce[df_ecommerce['OrigenComprobante'] == 'FCE Factura Externa']['Neto'].sum()
    fa_count = len(df_ecommerce[df_ecommerce['OrigenComprobante'] == 'FCE Factura A Tienda'])
    fa_neto = df_ecommerce[df_ecommerce['OrigenComprobante'] == 'FCE Factura A Tienda']['Neto'].sum()
    b2c_count = len(df_ecommerce[df_ecommerce['OrigenComprobante'] == 'Subdiario PV 6/7'])
    b2c_neto = df_ecommerce[df_ecommerce['OrigenComprobante'] == 'Subdiario PV 6/7']['Neto'].sum()

    print(f"        * Facturas Externas (FCE PV 3): {ext_count:>4} comp. | Neto: ${ext_neto:>12,.2f}")
    print(f"        * Facturas A Tiendas (FCE PV 3):{fa_count:>4} comp. | Neto: ${fa_neto:>12,.2f}")
    print(f"        * Consumidor Final (PV 6/7):    {b2c_count:>4} comp. | Neto: ${b2c_neto:>12,.2f}")
    print(f"   -> Total Combinado:                  {len(df_general) + len(df_ecommerce)} comprobantes | Neto: ${df_general['Neto'].sum() + df_ecommerce['Neto'].sum():,.2f}")
    
    # Formato de salida: AA_MM(DESDE)-AA_MM(HASTA) - DESCRIPCION.xlsx
    desc_clean = (descripcion or "Ventas_Segmentadas").strip()
    if not ruta_salida:
        dir_intermedio = get_path("analytics_ecommerce", "_cache/segmentados")
        os.makedirs(dir_intermedio, exist_ok=True)
        nombre_salida = f"{tag_periodo} - {desc_clean}.xlsx"
        ruta_salida = os.path.join(dir_intermedio, nombre_salida)
        
    print(f"\n2. Generando reporte intermedio ({Path(ruta_salida).name})...")
    generar_excel_intermedio_segmentado(df_general, df_ecommerce, ruta_salida, tag_periodo=tag_periodo)
    
    print("\n3. Resumen por mes obtenido:")
    todos_periodos = sorted(list(set(df_general["Periodo"].unique()).union(set(df_ecommerce["Periodo"].unique()))))
    for per in todos_periodos:
        sub_g = df_general[df_general["Periodo"] == per]
        sub_e = df_ecommerce[df_ecommerce["Periodo"] == per]
        sub_ext = sub_e[sub_e["OrigenComprobante"] == "FCE Factura Externa"]
        sub_fa = sub_e[sub_e["OrigenComprobante"] == "FCE Factura A Tienda"]
        prom_g = (sub_g['Neto'].sum() / len(sub_g)) if len(sub_g) > 0 else 0
        prom_e = (sub_e['Neto'].sum() / len(sub_e)) if len(sub_e) > 0 else 0
        print(f"   * [{per}] General: {len(sub_g):>3} comp. (${sub_g['Neto'].sum():>13,.2f}) | Ecommerce: {len(sub_e):>3} comp. (${sub_e['Neto'].sum():>11,.2f}) [Ext: {len(sub_ext)}, FA: {len(sub_fa)}]")
        
    return df_general, df_ecommerce


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Segmenta Subdiarios de Ventas en General y Ecommerce con filtro desde-hasta y nombrado AA_MM(DESDE)-AA_MM(HASTA) - DESCRIPCION."
    )
    parser.add_argument(
        "periodos_posicionales",
        nargs="*",
        default=[],
        help="Período(s) o ruta. 1 período actúa como 'hasta' con default '01 2025'. 2 períodos actúan como 'desde' y 'hasta'."
    )
    parser.add_argument(
        "--desde", "-d",
        default=None,
        help="Período inicial (ej. '01 2025', '2025-01', '25_01'). Por defecto: 01 2025."
    )
    parser.add_argument(
        "--hasta", "-h_fin",
        default=None,
        help="Período final (ej. '08 2026', '2026-08', '26_08'). Por defecto: último disponible."
    )
    parser.add_argument(
        "--mes-unico", "-m",
        default=None,
        help="Procesa un único mes exclusivo (desde == hasta, ej. '2026-06')."
    )
    parser.add_argument(
        "--descripcion",
        default="Ventas_Segmentadas",
        help="Descripción del archivo para 'AA_MM(DESDE)-AA_MM(HASTA) - DESCRIPCION' (default: 'Ventas_Segmentadas')."
    )
    parser.add_argument(
        "--entrada", "-e",
        default=None,
        help="Ruta alternativa de entrada (carpeta o archivo .xlsx)."
    )
    parser.add_argument(
        "--salida", "-s",
        default=None,
        help="Ruta alternativa directa del archivo Excel intermedio de salida."
    )
    
    args = parser.parse_args()

    ruta_entrada = args.entrada
    periodo_desde = args.desde
    periodo_hasta = args.hasta

    if args.mes_unico:
        m_norm = normalizar_periodo(args.mes_unico)
        periodo_desde = m_norm
        periodo_hasta = m_norm

    if args.periodos_posicionales:
        pos_list = [p.strip() for p in args.periodos_posicionales]
        p0 = Path(pos_list[0])
        if p0.exists() or p0.name.lower().endswith(".xlsx") or (("\\" in pos_list[0] or "/" in pos_list[0]) and len(pos_list[0]) > 7):
            ruta_entrada = pos_list[0]
            if len(pos_list) > 1 and not periodo_hasta:
                periodo_hasta = pos_list[1]
        else:
            if len(pos_list) == 1:
                if not periodo_hasta:
                    periodo_hasta = pos_list[0]
            elif len(pos_list) >= 2:
                if not periodo_desde:
                    periodo_desde = pos_list[0]
                if not periodo_hasta:
                    periodo_hasta = pos_list[1]

    try:
        ejecutar_procesamiento_subdiarios(
            ruta_entrada=ruta_entrada,
            ruta_salida=args.salida,
            periodo_desde=periodo_desde,
            periodo_hasta=periodo_hasta,
            descripcion=args.descripcion
        )
    except Exception as e:
        print(f"\n[ERROR CRITICO] Falló el procesamiento de subdiarios: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)
