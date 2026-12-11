import os
import re
import sys
import glob
import json
from datetime import datetime, date
from pathlib import Path
import pandas as pd

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.core.paths import get_path


def ordenar_tiendas(tiendas):
    """
    Ordena una lista de identificadores de tienda según el orden declarado en
    `core/config_negocio.py` (y cualquier otra tienda adicional al final).
    """
    orden_cfg = cfg_analytics.get_orden_tiendas_lower(solo_habilitadas=False)

    def clave_orden(t):
        t_low = str(t).strip().lower()
        return (orden_cfg.index(t_low), t_low) if t_low in orden_cfg else (99, t_low)

    return sorted(tiendas, key=clave_orden)


_CACHE_DISTRIBUCION_DINAMICA = {}
_SKUS_ALERTA_EMITIDA = set()


def obtener_nombre_tienda(tienda_key):
    return cfg_analytics.obtener_nombre_tienda(tienda_key)

def extraer_info_archivo(nombre_archivo):
    """
    Extrae (mes, anio, tienda) del nombre de archivo (Soporte Legacy).
    Patron estandarizado: AAAA_MM - <Tienda> - Estadisticas Productos.xls
    Patron legacy: MM_AA-<Tienda>-estadisticasproductos.xls
    """
    patron_std = r'^(\d{4})_(0[1-9]|1[0-2])\s*-\s*([A-Za-z]+)\s*-\s*Estadisticas\s+Productos\.xls$'
    match_std = re.match(patron_std, nombre_archivo, re.IGNORECASE)
    if match_std:
        anio = int(match_std.group(1))
        mes = int(match_std.group(2))
        tienda = match_std.group(3).lower()
        return (anio, mes, tienda)

    patron_leg = r'^(\d{2})_(\d{2})-([^-]+)-estadisticasproductos\.xls$'
    match_leg = re.match(patron_leg, nombre_archivo, re.IGNORECASE)
    if match_leg:
        mes = int(match_leg.group(1))
        anio_short = int(match_leg.group(2))
        anio = 2000 + anio_short if anio_short < 100 else anio_short
        tienda = match_leg.group(3).lower()
        return (anio, mes, tienda)

    return None


# ====================================================
# MOTOR DE COSTOS EVOLUTIVOS (CLASE Y HELPERS)
# ====================================================

class DictCostosEvolutivo(dict):
    """
    Diccionario inteligente compatible con dict ordinario {id_prod: costo}.
    Soporta:
    1. dict_costos[sku] o dict_costos.get(sku, default) -> costo más reciente o plano.
    2. dict_costos.get_costo(sku, anio, mes) -> costo específico para un mes.
    3. dict_costos.get_costo_fecha(sku, fecha) -> costo específico para una fecha exacta.
    4. dict_costos[(sku, anio, mes)] -> costo para ese mes.
    5. Contiene 'linea_tiempo' para exportar todas las versiones en la hoja 'Lista de Costos'.
    """
    def __init__(self, linea_tiempo=None, default_dict=None):
        super().__init__(default_dict or {})
        self.linea_tiempo = linea_tiempo or []
        self._cache_fecha = {}

    def get_costo_fecha(self, sku, fecha_val):
        sku_str = str(sku).strip()
        if not sku_str or sku_str.upper() == 'FLETE':
            return 0.0

        if isinstance(fecha_val, (datetime, date)):
            fecha_str = fecha_val.strftime('%Y-%m-%d')
        else:
            fecha_str = str(fecha_val)[:10]

        cache_key = (sku_str, fecha_str)
        if cache_key in self._cache_fecha:
            return self._cache_fecha[cache_key]

        if not self.linea_tiempo:
            val = super().get(sku_str, 0.0)
            self._cache_fecha[cache_key] = val
            return val

        nodo_sel = None
        for nodo in self.linea_tiempo:
            v_d = nodo.get('vigencia_desde')
            v_h = nodo.get('vigencia_hasta')
            if v_d and fecha_str < v_d:
                continue
            if v_h and fecha_str > v_h:
                continue
            nodo_sel = nodo
            break

        if not nodo_sel:
            nodo_sel = self.linea_tiempo[-1]

        costos_nodo = nodo_sel.get('costos', {})
        if sku_str in costos_nodo:
            c_val = float(costos_nodo[sku_str])
            self._cache_fecha[cache_key] = c_val
            return c_val

        # Si no figura en el nodo vigente, buscar en otras listas como fallback
        fallback_cost = None
        fallback_version = None
        for n in reversed(self.linea_tiempo):
            if sku_str in n.get('costos', {}):
                fallback_cost = float(n['costos'][sku_str])
                fallback_version = n.get('archivo', 'desconocido')
                break

        if fallback_cost is not None:
            if sku_str not in _SKUS_ALERTA_EMITIDA:
                print(f"[ALERTA COSTO] Producto '{sku_str}' vendido el {fecha_str} no figura en la lista vigente ({nodo_sel.get('archivo')}). Se adopta costo de {fallback_version}: ${fallback_cost}")
                _SKUS_ALERTA_EMITIDA.add(sku_str)
            self._cache_fecha[cache_key] = fallback_cost
            return fallback_cost

        # Si no figura en ninguna lista
        if sku_str not in _SKUS_ALERTA_EMITIDA:
            print(f"[ALERTA CRÍTICA] Producto '{sku_str}' vendido el {fecha_str} NO figura en ninguna lista de costos. Se asigna costo $0.0.")
            _SKUS_ALERTA_EMITIDA.add(sku_str)

        self._cache_fecha[cache_key] = 0.0
        return 0.0

    def get_costo(self, sku, anio, mes):
        fecha_ref = f"{int(anio):04d}-{int(mes):02d}-15"
        return self.get_costo_fecha(sku, fecha_ref)

    def __getitem__(self, key):
        if isinstance(key, tuple):
            if len(key) == 3:
                return self.get_costo(key[0], key[1], key[2])
            elif len(key) == 2:
                return self.get_costo_fecha(key[0], key[1])
        return super().__getitem__(key)

    def get(self, key, default=0.0):
        if isinstance(key, tuple):
            if len(key) == 3:
                return self.get_costo(key[0], key[1], key[2])
            elif len(key) == 2:
                return self.get_costo_fecha(key[0], key[1])
        return super().get(key, default)


_JSON_COSTOS_PREPARADO = None
_JSON_GASTOS_PREPARADO = None


def preparar_json_costos(forzar=False):
    """
    Escanea las listas de costos en formato Excel (`3_Maestros/listas_de_costos`)
    y genera/actualiza tanto `lista_de_costos_evolutiva.json` como `lista_de_costos.json`.
    """
    global _JSON_COSTOS_PREPARADO
    dir_costos = str(get_path("analytics_ecommerce", "3_Maestros/listas_de_costos"))
    ruta_json = str(get_path("analytics_ecommerce", "3_Maestros/listas_de_costos/lista_de_costos.json"))
    if _JSON_COSTOS_PREPARADO == ruta_json and not forzar and os.path.exists(ruta_json):
        return True

    try:
        from sr_backoffice.analytics_ecommerce import in_extractor_costos
        print("[INFO] Preparando y actualizando JSON de Costos desde Excels...")
        archivo_leido, total_registros = in_extractor_costos.extraer_excel_a_json_mapeo(
            directorio_origen=dir_costos,
            columna_clave="Id de producto",
            columna_valor="costo directo",
            ruta_salida_json=ruta_json
        )
        print(f"[OK] JSON de Costos actualizado: {os.path.basename(archivo_leido)} ({total_registros} productos).")
        _JSON_COSTOS_PREPARADO = ruta_json
        return True
    except Exception as e:
        print(f"[AVISO] No se pudo preparar automáticamente el JSON de costos: {e}")
        return False


def preparar_json_gastos(forzar=False):
    """
    Escanea los mayores de gastos en formato Excel (`1_Entrada/mayor_gastos`)
    y genera/actualiza `gastos_servicios.json` y `gastos_servicios_consolidado.xlsx`.
    """
    global _JSON_GASTOS_PREPARADO
    dir_gastos = str(get_path("analytics_ecommerce", "1_Entrada/mayor_gastos"))
    ruta_json_gastos = os.path.join(dir_gastos, "gastos_servicios.json")
    if _JSON_GASTOS_PREPARADO == ruta_json_gastos and not forzar and os.path.exists(ruta_json_gastos):
        return True

    try:
        salida_consolidado = os.path.join(dir_gastos, "gastos_servicios_consolidado.xlsx")
        salida_nom = os.path.basename(salida_consolidado).lower()

        patron = os.path.join(dir_gastos, "*.xls*")
        encontrados = glob.glob(patron)
        candidatos = []
        for f in encontrados:
            bname = os.path.basename(f).lower()
            if bname == salida_nom or bname.startswith("~$") or bname.startswith("_temp_") or bname.startswith("analisis_"):
                continue
            candidatos.append(f)

        if not candidatos:
            print(f"[AVISO] No se encontraron archivos de gastos .xls/.xlsx en {dir_gastos}")
            return False

        from sr_backoffice.analytics_ecommerce import proc_gastos_servicios
        print("[INFO] Preparando y actualizando JSON de Gastos de Servicios desde Excels...")
        ruta_res, total_movs = proc_gastos_servicios.generar_analisis_gastos_servicios(
            ruta_archivo_entrada=candidatos,
            ruta_archivo_salida=salida_consolidado
        )
        print(f"[OK] JSON de Gastos de Servicios actualizado: {os.path.basename(ruta_res)} ({total_movs} movimientos).")
        _JSON_GASTOS_PREPARADO = ruta_json_gastos
        return True
    except Exception as e:
        print(f"[AVISO] No se pudo preparar automáticamente el JSON de gastos: {e}")
        return False


def cargar_linea_tiempo_costos(ruta_json_evolutiva=None, ruta_json_costos=None):
    """
    Carga el archivo lista_de_costos_evolutiva.json y retorna un objeto DictCostosEvolutivo.
    Prepara automáticamente el JSON desde los Excels de costos si no se ha preparado en esta sesión.
    """
    if not ruta_json_evolutiva:
        ruta_json_evolutiva = str(get_path("analytics_ecommerce", "3_Maestros/listas_de_costos/lista_de_costos_evolutiva.json"))

    if not ruta_json_costos:
        ruta_json_costos = str(get_path("analytics_ecommerce", "3_Maestros/listas_de_costos/lista_de_costos.json"))

    # Preparar/actualizar el JSON desde los Excels de entrada
    preparar_json_costos(forzar=False)

    linea_tiempo = []
    dict_plano = {}

    if os.path.exists(ruta_json_evolutiva):
        try:
            with open(ruta_json_evolutiva, 'r', encoding='utf-8') as f:
                data = json.load(f)
                linea_tiempo = data.get('linea_tiempo', [])
                if linea_tiempo:
                    dict_plano = linea_tiempo[-1].get('costos', {})
            print(f"[INFO] Se cargó línea de tiempo de costos con {len(linea_tiempo)} versiones desde {os.path.basename(ruta_json_evolutiva)}")
        except Exception as e:
            print(f"[AVISO] Error al leer lista evolutiva {ruta_json_evolutiva}: {e}")

    if not linea_tiempo and os.path.exists(ruta_json_costos):
        try:
            with open(ruta_json_costos, 'r', encoding='utf-8') as f:
                dict_plano = json.load(f)
            print(f"[INFO] Se cargaron {len(dict_plano)} costos planos desde {os.path.basename(ruta_json_costos)}")
        except Exception as e:
            print(f"[AVISO] Error al leer lista plana {ruta_json_costos}: {e}")

    dict_plano_clean = {str(k).strip(): float(v) if isinstance(v, (int, float)) else 0.0 for k, v in dict_plano.items()}
    return DictCostosEvolutivo(linea_tiempo=linea_tiempo, default_dict=dict_plano_clean)

def cargar_dict_costos(ruta_json_costos=None):
    """
    Función de compatibilidad: carga DictCostosEvolutivo.
    """
    return cargar_linea_tiempo_costos(ruta_json_costos=ruta_json_costos)


# ====================================================
# CARGADOR DE VENTAS UNIFICADO (HÍBRIDO INTELIGENTE)
# ====================================================

def cargar_datos_ventas_unificadas(anio_desde=None, mes_desde=None, anio_hasta=None, mes_hasta=None, dict_costos=None):
    """
    Carga los datos de ventas por producto desde la base normalizada unificada:
    1. Busca en `_cache/ecommerce/*-Ingresos_productos.xlsx` o `.csv`.
    2. Si no existe o no cubre el período, ejecuta `prep_productos_ecommerce.py`.
    3. Aplica costeo temporal exacto por fecha de venta para cada ítem.
    4. Agrupa a nivel producto/tienda/mes con [Cantidad, ImporteFacturado, CostoDirectoTotal, PrecioPromedio].
    5. Calcula dinámicamente la distribución de envíos compartidos entre tiendas no-ML por mes.
    """
    global _CACHE_DISTRIBUCION_DINAMICA

    dir_intermedio = get_path("analytics_ecommerce", "_cache/ecommerce")
    dir_entrada_cfinal = get_path("analytics_ecommerce", "1_Entrada/estad_prod_cf")

    # Formatear períodos
    p_desde = f"{int(anio_desde):04d}-{int(mes_desde):02d}" if anio_desde and mes_desde else "2025-01"
    p_hasta = f"{int(anio_hasta):04d}-{int(mes_hasta):02d}" if anio_hasta and mes_hasta else datetime.now().strftime("%Y-%m")

    # 1. Buscar archivos en la carpeta intermedia
    archivos_inter = sorted(list(dir_intermedio.glob("*-Ingresos_productos.xlsx")) + list(dir_intermedio.glob("*-Ingresos_productos.csv")), reverse=True)
    df_raw = None

    if archivos_inter:
        path_candidato = archivos_inter[0]
        try:
            if path_candidato.suffix.lower() == '.csv':
                df_raw = pd.read_csv(path_candidato)
            else:
                df_raw = pd.read_excel(path_candidato)
            
            # Verificar si cubre el rango solicitado
            periodos_presentes = set(df_raw['Periodo'].dropna().unique())
            if p_desde not in periodos_presentes or p_hasta not in periodos_presentes:
                print(f"[INFO] La base intermedia actual no cubre todo el período solicitado ({p_desde} a {p_hasta}). Se regenerará...")
                df_raw = None
            else:
                print(f"[INFO] Utilizando base intermedia unificada: {path_candidato.name}")
        except Exception as e:
            print(f"[AVISO] Error al leer base intermedia {path_candidato.name}: {e}")
            df_raw = None

    # 2. Si no hay base intermedia válida, ejecutar preparador automáticamente (Híbrido Inteligente)
    if df_raw is None:
        if dir_entrada_cfinal.exists() and any(dir_entrada_cfinal.glob("*.xlsx")):
            print(f"[PROCESANDO] Ejecutando preparador de ingresos e-commerce para {p_desde} a {p_hasta}...")
            try:
                from sr_backoffice.analytics_ecommerce import prep_productos_ecommerce as mod_prep
                p_desde_slash = f"{int(mes_desde):02d}/{int(anio_desde):04d}" if anio_desde and mes_desde else "01/2025"
                p_hasta_slash = f"{int(mes_hasta):02d}/{int(anio_hasta):04d}" if anio_hasta and mes_hasta else datetime.now().strftime("%m/%Y")
                df_raw = mod_prep.preparar_ingresos_ecommerce(periodo_desde=p_desde_slash, periodo_hasta=p_hasta_slash)
            except Exception as e:
                print(f"[ERROR] Falló la ejecución automática del preparador: {e}")
        else:
            print("[AVISO] No se encontraron archivos de entrada en 1_Entrada/estad_prod_cf.")

    if df_raw is None or df_raw.empty:
        return pd.DataFrame()

    # 3. Filtrar registros por período
    df_raw['Periodo'] = df_raw['Periodo'].astype(str)
    df_filtrado = df_raw[(df_raw['Periodo'] >= p_desde) & (df_raw['Periodo'] <= p_hasta)].copy()
    if df_filtrado.empty:
        return pd.DataFrame()

    # 4. Calcular distribución dinámica de envíos compartidos por mes (tiendas no-ML)
    _CACHE_DISTRIBUCION_DINAMICA = {}
    tiendas_comp = cfg_analytics.get_tiendas_envio_compartido()
    meses_en_datos = df_filtrado[['Anio', 'Mes']].drop_duplicates().sort_values(by=['Anio', 'Mes'])

    for _, row_m in meses_en_datos.iterrows():
        a = int(row_m['Anio'])
        m = int(row_m['Mes'])
        str_key_std = f"{a:04d}-{m:02d}"
        str_key_short = f"{a % 100:02d}_{m:02d}"

        sub_m = df_filtrado[(df_filtrado['Anio'] == a) & (df_filtrado['Mes'] == m)]
        cantidades = {}
        for cod in tiendas_comp:
            cantidades[cod] = int(
                sub_m[sub_m['Tienda'].astype(str).str.upper() == cod]['NroComprobante'].nunique()
            )
        cant_tot = sum(cantidades.values())
        pesos = {}
        n_comp = len(tiendas_comp)
        for cod in tiendas_comp:
            if cant_tot > 0:
                pesos[cod] = round(cantidades[cod] / cant_tot, 4)
            else:
                pesos[cod] = round(1.0 / n_comp, 4) if n_comp > 0 else 0.0

        info_dist = {
            "fecha_original": str_key_short,
            "cantidades": cantidades,
            "pesos": pesos,
            "CantTotal": cant_tot,
        }
        for cod in tiendas_comp:
            info_dist[f"Cant{cod}"] = cantidades[cod]
            info_dist[f"Peso{cod}"] = pesos[cod]

        _CACHE_DISTRIBUCION_DINAMICA[str_key_std] = info_dist
        _CACHE_DISTRIBUCION_DINAMICA[str_key_short] = info_dist

    # 5. Costeo temporal de cada línea de venta
    if dict_costos is None:
        dict_costos = cargar_dict_costos()

    costos_totales_linea = []
    costos_unit_linea = []

    for _, row in df_filtrado.iterrows():
        sku = str(row['CodigoProducto']).strip()
        fecha_val = row['Fecha']
        unidades = float(row['Unidades']) if pd.notna(row['Unidades']) else 0.0

        if sku.upper() == 'FLETE':
            c_u = 0.0
        else:
            c_u = dict_costos.get_costo_fecha(sku, fecha_val)

        c_tot = round(c_u * unidades, 4)
        costos_unit_linea.append(c_u)
        costos_totales_linea.append(c_tot)

    df_filtrado['CostoUnitarioAplicado'] = costos_unit_linea
    df_filtrado['CostoDirectoTotal'] = costos_totales_linea

    # 6. Agrupar por Producto, Tienda y Mes
    agrupado = df_filtrado.groupby(['Anio', 'Mes', 'Tienda', 'CodigoProducto', 'DescripcionProducto'], as_index=False).agg({
        'Unidades': 'sum',
        'Total': 'sum',
        'CostoDirectoTotal': 'sum'
    })

    agrupado.rename(columns={
        'CodigoProducto': 'IdProducto',
        'DescripcionProducto': 'NombreProducto',
        'Unidades': 'Cantidad',
        'ImporteFacturado': 'ImporteFacturado',
        'Total': 'ImporteFacturado'
    }, inplace=True)

    agrupado['PrecioPromedio'] = agrupado.apply(
        lambda r: round(r['ImporteFacturado'] / r['Cantidad'], 4) if r['Cantidad'] != 0 else 0.0,
        axis=1
    )
    agrupado['Tienda'] = agrupado['Tienda'].astype(str).str.lower()
    agrupado['Archivo'] = 'Ingresos_Ecommerce_Por_Productos'

    # Adjuntar metadatos al dataframe
    agrupado.attrs['distribucion_dinamica'] = _CACHE_DISTRIBUCION_DINAMICA

    print(f"[INFO] Datos consolidados de ventas: {len(agrupado)} productos/mes agrupados con costeo temporal.")
    return agrupado


def cargar_datos_archivos(directorio_origen=None, anio_desde=None, mes_desde=None, anio_hasta=None, mes_hasta=None, dict_costos=None):
    """
    Función principal de carga de ventas.
    1° Prioridad: Base Unificada E-commerce (Híbrido Inteligente con `1_Entrada/estad_prod_cf`).
    2° Prioridad (Fallback): Lectura de Excels .xls en `1_Entrada/estadisticas_erp`.
    """
    # Intentar carga unificada primero
    try:
        df_unif = cargar_datos_ventas_unificadas(
            anio_desde=anio_desde,
            mes_desde=mes_desde,
            anio_hasta=anio_hasta,
            mes_hasta=mes_hasta,
            dict_costos=dict_costos
        )
        if not df_unif.empty:
            return df_unif
    except Exception as e:
        print(f"[AVISO] Carga unificada no disponible o falló ({e}). Usando fallback legacy...")

    # Fallback Legacy: Escanear .xls de directorio_origen
    if not directorio_origen:
        directorio_origen = str(get_path("analytics_ecommerce", "1_Entrada/estadisticas_erp"))

    if not os.path.exists(directorio_origen):
        print(f"[AVISO] No existe el directorio de entrada legacy: {directorio_origen}")
        return pd.DataFrame()

    archivos = [
        os.path.join(directorio_origen, f)
        for f in os.listdir(directorio_origen)
        if f.lower().endswith(".xls") and not f.startswith("~$")
    ]
    registros = []

    for filepath in archivos:
        nombre = os.path.basename(filepath)
        info = extraer_info_archivo(nombre)
        if not info:
            continue
        anio, mes, tienda = info

        try:
            try:
                df = pd.read_excel(filepath, header=None, engine='calamine')
            except Exception:
                df = pd.read_excel(filepath, header=None)

            # Columnas: 0=Id, 1=Nombre, 3=Cantidad, 4=Importe, 5=PrecioPromedio
            for _, row in df.iterrows():
                id_prod = str(row[0]).strip() if pd.notna(row[0]) else ""
                if not id_prod or id_prod == "nan":
                    continue
                nombre_prod = str(row[1]).strip() if pd.notna(row[1]) else ""
                cant = float(row[3]) if pd.notna(row[3]) else 0.0
                importe = float(row[4]) if pd.notna(row[4]) else 0.0
                precio_prom = float(row[5]) if pd.notna(row[5]) else 0.0

                registros.append({
                    'Anio': anio,
                    'Mes': mes,
                    'Tienda': tienda,
                    'IdProducto': id_prod,
                    'NombreProducto': nombre_prod,
                    'Cantidad': cant,
                    'ImporteFacturado': importe,
                    'PrecioPromedio': precio_prom,
                    'Archivo': nombre
                })
        except Exception as e:
            print(f"[AVISO] No se pudo leer {nombre}: {e}")

    return pd.DataFrame(registros)


# ====================================================
# GASTOS Y DISTRIBUCIÓN
# ====================================================

def cargar_gastos_servicios(ruta_json_gastos=None):
    """
    Carga el archivo gastos_servicios.json y retorna el diccionario de grupos.
    Prepara automáticamente el JSON desde los Excels de mayores si no se ha preparado en esta sesión.
    """
    if not ruta_json_gastos:
        ruta_json_gastos = str(get_path("analytics_ecommerce", "1_Entrada/mayor_gastos/gastos_servicios.json"))

    # Preparar/actualizar el JSON desde los Excels de entrada
    preparar_json_gastos(forzar=False)

    datos_grupos = {}
    if os.path.exists(ruta_json_gastos):
        try:
            with open(ruta_json_gastos, 'r', encoding='utf-8') as f:
                content = json.load(f)
                datos_grupos = content.get('grupos', {})
            print(f"[INFO] Se cargaron gastos de servicios desde {os.path.basename(ruta_json_gastos)}")
        except Exception as e:
            print(f"[AVISO] No se pudo leer el archivo de gastos de servicios {ruta_json_gastos}: {e}")
    else:
        print(f"[AVISO] No se encontro el archivo de gastos de servicios en {ruta_json_gastos}")

    return datos_grupos

def cargar_distribucion_ventas(ruta_json_distribucion=None, df_todos=None):
    """
    Carga la distribución de ventas para prorrateo de envíos compartidos.
    Prioridad 1: Distribución dinámica calculada en memoria sobre las ventas reales.
    Prioridad 2 (Fallback): Archivo estático `_distribucion_ventas_envios.json`.
    """
    global _CACHE_DISTRIBUCION_DINAMICA

    # 1. Usar distribución dinámica si está disponible
    if df_todos is not None and hasattr(df_todos, 'attrs') and 'distribucion_dinamica' in df_todos.attrs and df_todos.attrs['distribucion_dinamica']:
        print("[INFO] Utilizando distribución de fletes compartidos calculada dinámicamente sobre comprobantes reales.")
        return df_todos.attrs['distribucion_dinamica']

    if _CACHE_DISTRIBUCION_DINAMICA:
        print("[INFO] Utilizando distribución de fletes compartidos en memoria calculada dinámicamente.")
        return _CACHE_DISTRIBUCION_DINAMICA

    # 2. Fallback a archivo JSON estático
    if not ruta_json_distribucion:
        ruta_json_distribucion = str(get_path("analytics_ecommerce", "_cache/_distribucion_ventas_envios.json"))

    datos_mensual = {}
    if os.path.exists(ruta_json_distribucion):
        try:
            with open(ruta_json_distribucion, 'r', encoding='utf-8') as f:
                content = json.load(f)
                datos_mensual = content.get('mensual', {})
            print(f"[INFO] Se cargó distribución de ventas estática desde {os.path.basename(ruta_json_distribucion)}")
        except Exception as e:
            print(f"[AVISO] No se pudo leer la distribución de ventas {ruta_json_distribucion}: {e}")
    else:
        print(f"[AVISO] No se encontró el archivo de distribución de ventas en {ruta_json_distribucion}")

    return datos_mensual

def obtener_peso_envio_tienda_mes(datos_distribucion, tienda_code, anio, mes):
    """
    Obtiene el peso de distribución (0.0 a 1.0) para una tienda y un mes (anio, mes).
    Si no existe registro para ese mes o tienda, retorna 0.0.
    """
    if not datos_distribucion:
        return 0.0

    str_mes = f"{anio:04d}-{mes:02d}"
    cod_upper = cfg_analytics.normalizar_codigo_tienda(tienda_code)

    m_data = datos_distribucion.get(str_mes, {})
    if not m_data:
        str_mes_short = f"{anio % 100:02d}_{mes:02d}"
        m_data = datos_distribucion.get(str_mes_short, {})
    if not m_data:
        return 0.0

    pesos_dict = m_data.get("pesos")
    if isinstance(pesos_dict, dict) and cod_upper in pesos_dict:
        return float(pesos_dict[cod_upper])

    clave_legacy = f"Peso{cod_upper}"
    if clave_legacy in m_data:
        return float(m_data[clave_legacy])

    return 0.0

def obtener_gastos_tienda_mes(datos_gastos, tienda_code, anio, mes):
    """
    Obtiene los gastos ('Cargos-Comisiones', 'Publicidad', 'Envíos', 'total_mes') para una tienda/grupo
    y un mes especifico (anio, mes), respetando `tiendas[].analytics.split_gastos`.
    """
    res = {'Cargos-Comisiones': 0.0, 'Publicidad': 0.0, 'Envíos': 0.0, 'total_mes': 0.0}
    if not datos_gastos:
        return res

    str_mes = f"{anio:04d}-{mes:02d}"
    code_raw_upper = str(tienda_code or "").strip().upper()
    clave_comp = cfg_analytics.get_clave_grupo_envio_compartido()
    if code_raw_upper == clave_comp or "+" in code_raw_upper:
        grupo_key = code_raw_upper
    else:
        grupo_key = cfg_analytics.normalizar_codigo_tienda(tienda_code)

    # 1. Si el grupo ya existe de forma explícita en datos_gastos (pre-calculado por proc_gastos_servicios)
    if grupo_key in datos_gastos and str_mes in datos_gastos[grupo_key].get('mensual', {}):
        m_data = datos_gastos[grupo_key]['mensual'][str_mes]
        res['Cargos-Comisiones'] = float(m_data.get('Cargos-Comisiones', 0.0))
        res['Publicidad'] = float(m_data.get('Publicidad', 0.0))
        res['Envíos'] = float(m_data.get('Envíos', 0.0))
        res['total_mes'] = float(m_data.get('total_mes', 0.0))
        return res

    # 2. Fallback dinámico si una tienda con `split_gastos` no estaba pre-calculada en datos_gastos
    splits_linked = cfg_analytics.get_splits_gastos_proveedor("linkedstore")
    split_map = {s["codigo"]: s for s in splits_linked}
    if len(splits_linked) > 1 and grupo_key in split_map:
        cod_tn = cfg_analytics.get_codigo_por_plataforma("tiendanube") or "TN"
        tn_mensual = datos_gastos.get(cod_tn, {}).get('mensual', {}).get(str_mes, {})
        if tn_mensual:
            detalle = tn_mensual.get('detalle', {})
            linked_bruto = float(detalle.get('Linkedstore_Bruto', tn_mensual.get('Cargos-Comisiones', 0.0)))
            pct_t = float(split_map[grupo_key]['pct'])
            comis_t = round(linked_bruto * pct_t, 2)
            res['Cargos-Comisiones'] = comis_t
            res['Publicidad'] = 0.0
            res['Envíos'] = 0.0
            res['total_mes'] = comis_t
        return res

    return res

def obtener_gastos_tienda_periodo(datos_gastos, tienda_code, meses_periodo):
    """
    Suma los gastos de una tienda/grupo para una lista de meses [(anio, mes), ...].
    """
    totales = {'Cargos-Comisiones': 0.0, 'Publicidad': 0.0, 'Envíos': 0.0, 'total_mes': 0.0}
    if not meses_periodo:
        return totales
    for (a, m) in meses_periodo:
        g = obtener_gastos_tienda_mes(datos_gastos, tienda_code, a, m)
        totales['Cargos-Comisiones'] += g['Cargos-Comisiones']
        totales['Publicidad'] += g['Publicidad']
        totales['Envíos'] += g['Envíos']
        totales['total_mes'] += g['total_mes']
    return totales
