import os
import re
import json
import glob
from datetime import datetime
import pandas as pd

def extraer_fecha_de_nombre(nombre_archivo):
    """
    Extrae la fecha de un nombre de archivo (ej: Costos-27-07-2026.xls o Costos 27-07-2026.xls).
    Soporta formatos DD-MM-YYYY y YYYY-MM-DD con separadores '-', '_', o '.'.
    Retorna un objeto datetime.date o None si no encuentra fecha valida.
    """
    # Buscar patron DD-MM-YYYY
    match_dmy = re.search(r'(\d{2})[-_.](\d{2})[-_.](\d{4})', nombre_archivo)
    if match_dmy:
        dia, mes, anio = map(int, match_dmy.groups())
        try:
            return datetime(anio, mes, dia).date()
        except ValueError:
            pass

    # Buscar patron YYYY-MM-DD
    match_ymd = re.search(r'(\d{4})[-_.](\d{2})[-_.](\d{2})', nombre_archivo)
    if match_ymd:
        anio, mes, dia = map(int, match_ymd.groups())
        try:
            return datetime(anio, mes, dia).date()
        except ValueError:
            pass

    return None

def extraer_lista_costos_evolutiva(directorio_origen, columna_clave="Id de producto", columna_valor="costo directo", ruta_salida_evolutiva=None, ruta_salida_plana=None, prefijo_archivo="Costos"):
    """
    Escanea directorio_origen buscando TODOS los archivos de costos (.xls, .xlsx),
    extrae sus fechas de registro, los ordena cronológicamente y calcula sus ventanas de vigencia:
    - Lista 1 (más antigua): aplica para toda fecha <= fecha_1.
    - Lista i: aplica desde fecha_(i-1) + 1 día hasta fecha_i.
    - Lista última: aplica desde fecha_(última-1) + 1 día hasta el infinito (abierta hacia adelante).

    Genera:
    1. ruta_salida_evolutiva: JSON con metadata y array 'linea_tiempo' para costeo temporal.
    2. ruta_salida_plana (opcional): JSON plano con la última lista (retrocompatibilidad).
    """
    if not os.path.exists(directorio_origen):
        raise FileNotFoundError(f"El directorio especificado no existe: {directorio_origen}")

    archivos_excel = []
    for ext in ("*.xls", "*.xlsx"):
        archivos_excel.extend(glob.glob(os.path.join(directorio_origen, ext)))

    if not archivos_excel:
        raise FileNotFoundError(f"No se encontraron archivos Excel (.xls / .xlsx) en: {directorio_origen}")

    candidatos = []
    for filepath in archivos_excel:
        nombre = os.path.basename(filepath)
        if nombre.startswith("~$") or "DEMO" in nombre.upper():
            continue
        fecha = extraer_fecha_de_nombre(nombre)
        if fecha:
            candidatos.append((fecha, filepath))
        else:
            mtime = os.path.getmtime(filepath)
            fecha_mod = datetime.fromtimestamp(mtime).date()
            candidatos.append((fecha_mod, filepath))

    if not candidatos:
        raise ValueError(f"No se encontraron listas de costos válidas en: {directorio_origen}")

    # Ordenar cronológicamente (más antiguo a más reciente)
    candidatos.sort(key=lambda x: x[0])

    print(f"[INFO] Se detectaron {len(candidatos)} listas de costos para la línea de tiempo:")

    from datetime import timedelta
    linea_tiempo = []
    ultima_lista_dict = {}

    for i, (fecha_archivo, filepath) in enumerate(candidatos):
        nombre_arch = os.path.basename(filepath)
        
        # Vigencia desde: día siguiente a la lista anterior (o None para la primera)
        if i == 0:
            vigencia_desde = None
        else:
            vigencia_desde = (candidatos[i - 1][0] + timedelta(days=1)).strftime("%Y-%m-%d")

        # Vigencia hasta: fecha de este archivo (o None si es la última, abierta hacia adelante)
        if i == len(candidatos) - 1:
            vigencia_hasta = None
        else:
            vigencia_hasta = fecha_archivo.strftime("%Y-%m-%d")

        print(f"  [{i+1}/{len(candidatos)}] {nombre_arch} (Fecha: {fecha_archivo}) -> Vigencia: [{vigencia_desde or '-inf'} a {vigencia_hasta or '+inf'}]")

        # Leer Excel
        try:
            try:
                df = pd.read_excel(filepath, engine='calamine')
            except Exception:
                df = pd.read_excel(filepath)
        except Exception as e:
            print(f"[AVISO] Error al leer {nombre_arch}: {e}")
            continue

        # Normalizar búsqueda de columnas de forma tolerante a mayúsculas/minúsculas y espacios
        col_map = {str(c).strip().lower(): c for c in df.columns}
        c_clave_act = col_map.get(columna_clave.strip().lower())
        c_valor_act = col_map.get(columna_valor.strip().lower())

        if not c_clave_act:
            raise KeyError(f"La columna clave '{columna_clave}' no existe en {nombre_arch}. Columnas disponibles: {df.columns.tolist()}")

        if not c_valor_act:
            raise KeyError(f"La columna valor '{columna_valor}' no existe en {nombre_arch}. Columnas disponibles: {df.columns.tolist()}")

        df_filtrado = df[[c_clave_act, c_valor_act]].dropna(subset=[c_clave_act]).copy()
        df_filtrado[c_clave_act] = df_filtrado[c_clave_act].astype(str).str.strip()

        dict_costos_item = {}
        for _, row in df_filtrado.iterrows():
            clave = str(row[c_clave_act]).strip()
            valor = row[c_valor_act]
            if pd.isna(valor):
                valor_final = 0.0
            elif isinstance(valor, (int, float)):
                valor_final = round(float(valor), 4)
            else:
                try:
                    valor_final = round(float(str(valor).replace(',', '.')), 4)
                except Exception:
                    valor_final = 0.0
            dict_costos_item[clave] = valor_final

        item_nodo = {
            "fecha_archivo": fecha_archivo.strftime("%Y-%m-%d"),
            "archivo": nombre_arch,
            "vigencia_desde": vigencia_desde,
            "vigencia_hasta": vigencia_hasta,
            "total_skus": len(dict_costos_item),
            "costos": dict_costos_item
        }
        linea_tiempo.append(item_nodo)
        ultima_lista_dict = dict_costos_item

    estructura_evolutiva = {
        "metadatos": {
            "fecha_generacion": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "total_versiones": len(linea_tiempo),
            "descripcion": "Línea temporal de costos directos según fecha de registro y ventanas de vigencia"
        },
        "linea_tiempo": linea_tiempo
    }

    # Guardar JSON evolutivo si se indicó ruta
    if ruta_salida_evolutiva:
        dir_salida = os.path.dirname(ruta_salida_evolutiva)
        if dir_salida and not os.path.exists(dir_salida):
            os.makedirs(dir_salida, exist_ok=True)
        with open(ruta_salida_evolutiva, 'w', encoding='utf-8') as f:
            json.dump(estructura_evolutiva, f, ensure_ascii=False, indent=2)
        print(f"[EXITO] Línea de tiempo de costos guardada en: {ruta_salida_evolutiva}")

    # Guardar JSON plano si se indicó ruta (retrocompatibilidad)
    if ruta_salida_plana:
        dir_salida_plana = os.path.dirname(ruta_salida_plana)
        if dir_salida_plana and not os.path.exists(dir_salida_plana):
            os.makedirs(dir_salida_plana, exist_ok=True)
        with open(ruta_salida_plana, 'w', encoding='utf-8') as f:
            json.dump(ultima_lista_dict, f, ensure_ascii=False, indent=4)
        print(f"[EXITO] Lista de costos plana (última versión) guardada en: {ruta_salida_plana}")

    archivo_mas_reciente = candidatos[-1][1]
    return archivo_mas_reciente, len(ultima_lista_dict)

def extraer_excel_a_json_mapeo(directorio_origen, columna_clave, columna_valor, ruta_salida_json, prefijo_archivo="Costos"):
    """
    Función de compatibilidad: genera tanto la lista evolutiva como la plana.
    """
    dir_salida = os.path.dirname(ruta_salida_json)
    ruta_evolutiva = os.path.join(dir_salida, "lista_de_costos_evolutiva.json")
    return extraer_lista_costos_evolutiva(
        directorio_origen=directorio_origen,
        columna_clave=columna_clave,
        columna_valor=columna_valor,
        ruta_salida_evolutiva=ruta_evolutiva,
        ruta_salida_plana=ruta_salida_json,
        prefijo_archivo=prefijo_archivo
    )
