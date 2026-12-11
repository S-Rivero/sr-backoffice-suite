import os
import re
import sys
import json
from datetime import datetime

from pathlib import Path

from sr_backoffice.analytics_ecommerce import cfg_analytics
from sr_backoffice.core.paths import get_path

def procesar_distribucion_ventas(ruta_archivo):
    if not os.path.exists(ruta_archivo):
        print(f"[ERROR] No existe el archivo {ruta_archivo}")
        return

    with open(ruta_archivo, 'r', encoding='utf-8') as f:
        contenido = f.read()

    # Patron para capturar tuple (26_01; 60; 21) o variaciones de separadores
    patron = r'\(\s*(\d{2}_\d{2})\s*;\s*(\d+)\s*;\s*(\d+)\s*\)'
    matches = re.findall(patron, contenido)

    if not matches:
        # Intentar buscar por lineas individuales si el formato cambia ligeramente
        lineas = [l.strip() for l in contenido.splitlines() if l.strip()]
        for l in lineas:
            m = re.search(r'(\d{2}_\d{2})\s*;\s*(\d+)\s*;\s*(\d+)', l)
            if m:
                matches.append(m.groups())

    tiendas_comp = cfg_analytics.get_tiendas_envio_compartido()
    cod_a = tiendas_comp[0] if len(tiendas_comp) >= 1 else "WEB"
    cod_b = tiendas_comp[1] if len(tiendas_comp) >= 2 else "TN"
    nom_a = cfg_analytics.obtener_nombre_tienda(cod_a)
    nom_b = cfg_analytics.obtener_nombre_tienda(cod_b)

    mensual_data = {}

    for fecha_short, cant_a_str, cant_b_str in matches:
        cant_a = int(cant_a_str)
        cant_b = int(cant_b_str)
        cant_total = cant_a + cant_b

        peso_a = round(cant_a / cant_total, 4) if cant_total > 0 else 0.0
        peso_b = round(cant_b / cant_total, 4) if cant_total > 0 else 0.0

        # Formatear clave en formato YYYY-MM (ej: 26_01 -> 2026-01) y clave YY_MM (ej: 26_01)
        partes = fecha_short.split('_')
        anio_full = f"20{partes[0]}"
        mes_full = partes[1]
        key_standard = f"{anio_full}-{mes_full}"

        item_data = {
            "fecha_original": fecha_short,
            "cantidades": {cod_a: cant_a, cod_b: cant_b},
            "pesos": {cod_a: peso_a, cod_b: peso_b},
            f"Cant{cod_a}": cant_a,
            f"Cant{cod_b}": cant_b,
            "CantTotal": cant_total,
            f"Peso{cod_a}": peso_a,
            f"Peso{cod_b}": peso_b,
        }

        # Permitir buscar tanto por "2026-01" como por "26_01"
        mensual_data[key_standard] = item_data
        mensual_data[fecha_short] = item_data

    resultado = {
        "metadatos": {
            "fecha_actualizacion": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "tiendas": [cod_a, cod_b],
            "descripcion": f"Distribución mensual de facturas y pesos entre {nom_a} ({cod_a}) y {nom_b} ({cod_b})"
        },
        "mensual": mensual_data
    }

    with open(ruta_archivo, 'w', encoding='utf-8') as f:
        json.dump(resultado, f, indent=2, ensure_ascii=False)

    print(f"[EXITO] Archivo JSON generado en {ruta_archivo} con {len(matches)} meses procesados.")

if __name__ == "__main__":
    procesar_distribucion_ventas(str(get_path("analytics_ecommerce", "_cache/_distribucion_ventas_envios.json")))
