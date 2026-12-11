import os
import sys
import json
import pandas as pd
from pathlib import Path

from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

def _obtener_valor_flexible(row_dict, nombres_posibles):
    """Busca una clave en el diccionario ignorando mayúsculas y espacios."""
    nombres_norm = {str(k).strip().upper(): k for k in row_dict.keys()}
    for pos in nombres_posibles:
        pos_norm = pos.strip().upper()
        if pos_norm in nombres_norm:
            original_key = nombres_norm[pos_norm]
            val = str(row_dict[original_key]).strip()
            if val and val.lower() != 'nan':
                return val
    return ""

def procesar_cancelados(mes: str, anio: str) -> bool:
    """
    Lee los archivos crudos (.txt, .tsv, .csv, .xlsx) de Movimientos y Facturas canceladas
    en `1_Entrada/cancelados/` y genera los archivos JSON correspondientes en `_cache/cancelados/`.
    """
    mes = str(mes).zfill(2)
    anio = str(anio)

    in_dir = obtener_ruta('cancelados_entrada')
    out_dir = obtener_ruta('cancelados_procesados')

    os.makedirs(out_dir, exist_ok=True)

    procesado_algo = False

    # 1. Movimientos Cancelados (AAAA_MM - Movimientos Cancelados.* con fallback a Movs_Cancelados_MM_AAAA.*)
    base_name_movs = f"Movs_Cancelados_{mes}_{anio}"
    std_name_movs = f"{anio}_{mes} - Movimientos Cancelados"
    candidates_movs = [
        os.path.join(in_dir, f"{std_name_movs}.txt"),
        os.path.join(in_dir, f"{std_name_movs}.tsv"),
        os.path.join(in_dir, f"{std_name_movs}.csv"),
        os.path.join(in_dir, f"{std_name_movs}.xlsx"),
        os.path.join(in_dir, f"{base_name_movs}.txt"),
        os.path.join(in_dir, f"{base_name_movs}.tsv"),
        os.path.join(in_dir, f"{base_name_movs}.csv"),
        os.path.join(in_dir, f"{base_name_movs}.xlsx")
    ]

    txt_movs = next((p for p in candidates_movs if os.path.exists(p)), None)

    if txt_movs:
        print(f"[ENTRADA] Cargando movimientos cancelados desde: {os.path.basename(txt_movs)}")
        try:
            if txt_movs.endswith('.xlsx'):
                df_movs = pd.read_excel(txt_movs)
            else:
                df_movs = pd.read_csv(txt_movs, sep='\t' if '\t' in open(txt_movs, 'r', encoding='utf-8', errors='ignore').readline() else r'\s+')
            
            records_movs = []
            for _, row in df_movs.iterrows():
                row_dict = row.to_dict()
                val_id = _obtener_valor_flexible(row_dict, ['ID', 'NRO_ID', 'ID_TRANS'])
                val_id_mp = _obtener_valor_flexible(row_dict, ['ID_MP', 'ID MP', 'IDMP'])
                if val_id or val_id_mp:
                    records_movs.append({"ID": val_id, "ID_MP": val_id_mp})
            
            json_movs_out = os.path.join(out_dir, f"{base_name_movs}.json")
            with open(json_movs_out, "w", encoding="utf-8") as f:
                json.dump(records_movs, f, indent=2)

            print(f"  [ÉXITO] Generado {os.path.basename(json_movs_out)} ({len(records_movs)} registros)")
            procesado_algo = True
        except Exception as e:
            print(f"  [ERROR] Falló la conversión de {os.path.basename(txt_movs)}: {e}")
    else:
        pass

    # 2. Facturas Canceladas (AAAA_MM - Facturas Canceladas.* con fallback a Facturas_Canceladas_MM_AAAA.*)
    base_name_fact = f"Facturas_Canceladas_{mes}_{anio}"
    std_name_fact = f"{anio}_{mes} - Facturas Canceladas"
    candidates_fact = [
        os.path.join(in_dir, f"{std_name_fact}.txt"),
        os.path.join(in_dir, f"{std_name_fact}.tsv"),
        os.path.join(in_dir, f"{std_name_fact}.csv"),
        os.path.join(in_dir, f"{std_name_fact}.xlsx"),
        os.path.join(in_dir, f"{base_name_fact}.txt"),
        os.path.join(in_dir, f"{base_name_fact}.tsv"),
        os.path.join(in_dir, f"{base_name_fact}.csv"),
        os.path.join(in_dir, f"{base_name_fact}.xlsx")
    ]

    txt_fact = next((p for p in candidates_fact if os.path.exists(p)), None)

    if txt_fact:
        try:
            if txt_fact.endswith('.xlsx'):
                df_fact = pd.read_excel(txt_fact)
            else:
                lines = [l.strip() for l in open(txt_fact, 'r', encoding='utf-8', errors='ignore').readlines() if l.strip()]
                if lines and lines[0].upper().startswith("FACTURA"):
                    lines = lines[1:]
                df_fact = pd.DataFrame({"Factura": lines})

            records_fact = []
            for _, row in df_fact.iterrows():
                row_dict = row.to_dict()
                val_fact = _obtener_valor_flexible(row_dict, ['Factura', 'Comprobante', 'Nro_Factura'])
                if val_fact:
                    records_fact.append({"Factura": val_fact})

            json_fact_out = os.path.join(out_dir, f"{base_name_fact}.json")
            with open(json_fact_out, "w", encoding="utf-8") as f:
                json.dump(records_fact, f, indent=2)

            procesado_algo = True
        except Exception as e:
            print(f"  [ERROR] Falló la conversión de {os.path.basename(txt_fact)}: {e}")
    else:
        pass

    return procesado_algo

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        procesar_cancelados(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python preparador_cancelados.py <MM> <AAAA>")
