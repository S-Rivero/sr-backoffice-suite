import os
import sys
import re
import warnings
import datetime
import pandas as pd
import numpy as np
from pathlib import Path

from sr_backoffice.core.config_negocio import get_logistica_mp
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

warnings.simplefilter(action='ignore', category=UserWarning)

COLS_MATCH_VISA = [
    'Banco', 'Fecha Visa', 'Comprobante Visa', 'Monto Visa ($)',
    'Fecha Contable', 'Nro Factura', 'Monto Contable ($)',
    'Diferencia Monto ($)', 'Diferencia Días'
]
COLS_SV_VISA = ['Banco', 'Fecha Visa', 'Comprobante', 'Monto Visa ($)']
COLS_SP_VISA = ['Fecha Contable', 'Nro Factura', 'Monto Contable ($)']

COLS_MATCH_MP = [
    'Fecha MP', 'Operación MP', 'Monto MP ($)',
    'Fecha Contable', 'Nro Factura', 'Monto Contable ($)',
    'Diferencia Monto ($)', 'Diferencia Días'
]
COLS_S_MP = ['Fecha MP', 'Operación MP', 'Monto MP ($)']
COLS_SP_MP = ['Fecha Contable', 'Nro Factura', 'Monto Contable ($)']


def _limpiar_texto(val) -> str:
    if val is None or pd.isna(val):
        return ''
    s = str(val).strip()
    return '' if s in ('nan', 'None', 'NaN') else s


def _formatear_fecha_corta(val) -> str:
    if val is None or pd.isna(val):
        return '-'
    val_str = str(val).strip()
    if not val_str or val_str in ('-', 'nan', 'None'):
        return '-'
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return val.strftime('%d/%m')
    meses_es_en = {
        'ene': 'Jan', 'feb': 'Feb', 'mar': 'Mar', 'abr': 'Apr',
        'may': 'May', 'jun': 'Jun', 'jul': 'Jul', 'ago': 'Aug',
        'set': 'Sep', 'sep': 'Sep', 'oct': 'Oct', 'nov': 'Nov', 'dic': 'Dec'
    }
    limpio = val_str
    for es, en in meses_es_en.items():
        limpio = re.sub(rf'\b{es}\b', en, limpio, flags=re.IGNORECASE)
    try:
        dt = pd.to_datetime(limpio, dayfirst=True)
        return dt.strftime('%d/%m')
    except Exception:
        return val_str


def _extraer_plazos_tarjetas(file_extraido: str) -> tuple:
    if not os.path.exists(file_extraido):
        return "No especificados", {}
    try:
        df_res_general = pd.read_excel(file_extraido, sheet_name="Resumen General", header=9)
        plazos_list = []
        plazos_dict = {}
        for _, row in df_res_general.iterrows():
            banco_val = _limpiar_texto(row.get('Banco', ''))
            if banco_val and banco_val.lower() != 'total' and not row.isna().all():
                c_act = _formatear_fecha_corta(row.get('Cierre Actual', None))
                vto = _formatear_fecha_corta(row.get('Vencimiento', None))
                if c_act != '-' or vto != '-':
                    plazos_list.append(f"{banco_val} (Cierre: {c_act} | Vence: {vto})")
                    plazos_dict[banco_val] = {'cierre': c_act, 'vencimiento': vto}
        if plazos_list:
            return " | ".join(plazos_list), plazos_dict
    except Exception:
        pass
    return "No especificados", {}


def _formatear_comprobante(v_row) -> str:
    val = v_row.get('Comprobante', None)
    if pd.notna(val):
        if isinstance(val, (int, float, np.integer, np.floating)):
            try:
                s = str(int(val)).strip()
                if s and s not in ('nan', 'None'):
                    return s
            except Exception:
                pass
        s_val = str(val).strip()
        try:
            val_float = float(s_val)
            if not pd.isna(val_float):
                s_val = str(int(val_float))
        except Exception:
            pass
        if s_val and s_val not in ('nan', 'None'):
            return s_val
    det = v_row.get('Detalle', '')
    if pd.notna(det):
        s_det = str(det).strip()
        if s_det and s_det not in ('nan', 'None'):
            return s_det
    return ''


def _extraer_id_mp(row) -> str:
    for col in ('ID_MP', 'ID', 'Operacion_MP', 'Operacion', 'Nro_Operacion'):
        val = row.get(col, None)
        if pd.notna(val):
            s = str(val).strip()
            if s and s not in ('nan', 'None', 'NaN'):
                if isinstance(val, (int, float, np.integer, np.floating)):
                    try:
                        return str(int(val))
                    except Exception:
                        pass
                if s.endswith('.0'):
                    s = s[:-2]
                return s
    return ''


def ejecutar_matcheo_visa_envios_core(mes: str, anio: str) -> dict:
    """
    Motor contable de conciliación de Envíos Andreani.
    Filtra los 3 insumos de Andreani:
      1. Comprobantes Pendientes (Cliente/Proveedor Andreani)
      2. Movimientos Visa (Rubro/Detalle Andreani)
      3. Movimientos Mercado Pago (Grupo Andreani)

    Ejecuta 2 cruces contables independientes:
      - Tabla 1: Comprobantes Pendientes vs Movimientos Visa
      - Tabla 2: Comprobantes Pendientes vs Movimientos Mercado Pago
    """
    mes = str(mes).zfill(2)
    anio = str(anio)

    path_visa = obtener_ruta('visa_clasificados')
    path_pend = obtener_ruta('comprobantes_procesados')
    path_mp = obtener_ruta('movs_mp_clasificados')
    path_visa_raw = obtener_ruta('movs_visa')

    file_visa_proc = os.path.join(path_visa, f"{anio}-{mes}-VISA_MP_Procesado.xlsx")
    file_visa_env = os.path.join(path_visa, f"{anio}-{mes}-VISA_MP_Envios.xlsx")
    file_pend = os.path.join(path_pend, f"PendProcesados-{anio}-{mes}.xlsx")
    file_mp = os.path.join(path_mp, f"MP_Leido-{anio}-{mes}.xlsx")

    # 1. Ingesta de Visa Envíos (Andreani) con auto-previsión de insumos
    if not os.path.exists(file_visa_proc):
        from sr_backoffice.conciliaciones_mp.ingesta_visa.prep_visa import procesar_preparacion_visa
        try:
            procesar_preparacion_visa(mes, anio)
        except Exception:
            pass

    df_visa = pd.DataFrame()
    if os.path.exists(file_visa_proc):
        try:
            df_visa = pd.read_excel(file_visa_proc, sheet_name='MP Envios')
        except Exception:
            pass
    if df_visa.empty and os.path.exists(file_visa_env):
        try:
            df_visa = pd.read_excel(file_visa_env, sheet_name='Detalle MP')
        except Exception:
            pass

    # Fallback inteligente si df_visa sigue vacío
    if df_visa.empty:
        from sr_backoffice.conciliaciones_mp.ingesta_visa.prep_visa import procesar_preparacion_visa
        try:
            procesar_preparacion_visa(mes, anio)
            if os.path.exists(file_visa_proc):
                try:
                    df_visa = pd.read_excel(file_visa_proc, sheet_name='MP Envios')
                except Exception:
                    pass
            if df_visa.empty and os.path.exists(file_visa_env):
                try:
                    df_visa = pd.read_excel(file_visa_env, sheet_name='Detalle MP')
                except Exception:
                    pass
        except Exception:
            pass

    # Búsqueda de file_extraido (prioridad path_visa, fallback defensivo path_visa_raw)
    file_extraido = os.path.join(path_visa, f"{anio}-{mes}-VISA_Extraido.xlsx")
    if not os.path.exists(file_extraido):
        file_extraido_raw = os.path.join(path_visa_raw, f"{anio}-{mes}-VISA_Extraido.xlsx")
        if os.path.exists(file_extraido_raw):
            file_extraido = file_extraido_raw

    plazos_str, plazos_dict = _extraer_plazos_tarjetas(file_extraido)

    logistica = get_logistica_mp()
    cod_log = next(
        (str(item.get("codigo", "")).strip().upper() for item in logistica if item.get("codigo")),
        "ANDREANI",
    )

    # 2. Ingesta de MP Leído (Grupo logístico configurado)
    df_mp_and = pd.DataFrame()
    if os.path.exists(file_mp):
        try:
            df_mp_raw = pd.read_excel(file_mp, sheet_name='MP_Leido')
            if not df_mp_raw.empty and 'Grupo' in df_mp_raw.columns:
                df_mp_and = df_mp_raw[df_mp_raw['Grupo'].astype(str).str.upper() == cod_log].copy()
        except Exception:
            pass

    # 3. Ingesta de Pendientes Proveedores (logística configurada)
    df_pend = pd.DataFrame()
    if os.path.exists(file_pend):
        try:
            df_pend = pd.read_excel(file_pend)
        except Exception:
            pass

    if not df_pend.empty and 'Cliente' in df_pend.columns:
        df_pend = df_pend[df_pend['Cliente'].astype(str).str.upper().str.contains(cod_log)].copy()

    # Pre-procesamiento de fechas y montos (redondeo a 2 decimales para precisión contable)
    if not df_visa.empty:
        df_visa = df_visa.copy()
        df_visa['Fecha_dt'] = pd.to_datetime(df_visa['Fecha'], errors='coerce')
        if 'Pesos' in df_visa.columns:
            df_visa['Monto_num'] = pd.to_numeric(df_visa['Pesos'], errors='coerce').fillna(0).abs().round(2)
        elif 'Monto' in df_visa.columns:
            df_visa['Monto_num'] = pd.to_numeric(df_visa['Monto'], errors='coerce').fillna(0).abs().round(2)
        else:
            df_visa['Monto_num'] = 0.0

        if 'TipoGasto' in df_visa.columns:
            df_visa = df_visa[df_visa['TipoGasto'].astype(str).str.upper().str.contains(cod_log)].copy()

    if not df_pend.empty:
        df_pend = df_pend.copy()
        df_pend['Fecha_dt'] = pd.to_datetime(df_pend['Fecha'], errors='coerce')
        df_pend['Monto_num'] = pd.to_numeric(df_pend['Monto'], errors='coerce').fillna(0).abs().round(2)

    if not df_mp_and.empty:
        df_mp_and = df_mp_and.copy()
        df_mp_and['Fecha_dt'] = pd.to_datetime(df_mp_and['Fecha'], errors='coerce')
        df_mp_and['Monto_num'] = pd.to_numeric(df_mp_and['Bruto_MP'], errors='coerce').fillna(0).abs().round(2)

    # ====================================================
    # CRUCE 1: PENDIENTES ANDREANI vs MOVIMIENTOS VISA
    # ====================================================
    matches_visa = []
    v_used, p_used_visa = set(), set()

    if not df_visa.empty and not df_pend.empty:
        for v_idx, v_row in df_visa.iterrows():
            m_v = round(float(v_row['Monto_num']), 2)
            cands = df_pend[~df_pend.index.isin(p_used_visa) & (df_pend['Monto_num'].round(2) == m_v)]
            if not cands.empty:
                cands = cands.copy()
                cands['dias_diff'] = (cands['Fecha_dt'] - v_row['Fecha_dt']).abs().dt.days
                best_p_idx = cands.sort_values('dias_diff').index[0]
                best_p = cands.loc[best_p_idx]

                m_contable = round(float(best_p['Monto_num']), 2)
                dif_monto = round(m_v - m_contable, 2)
                dias_diff_val = int(best_p['dias_diff']) if pd.notna(best_p['dias_diff']) else 0

                matches_visa.append({
                    'Banco': _limpiar_texto(v_row.get('Banco', '')),
                    'Fecha Visa': v_row['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(v_row['Fecha_dt']) else str(v_row['Fecha']),
                    'Comprobante Visa': _formatear_comprobante(v_row),
                    'Monto Visa ($)': m_v,
                    'Fecha Contable': best_p['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(best_p['Fecha_dt']) else str(best_p['Fecha']),
                    'Nro Factura': _limpiar_texto(best_p.get('NroFactura', '')),
                    'Monto Contable ($)': m_contable,
                    'Diferencia Monto ($)': dif_monto,
                    'Diferencia Días': dias_diff_val
                })
                v_used.add(v_idx)
                p_used_visa.add(best_p_idx)

    v_solo = df_visa[~df_visa.index.isin(v_used)] if not df_visa.empty else pd.DataFrame()
    v_solo_rows = []
    if not v_solo.empty:
        for _, r in v_solo.iterrows():
            v_solo_rows.append({
                'Banco': _limpiar_texto(r.get('Banco', '')),
                'Fecha Visa': r['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(r['Fecha_dt']) else str(r['Fecha']),
                'Comprobante': _formatear_comprobante(r),
                'Monto Visa ($)': round(float(r['Monto_num']), 2)
            })

    p_solo_visa = df_pend[~df_pend.index.isin(p_used_visa)] if not df_pend.empty else pd.DataFrame()
    p_solo_visa_rows = []
    if not p_solo_visa.empty:
        for _, r in p_solo_visa.iterrows():
            p_solo_visa_rows.append({
                'Fecha Contable': r['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(r['Fecha_dt']) else str(r['Fecha']),
                'Nro Factura': _limpiar_texto(r.get('NroFactura', '')),
                'Monto Contable ($)': round(float(r['Monto_num']), 2)
            })

    # ====================================================
    # CRUCE 2: PENDIENTES ANDREANI vs MOVIMIENTOS MERCADO PAGO
    # ====================================================
    matches_mp = []
    mp_used, p_used_mp = set(), set()

    if not df_mp_and.empty and not df_pend.empty:
        for mp_idx, mp_row in df_mp_and.iterrows():
            m_mp = round(float(mp_row['Monto_num']), 2)
            cands = df_pend[~df_pend.index.isin(p_used_visa) & ~df_pend.index.isin(p_used_mp) & (df_pend['Monto_num'].round(2) == m_mp)]
            if not cands.empty:
                cands = cands.copy()
                cands['dias_diff'] = (cands['Fecha_dt'] - mp_row['Fecha_dt']).abs().dt.days
                best_p_idx = cands.sort_values('dias_diff').index[0]
                best_p = cands.loc[best_p_idx]

                m_contable = round(float(best_p['Monto_num']), 2)
                dif_monto = round(m_mp - m_contable, 2)
                dias_diff_val = int(best_p['dias_diff']) if pd.notna(best_p['dias_diff']) else 0

                matches_mp.append({
                    'Fecha MP': mp_row['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(mp_row['Fecha_dt']) else str(mp_row['Fecha']),
                    'Operación MP': _extraer_id_mp(mp_row),
                    'Monto MP ($)': m_mp,
                    'Fecha Contable': best_p['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(best_p['Fecha_dt']) else str(best_p['Fecha']),
                    'Nro Factura': _limpiar_texto(best_p.get('NroFactura', '')),
                    'Monto Contable ($)': m_contable,
                    'Diferencia Monto ($)': dif_monto,
                    'Diferencia Días': dias_diff_val
                })
                mp_used.add(mp_idx)
                p_used_mp.add(best_p_idx)

    mp_solo = df_mp_and[~df_mp_and.index.isin(mp_used)] if not df_mp_and.empty else pd.DataFrame()
    mp_solo_rows = []
    if not mp_solo.empty:
        for _, r in mp_solo.iterrows():
            mp_solo_rows.append({
                'Fecha MP': r['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(r['Fecha_dt']) else str(r['Fecha']),
                'Operación MP': _extraer_id_mp(r),
                'Monto MP ($)': round(float(r['Monto_num']), 2)
            })

    p_solo_mp = df_pend[~df_pend.index.isin(p_used_mp)] if not df_pend.empty else pd.DataFrame()
    p_solo_mp_rows = []
    if not p_solo_mp.empty:
        for _, r in p_solo_mp.iterrows():
            p_solo_mp_rows.append({
                'Fecha Contable': r['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(r['Fecha_dt']) else str(r['Fecha']),
                'Nro Factura': _limpiar_texto(r.get('NroFactura', '')),
                'Monto Contable ($)': round(float(r['Monto_num']), 2)
            })

    # Facturas ERP consolidadas no conciliadas ni en Visa ni en MP
    p_used_total = p_used_visa.union(p_used_mp)
    p_solo_total = df_pend[~df_pend.index.isin(p_used_total)] if not df_pend.empty else pd.DataFrame()
    p_solo_total_rows = []
    if not p_solo_total.empty:
        for _, r in p_solo_total.iterrows():
            p_solo_total_rows.append({
                'Fecha Contable': r['Fecha_dt'].strftime('%Y-%m-%d') if pd.notna(r['Fecha_dt']) else str(r['Fecha']),
                'Nro Factura': _limpiar_texto(r.get('NroFactura', '')),
                'Monto Contable ($)': round(float(r['Monto_num']), 2)
            })

    # ====================================================
    # ESQUEMAS GARANTIZADOS EN DATAFRAMES
    # ====================================================
    df_match_visa = pd.DataFrame(matches_visa)[COLS_MATCH_VISA] if matches_visa else pd.DataFrame(columns=COLS_MATCH_VISA)
    df_sv_visa = pd.DataFrame(v_solo_rows)[COLS_SV_VISA] if v_solo_rows else pd.DataFrame(columns=COLS_SV_VISA)
    df_sp_visa = pd.DataFrame(p_solo_visa_rows)[COLS_SP_VISA] if p_solo_visa_rows else pd.DataFrame(columns=COLS_SP_VISA)

    df_match_mp = pd.DataFrame(matches_mp)[COLS_MATCH_MP] if matches_mp else pd.DataFrame(columns=COLS_MATCH_MP)
    df_s_mp = pd.DataFrame(mp_solo_rows)[COLS_S_MP] if mp_solo_rows else pd.DataFrame(columns=COLS_S_MP)
    df_sp_mp = pd.DataFrame(p_solo_mp_rows)[COLS_SP_MP] if p_solo_mp_rows else pd.DataFrame(columns=COLS_SP_MP)
    df_sp_total = pd.DataFrame(p_solo_total_rows)[COLS_SP_VISA] if p_solo_total_rows else pd.DataFrame(columns=COLS_SP_VISA)

    return {
        'df_match_visa': df_match_visa,
        'df_sv_visa': df_sv_visa,
        'df_sp_visa': df_sp_visa,
        'df_match_mp': df_match_mp,
        'df_s_mp': df_s_mp,
        'df_sp_mp': df_sp_mp,
        'df_sp_total': df_sp_total,
        'plazos_str': plazos_str,
        'plazos_dict': plazos_dict
    }


def ejecutar_conciliacion_visa_envios(mes: str, anio: str):
    """
    Orquestación completa: ejecuta el motor contable core y luego el presentador Excel.
    """
    from sr_backoffice.conciliaciones_mp.envios.out_envios import generar_excel_visa_envios
    return generar_excel_visa_envios(ejecutar_matcheo_visa_envios_core(mes, anio), mes, anio)


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        ejecutar_conciliacion_visa_envios(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python conciliador_visa_envios.py <MM> <AAAA>")
