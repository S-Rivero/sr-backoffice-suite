"""
Parser oficial para extractos bancarios / mayor de cartera del ERP contable.
Módulo: conciliacion_bancaria/in_erp.py
Responsabilidad: Extraer movimientos del ERP soportando formato nativo MovsCarteras (.xls)
y formato histórico tabular (.xlsx, .ods), aislando asientos globales del banco
(débitos impositivos/comisiones agrupadas) de las operaciones individuales,
normalizando al esquema canónico Decimal.
"""

from __future__ import annotations

import re
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from sr_backoffice.conciliacion_bancaria.cfg_mapeador import resolver_concepto_estandar_erp
from sr_backoffice.conciliacion_bancaria.tool_buscador import extraer_periodo_de_nombre
from sr_backoffice.core.config_negocio import get_erp_config


def _nombre_erp() -> str:
    """Retorna el nombre configurable del ERP contable (default: 'ERP')."""
    try:
        nombre = str(get_erp_config().get("nombre", "ERP")).strip()
        return nombre or "ERP"
    except Exception:
        return "ERP"


def _leer_excel_universal(path: Path) -> pd.DataFrame:
    """
    Lee un archivo de hoja de cálculo (.xlsx, .xls, .ods) de forma universal.
    Prioriza el motor 'calamine' por velocidad y soporte nativo .xls/.xlsx/.ods.
    Provee fallback a motores específicos si fuera necesario.
    """
    try:
        return pd.read_excel(path, engine="calamine", header=None)
    except Exception as e_calamine:
        ext = path.suffix.lower()
        if ext == ".xls":
            try:
                return pd.read_excel(path, engine="xlrd", header=None)
            except Exception:
                raise e_calamine
        elif ext == ".ods":
            try:
                return pd.read_excel(path, engine="odf", header=None)
            except Exception:
                raise e_calamine
        elif ext == ".xlsx":
            try:
                return pd.read_excel(path, engine="openpyxl", header=None)
            except Exception:
                raise e_calamine
        else:
            raise e_calamine


def _parsear_decimal_argentino(val: Any) -> Decimal:
    """Convierte importes en formato string argentino ('1.201.164,61'), float o int a Decimal exacto."""
    if val is None or pd.isna(val):
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return val.quantize(Decimal("0.01"))
    if isinstance(val, int):
        return Decimal(val).quantize(Decimal("0.01"))
    if isinstance(val, float):
        return Decimal(f"{val:.2f}")
    s = str(val).strip()
    if not s or s == "-":
        return Decimal("0.00")
    if "," in s and "." in s:
        # Formato argentino estándar: 1.201.164,61 -> 1201164.61
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        # Formato con coma decimal: 1924876,91 -> 1924876.91
        s = s.replace(",", ".")
    elif "." in s:
        # Si tiene múltiples puntos, son separadores de miles
        parts = s.split(".")
        if len(parts) > 2:
            s = s.replace(".", "")
    try:
        return Decimal(s).quantize(Decimal("0.01"))
    except Exception:
        return Decimal("0.00")


def _parsear_fecha(val: Any) -> Optional[date]:
    """Normaliza fechas a datetime.date."""
    if val is None or pd.isna(val):
        return None
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _limpiar_numero(val: Any) -> str:
    """Limpia número de comprobante o cheque quitando ceros a la izquierda y decimales espurios."""
    if val is None or pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s_clean = s.lstrip("0")
    return s_clean if s_clean else ("0" if s == "0" or s.startswith("0") else "")


def clasificar_movimiento_erp(desc: str, comprobante: str, banco: str = "Galicia") -> Tuple[str, str, str]:
    """
    Clasifica un movimiento del ERP según el pipeline de 4 etapas:
    Retorna: (clase, categoria, tipo_comprobante)

    - clase: 'OPERATIVO' | 'FISCAL_BANCARIO'
    - categoria: 'BANCO_GLOBAL' | 'OPERATIVO'
    - tipo_comprobante: código limpio o 'LOTE_BANCO'
    """
    desc_upper = (desc or "").strip().upper()
    comp_upper = (comprobante or "").strip().upper()
    banco_upper = (banco or "").strip().upper()

    # Detección de operaciones bancarias explícitas que NO son asientos impositivos/comisiones
    es_operacion_bancaria_explicita = any(k in desc_upper for k in [
        "DEPOSITO BANCO", "DEPÓSITO BANCO", "VENTA DE VALORES",
        "PAGO VISA", "PAGO TC", "TARJETA", "TRANSFERENCIA",
        "PRESTAMO", "PRÉSTAMO", "CANCELACION", "CANCELACIÓN",
        "SALDO PRESTAMO", "SALDOS PRESTAMO", "SELLOS PRESTAMO",
    ])

    if not es_operacion_bancaria_explicita:
        # Variantes de razón social del banco en el ERP para asientos globales de gastos/impuestos
        patrones_banco = [f"BANCO {banco_upper}"]
        if banco_upper == "NACION":
            patrones_banco.extend(["BANCO DE LA NACION", "BNA"])
        elif banco_upper == "GALICIA":
            patrones_banco.extend(["BANCO GALICIA Y BS.AS.", "BANCO DE GALICIA"])
        elif banco_upper == "MACRO":
            patrones_banco.extend(["BANCO MACRO S.A."])
        elif banco_upper == "COMAFI":
            patrones_banco.extend(["BANCO COMAFI S.A."])

        if any(pat in desc_upper for pat in patrones_banco):
            return "FISCAL_BANCARIO", "BANCO_GLOBAL", (comp_upper or "LOTE_BANCO")

        # Gastos bancarios o impuestos consolidados en el ERP
        if any(k in desc_upper for k in ["GASTOS BANCARIOS", "COMISIONES BANCARIAS", "IMP. DEB/CRED"]):
            return "FISCAL_BANCARIO", "BANCO_GLOBAL", (comp_upper or "GASTO_BANC")

    return "OPERATIVO", "OPERATIVO", (comp_upper or "OPERATIVO")


def parsear_erp(ruta_archivo: Path | str, banco: str = "Galicia") -> Dict[str, Any]:
    """
    Lee y parsea un archivo exportado del ERP contable (.xlsx, .xls, .ods).
    Soporta formato histórico tabular y formato nativo MovsCarteras (.xls).
    Aplica segregación estricta en Operativos vs Fiscal/Bancario.

    Args:
        ruta_archivo: Ruta al archivo Excel/ODS del ERP.
        banco: Nombre del banco asociado (ej. 'Galicia', 'Comafi').

    Returns:
        Diccionario con DataFrame canónico, totales por clase y saldos Decimal.
    """
    erp_nom = _nombre_erp()
    path = Path(ruta_archivo)
    if not path.exists():
        raise FileNotFoundError(f"[ERROR] No existe el archivo de {erp_nom} en: {path}")

    df_raw = _leer_excel_universal(path)
    if df_raw.empty:
        raise ValueError(f"[ERROR] El archivo de {erp_nom} está vacío: {path.name}")

    # 1. Búsqueda de Saldo Anterior en celdas iniciales (ej. Formato MovsCarteras fila 0)
    saldo_inicial = Decimal("0.00")
    for r in range(min(5, len(df_raw))):
        for c in range(len(df_raw.columns)):
            cv = str(df_raw.iloc[r, c]).strip() if pd.notna(df_raw.iloc[r, c]) else ""
            if "saldo anterior" in cv.lower():
                if ":" in cv:
                    saldo_inicial = _parsear_decimal_argentino(cv.split(":", 1)[1])
                    break
        if saldo_inicial != Decimal("0.00"):
            break

    # 2. Localizar fila de encabezados dinámicamente
    header_row_idx = None
    col_map: Dict[str, int] = {}
    for r in range(min(15, len(df_raw))):
        vals = [str(x).strip().lower() for x in df_raw.iloc[r] if pd.notna(x)]
        if "fecha" in vals and any(k in vals for k in ["comprobante", "cartera", "titular", "detalle"]):
            header_row_idx = r
            for c in range(len(df_raw.columns)):
                cell_v = str(df_raw.iloc[r, c]).strip().lower() if pd.notna(df_raw.iloc[r, c]) else ""
                if "fecha" in cell_v:
                    col_map["fecha"] = c
                elif "comprobante" in cell_v:
                    col_map["comprobante"] = c
                elif any(k in cell_v for k in ["detalle", "numero", "nro"]) or ("n" in cell_v and "mero" in cell_v):
                    col_map["numero"] = c
                elif any(k in cell_v for k in ["cartera", "titular", "descripcion", "descripcin"]):
                    col_map["titular"] = c
                elif any(k in cell_v for k in ["entrada", "debe", "ingreso"]):
                    col_map["entrada"] = c
                elif any(k in cell_v for k in ["salida", "haber", "egreso"]):
                    col_map["salida"] = c
                elif "saldo" in cell_v:
                    col_map["saldo"] = c
            break

    if header_row_idx is None:
        raise ValueError(f"[ERROR] No se pudo encontrar el encabezado de {erp_nom} en {path.name}")

    start_data_row = header_row_idx + 1

    # 3. Formato Histórico: si la fila inmediatamente siguiente es 'Saldo Anterior'
    if "titular" in col_map and start_data_row < len(df_raw):
        next_titular = str(df_raw.iloc[start_data_row, col_map["titular"]]).strip().lower() if pd.notna(df_raw.iloc[start_data_row, col_map["titular"]]) else ""
        if "saldo anterior" in next_titular:
            if saldo_inicial == Decimal("0.00"):
                if "saldo" in col_map and pd.notna(df_raw.iloc[start_data_row, col_map["saldo"]]):
                    saldo_inicial = _parsear_decimal_argentino(df_raw.iloc[start_data_row, col_map["saldo"]])
                elif "salida" in col_map and pd.notna(df_raw.iloc[start_data_row, col_map["salida"]]):
                    sal = _parsear_decimal_argentino(df_raw.iloc[start_data_row, col_map["salida"]])
                    saldo_inicial = -sal if sal > Decimal("0.00") else sal
            start_data_row += 1

    movimientos: List[Dict[str, Any]] = []
    saldo_final_registrado: Optional[Decimal] = None
    saldo_acumulado = saldo_inicial

    col_fecha = col_map.get("fecha")
    col_comp = col_map.get("comprobante")
    col_num = col_map.get("numero")
    col_tit = col_map.get("titular")
    col_ent = col_map.get("entrada")
    col_sal = col_map.get("salida")
    col_sld = col_map.get("saldo")

    for r in range(start_data_row, len(df_raw)):
        row_str = " ".join(str(x).strip().lower() for x in df_raw.iloc[r] if pd.notna(x))

        # Filtrado de filas de pie de página / resúmenes
        if "totales de banco" in row_str:
            continue

        if "saldo posterior" in row_str or "saldo final" in row_str:
            if col_sld is not None and pd.notna(df_raw.iloc[r, col_sld]):
                saldo_final_registrado = _parsear_decimal_argentino(df_raw.iloc[r, col_sld])
            break

        if any(w in ["total", "total:"] for w in row_str.split()):
            # Fila de TOTAL en formato MovsCarteras: buscar celda numérica con el saldo final
            for c in range(len(df_raw.columns)):
                cell_v = df_raw.iloc[r, c]
                if isinstance(cell_v, (int, float)) or (isinstance(cell_v, str) and re.search(r"\d", cell_v)):
                    d_cand = _parsear_decimal_argentino(cell_v)
                    if d_cand != Decimal("0.00"):
                        saldo_final_registrado = d_cand
            break

        # Validación de fecha
        fecha_val = df_raw.iloc[r, col_fecha] if col_fecha is not None else None
        fecha_parsed = _parsear_fecha(fecha_val)
        if fecha_parsed is None:
            continue

        # Importes
        ent_val = df_raw.iloc[r, col_ent] if col_ent is not None else None
        sal_val = df_raw.iloc[r, col_sal] if col_sal is not None else None
        entrada_dec = _parsear_decimal_argentino(ent_val)
        salida_dec = _parsear_decimal_argentino(sal_val)

        if entrada_dec == Decimal("0.00") and salida_dec == Decimal("0.00"):
            continue

        if entrada_dec > Decimal("0.00"):
            importe = entrada_dec
        elif salida_dec > Decimal("0.00"):
            importe = -salida_dec
        else:
            importe = Decimal("0.00")

        saldo_acumulado += importe

        # Saldo por fila: si la columna existe en el archivo la respetamos; si no, calculamos el acumulado
        if col_sld is not None and pd.notna(df_raw.iloc[r, col_sld]):
            saldo_fila = _parsear_decimal_argentino(df_raw.iloc[r, col_sld])
        else:
            saldo_fila = saldo_acumulado

        titular_val = df_raw.iloc[r, col_tit] if col_tit is not None else ""
        titular_str = str(titular_val).strip() if pd.notna(titular_val) else ""

        comp_val = df_raw.iloc[r, col_comp] if col_comp is not None else ""
        comp_str = str(comp_val).strip().upper() if pd.notna(comp_val) else ""

        num_val = df_raw.iloc[r, col_num] if col_num is not None else None
        num_clean = _limpiar_numero(num_val)

        clase, categoria, tipo_comp = clasificar_movimiento_erp(titular_str, comp_str, banco)
        concepto_estandar = resolver_concepto_estandar_erp(tipo_comp, titular_str, clase)

        idx_origen = f"ERP_{r:04d}"

        movimientos.append({
            "id_origen": idx_origen,
            "fecha": fecha_parsed,
            "comprobante": tipo_comp,
            "numero": num_clean,
            "descripcion": titular_str,
            "importe": importe,
            "clase": clase,
            "categoria": categoria,
            "concepto_estandar": concepto_estandar,
            "saldo": saldo_fila,
            "origen": erp_nom,
        })

    if saldo_final_registrado is None and movimientos:
        saldo_final_registrado = movimientos[-1]["saldo"]

    df = pd.DataFrame(movimientos)

    tot_entradas = sum((m["importe"] for m in movimientos if m["importe"] > Decimal("0.00")), Decimal("0.00"))
    tot_salidas = sum((-m["importe"] for m in movimientos if m["importe"] < Decimal("0.00")), Decimal("0.00"))
    neto_erp = tot_entradas - tot_salidas
    saldo_calculado = saldo_inicial + neto_erp

    totales_clase = defaultdict(Decimal)
    totales_categoria = defaultdict(Decimal)
    for m in movimientos:
        totales_clase[m["clase"]] += m["importe"]
        totales_categoria[m["categoria"]] += m["importe"]

    periodo_det = extraer_periodo_de_nombre(path.name)
    if not periodo_det and not df.empty and df["fecha"].iloc[0]:
        primera_fecha = df["fecha"].iloc[0]
        periodo_det = f"{primera_fecha.year}-{primera_fecha.month:02d}"

    return {
        "df": df,
        "saldo_inicial": saldo_inicial,
        "saldo_final_registrado": saldo_final_registrado,
        "saldo_final_calculado": saldo_calculado,
        "total_entradas": tot_entradas,
        "total_salidas": tot_salidas,
        "neto_periodo": neto_erp,
        "totales_por_clase": dict(totales_clase),
        "totales_por_categoria": dict(totales_categoria),
        "cantidad_movimientos": len(movimientos),
        "periodo": periodo_det or "2026-08",
        "banco": banco,
        "erp_nombre": erp_nom,
    }


def _ejecutar_prueba(test_path: Path, banco: str) -> None:
    """Helper para emitir resultados de prueba por consola."""
    print("\n========================================================")
    print(f"Probando conciliacion_bancaria.in_erp sobre: {test_path.name} (Banco: {banco})")
    print("========================================================")
    res = parsear_erp(test_path, banco=banco)
    print(f"Período detectado:           {res['periodo']}")
    print(f"Total movimientos parseados: {res['cantidad_movimientos']}")
    print(f"Saldo Inicial:               {res['saldo_inicial']:>16,.2f}")
    print(f"Total Entradas (+):          {res['total_entradas']:>16,.2f}")
    print(f"Total Salidas (-):           {res['total_salidas']:>16,.2f}")
    print(f"Neto Período:                {res['neto_periodo']:>16,.2f}")
    print(f"Saldo Calculado:             {res['saldo_final_calculado']:>16,.2f}")
    print(f"Saldo Registrado:            {res['saldo_final_registrado']:>16,.2f}")
    desvio = res["saldo_final_calculado"] - (res["saldo_final_registrado"] or Decimal("0.00"))
    print(f"Diferencia Cuadre:           {desvio:>16,.2f}")
    print("\n--- RESUMEN POR CLASE ---")
    for k, v in sorted(res["totales_por_clase"].items()):
        print(f"  {k:20s}: {v:>16,.2f}")
    print("\n--- RESUMEN POR CATEGORIA ---")
    for k, v in sorted(res["totales_por_categoria"].items()):
        print(f"  {k:20s}: {v:>16,.2f}")
    print("\nPrimeros 5 registros:")
    columnas_vista = [
        c for c in ["id_origen", "fecha", "comprobante", "numero", "descripcion", "importe", "clase", "concepto_estandar"]
        if c in res["df"].columns
    ]
    print(res["df"][columnas_vista].head())


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.paths import get_path

    parser = argparse.ArgumentParser(description="Parser de extracto bancario del ERP")
    parser.add_argument("--path", type=str, default=None, help="Ruta al archivo Excel/ODS del ERP")
    parser.add_argument("--banco", type=str, default="Galicia", help="Nombre del banco asociado")
    args = parser.parse_args()

    if args.path:
        _ejecutar_prueba(Path(args.path), banco=args.banco)
    else:
        def_dir = get_path("conciliacion_bancaria", "1_Entrada/galicia")
        print(f"Especifique --path <archivo> (carpeta por defecto: {def_dir})")
