"""
Parser oficial para extractos del Banco Galicia (formato .csv).
Módulo: conciliacion_bancaria/in_banco_galicia.py
Responsabilidad: Extraer movimientos del Banco Galicia, clasificando en
Operativo vs Fiscal/Bancario (con subcategorías impositivas) y normalizando
al esquema canónico Decimal con tolerancia cero a errores de redondeo.
"""

import sys
import re
import csv
from pathlib import Path
from datetime import datetime, date
from decimal import Decimal
from typing import Optional, Dict, Any, List, Tuple
from collections import defaultdict
import pandas as pd

from sr_backoffice.conciliacion_bancaria.tool_buscador import extraer_periodo_de_nombre
from sr_backoffice.conciliacion_bancaria.cfg_mapeador import resolver_concepto_estandar_banco


def _parsear_decimal(val: Any) -> Decimal:
    """Convierte números con coma decimal ('41558686,18' o '5600,00') a Decimal exacto."""
    if val is None:
        return Decimal("0")
    if isinstance(val, (int, float)):
        return Decimal(str(val))
    if isinstance(val, Decimal):
        return val
    s = str(val).strip().replace(".", "").replace(",", ".")
    if not s or s == "-":
        return Decimal("0")
    try:
        return Decimal(s)
    except Exception:
        return Decimal("0")


def _parsear_fecha(val: Any) -> Optional[date]:
    """Normaliza fechas del extracto a datetime.date."""
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip().strip('"')
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def clasificar_movimiento_galicia(desc: str, concepto: str, grupo: str) -> Tuple[str, str, str]:
    """
    Clasifica un movimiento del Banco Galicia según el pipeline de 4 etapas:
    Retorna: (clase, categoria, tipo_comprobante)

    - clase: 'OPERATIVO' | 'FISCAL_BANCARIO'
    - categoria: 'IMP_LEY25413' | 'IMP_IVA' | 'IMP_IIBB' | 'IMP_SELLOS' | 'IMP_OTROS' | 'COMISION' | 'INTERES' | 'OPERATIVO'
    - tipo_comprobante: 'IMPUESTO' | 'COMISION' | 'INTERES' | 'ECHEQ' | 'TRF' | 'COMEXT' | 'PAGO_SERV' | 'INVERSION' | 'PRESTAMO' | 'MOV_BANC'
    """
    grupo_norm = (grupo or "").upper()
    conc_norm = (concepto or "").upper()
    desc_norm = (desc or "").upper()
    texto = f"{desc_norm} {conc_norm} {grupo_norm}"

    # 1. Impuestos debitados/acreditados por el banco
    if "000901 - IMPUESTOS" in grupo_norm or any(k in conc_norm for k in [
        "IMP.", "IMPUESTO", "PERCEP.", "SELLOS", "LEY 25413", "ING. BRUTOS", "ING.BRUTOS"
    ]):
        clase = "FISCAL_BANCARIO"
        tipo_comp = "IMPUESTO"
        if "25413" in texto:
            categoria = "IMP_LEY25413"
        elif "IVA" in texto:
            categoria = "IMP_IVA"
        elif any(k in texto for k in ["BRUTOS", "IIBB", "SIRCREB"]):
            categoria = "IMP_IIBB"
        elif "SELLOS" in texto:
            categoria = "IMP_SELLOS"
        else:
            categoria = "IMP_OTROS"
        return clase, categoria, tipo_comp

    # 2. Comisiones bancarias
    if "000808 - COMISIONES" in grupo_norm or "COMISION" in conc_norm or "COM." in conc_norm:
        return "FISCAL_BANCARIO", "COMISION", "COMISION"

    # 3. Intereses bancarios (saldo deudor, etc.)
    if "000814 - INTERESES" in grupo_norm or "INTERES" in conc_norm or "INTERESES" in conc_norm:
        return "FISCAL_BANCARIO", "INTERES", "INTERES"

    # 4. Operativos (cobranzas, transferencias, cheques, pagos, inversiones, préstamos)
    clase = "OPERATIVO"
    categoria = "OPERATIVO"
    if "ECHEQ" in texto or "CHEQUE" in texto:
        tipo_comp = "ECHEQ"
    elif "TRANSFERENCIA" in texto or "TRF" in texto or "CASH CONCENTRATING" in texto:
        tipo_comp = "TRF"
    elif "COMEXT" in texto:
        tipo_comp = "COMEXT"
    elif "PAGO DE SERVICIOS" in texto or "AFIP" in texto:
        tipo_comp = "PAGO_SERV"
    elif "PRESTAMO" in texto or "PRÉSTAMO" in texto:
        tipo_comp = "PRESTAMO"
    elif any(k in texto for k in ["VALORES", "FONDO", "PLAZO FIJO"]):
        tipo_comp = "INVERSION"
    else:
        tipo_comp = "MOV_BANC"

    return clase, categoria, tipo_comp


def _extraer_numero_comprobante(nro_comp_raw: str, desc: str, leyendas: str) -> str:
    """Extrae y normaliza el número de comprobante/cheque."""
    raw = (nro_comp_raw or "").strip()
    if raw and raw != "0":
        clean = raw.lstrip("0")
        return clean if clean else "0"

    # Buscar en la descripción o leyendas patrones numéricos como 'Nro. 309' o 'N op.: O573820-1'
    m_num = re.search(r'(?:nro\.?|cheque\s*nro\.?|n\s*op\.?:?)\s*([A-Za-z0-9\-]+)', f"{desc} {leyendas}", re.IGNORECASE)
    if m_num:
        val = m_num.group(1).strip()
        if val.isdigit() or ("-" in val and any(c.isdigit() for c in val)) or (any(c.isdigit() for c in val) and len(val) >= 3):
            clean = val.lstrip("0")
            return clean if clean else val

    return ""


def parsear_banco_galicia(ruta_archivo: Path | str, periodo: Optional[str] = None) -> Dict[str, Any]:
    """
    Lee y parsea un archivo CSV oficial de Banco Galicia.
    Aplica segregación estricta en Operativos vs Fiscal/Bancario.

    Args:
        ruta_archivo: Ruta al archivo .csv de Galicia.
        periodo: Período objetivo opcional ('YYYY-MM') para compatibilidad de firma.

    Returns:
        Diccionario con estructura canónica, totales y saldos.
    """
    path = Path(ruta_archivo)
    if not path.exists():
        raise FileNotFoundError(f"[ERROR] No existe el archivo de Banco Galicia en: {path}")

    # Detectar encoding (latin-1 o utf-8-sig)
    encoding = "latin-1"
    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            f.read(1024)
        encoding = "utf-8-sig"
    except UnicodeDecodeError:
        encoding = "latin-1"

    movimientos: List[Dict[str, Any]] = []

    with open(path, "r", encoding=encoding, errors="replace") as f:
        reader = csv.reader(f, delimiter=";")
        try:
            header = next(reader)
        except StopIteration:
            raise ValueError(f"[ERROR] El archivo {path.name} está vacío.")

        col_indices = {}
        for idx, col in enumerate(header):
            col_clean = col.strip().strip('"').strip("\ufeff").lower()
            col_indices[col_clean] = idx

        idx_fecha = col_indices.get("fecha", 0)
        idx_desc = col_indices.get("descripción", col_indices.get("descripcion", 1))
        idx_deb = col_indices.get("débitos", col_indices.get("debitos", 3))
        idx_cred = col_indices.get("créditos", col_indices.get("creditos", 4))
        idx_grupo = col_indices.get("grupo de conceptos", 5)
        idx_conc = col_indices.get("concepto", 6)
        idx_nro_comp = col_indices.get("número de comprobante", col_indices.get("numero de comprobante", 9))
        idx_ley1 = col_indices.get("leyendas adicionales1", 10)
        idx_ley2 = col_indices.get("leyendas adicionales2", 11)
        idx_ley3 = col_indices.get("leyendas adicionales3", 12)
        idx_ley4 = col_indices.get("leyendas adicionales4", 13)
        idx_saldo = col_indices.get("saldo", 15)

        fila_num = 1
        fecha_activa = None
        mov_prestamo_idx = 0
        doc_prestamo_activo = None
        monto_base_activo = Decimal("0")
        operacion_activa = None
        nombre_op_activa = None
        for row in reader:
            fila_num += 1
            if not row or not any(row):
                continue

            fecha_raw = row[idx_fecha] if idx_fecha < len(row) else ""
            fecha = _parsear_fecha(fecha_raw)
            if not fecha:
                continue

            desc_raw = (row[idx_desc] if idx_desc < len(row) else "").strip()
            deb_raw = row[idx_deb] if idx_deb < len(row) else "0"
            cred_raw = row[idx_cred] if idx_cred < len(row) else "0"
            grupo_raw = (row[idx_grupo] if idx_grupo < len(row) else "").strip()
            conc_raw = (row[idx_conc] if idx_conc < len(row) else "").strip()
            nro_comp_raw = (row[idx_nro_comp] if idx_nro_comp < len(row) else "").strip()

            leyendas = []
            for l_idx in (idx_ley1, idx_ley2, idx_ley3, idx_ley4):
                if l_idx < len(row) and row[l_idx].strip():
                    leyendas.append(row[l_idx].strip())
            leyendas_str = " - ".join(leyendas)

            deb_dec = _parsear_decimal(deb_raw)
            cred_dec = _parsear_decimal(cred_raw)

            # Regla canónica: Crédito (+), Débito (-)
            if cred_dec > Decimal("0"):
                importe = cred_dec
            elif deb_dec > Decimal("0"):
                importe = -deb_dec
            else:
                importe = Decimal("0")

            saldo_raw = row[idx_saldo] if idx_saldo < len(row) else None
            saldo_dec = _parsear_decimal(saldo_raw) if saldo_raw is not None else None

            clase, categoria, tipo_comp = clasificar_movimiento_galicia(desc_raw, conc_raw, grupo_raw)
            numero = _extraer_numero_comprobante(nro_comp_raw, desc_raw, leyendas_str)

            desc_completa = desc_raw
            if leyendas_str:
                desc_completa = f"{desc_raw} - {leyendas_str}"

            # Trazabilidad particular de Galicia: vinculación de operaciones y sus impuestos/comisiones asociados
            if fecha != fecha_activa:
                fecha_activa = fecha
                mov_prestamo_idx = 0
                doc_prestamo_activo = None
                monto_base_activo = Decimal("0")
                operacion_activa = None
                nombre_op_activa = None

            operacion_base = None
            nombre_operacion = None

            # 1. Detección de operaciones base / hechos generadores
            if "Credito Descuento Documento" in desc_completa:
                mov_prestamo_idx += 1
                doc_prestamo_activo = desc_completa.split("-")[-1].strip()
                monto_base_activo = importe
                operacion_activa = f"DOC_{doc_prestamo_activo}"
                nombre_op_activa = f"Descuento Documento N° {doc_prestamo_activo}"
                base_fmt = f"${abs(monto_base_activo):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                desc_completa = f"Credito Descuento Documento - {doc_prestamo_activo} [Mov {mov_prestamo_idx} | Base: {base_fmt}]"
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            elif "Comision Cheque Pagado Por Clearing" in desc_completa:
                per_str = leyendas_str if leyendas_str else "Julio 2026"
                operacion_activa = f"CLEARING_{per_str.replace(' ', '_')}"
                nombre_op_activa = f"Comisiones Clearing {per_str}"
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            elif "Intereses Sobre Saldos Deudores" in desc_completa:
                per_str = leyendas_str if leyendas_str else "Julio 2026"
                operacion_activa = f"INTERES_DESCUBIERTO_{per_str.replace(' ', '_')}"
                nombre_op_activa = f"Intereses sobre Saldos Deudores {per_str}"
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            elif "Com. Deposito De Cheque" in desc_completa:
                m_chq = re.search(r"Deposito De Cheque\s+(\d+)", desc_completa, re.IGNORECASE)
                nro_chq = m_chq.group(1) if m_chq else str(fila_num)
                operacion_activa = f"CHQ_DEP_{nro_chq}"
                nombre_op_activa = f"Depósito de Cheque N° {nro_chq}"
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            elif "Com. Gestion Transf.fdos" in desc_completa:
                operacion_activa = f"TRANSF_FDOS_{fila_num}"
                nombre_op_activa = "Gestión Transferencia de Fondos"
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            # 2. Vinculación de impuestos/intereses asociados a la operación activa
            elif operacion_activa and clase == "FISCAL_BANCARIO":
                es_impuesto = any(k in desc_raw for k in ["Interes Nominal", "Impuesto De Sellos", "Imp. Ing. Brutos", "Iva", "Percep. Iva"])
                es_25413_asociado = (("Ley 25413" in desc_raw and ("CLEARING" in str(operacion_activa) or "INTERES_DESCUBIERTO" in str(operacion_activa))))
                if es_impuesto or es_25413_asociado:
                    operacion_base = operacion_activa
                    nombre_operacion = nombre_op_activa
                    if doc_prestamo_activo and any(k in desc_raw for k in ["Interes Nominal", "Impuesto De Sellos", "Imp. Ing. Brutos", "Iva", "Percep. Iva"]):
                        base_fmt = f"${abs(monto_base_activo):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                        desc_completa = f"[Mov {mov_prestamo_idx} - Doc {doc_prestamo_activo} | Base: {base_fmt}] {desc_raw}"
                else:
                    operacion_activa = None
                    nombre_op_activa = None
                    doc_prestamo_activo = None
                    monto_base_activo = Decimal("0")
            else:
                operacion_activa = None
                nombre_op_activa = None
                doc_prestamo_activo = None
                monto_base_activo = Decimal("0")

            id_origen = f"BAN_{fila_num:04d}"

            concepto_estandar = resolver_concepto_estandar_banco(
                banco="galicia",
                comprobante=tipo_comp,
                descripcion=desc_completa,
                clase=clase,
                categoria=categoria
            )

            movimientos.append({
                "id_origen": id_origen,
                "concepto_estandar": concepto_estandar,
                "fecha": fecha,
                "comprobante": tipo_comp,
                "numero": numero,
                "descripcion": desc_completa,
                "importe": importe,
                "clase": clase,
                "categoria": categoria,
                "operacion_base": operacion_base,
                "nombre_operacion": nombre_operacion,
                "doc_prestamo": doc_prestamo_activo,
                "monto_base": monto_base_activo if operacion_base else None,
                "mov_idx": mov_prestamo_idx if operacion_base else None,
                "grupo_concepto": grupo_raw,
                "concepto_raw": conc_raw,
                "saldo": saldo_dec,
                "origen": "BANCO",
            })

    if not movimientos:
        raise ValueError(f"[ERROR] No se encontraron movimientos válidos en {path.name}")

    df = pd.DataFrame(movimientos)

    # Calcular saldos y totales globales
    tot_creditos = sum((m["importe"] for m in movimientos if m["importe"] > Decimal("0")), Decimal("0"))
    tot_debitos = sum((-m["importe"] for m in movimientos if m["importe"] < Decimal("0")), Decimal("0"))
    neto_banco = tot_creditos - tot_debitos

    # Desglose por clase y categorías
    totales_clase = defaultdict(Decimal)
    totales_categoria = defaultdict(Decimal)
    for m in movimientos:
        totales_clase[m["clase"]] += m["importe"]
        totales_categoria[m["categoria"]] += m["importe"]

    primer_mov = movimientos[0]
    saldo_primer_mov = primer_mov["saldo"]
    saldo_inicial = (saldo_primer_mov - primer_mov["importe"]) if saldo_primer_mov is not None else Decimal("0")

    ultimo_mov = movimientos[-1]
    saldo_final_registrado = ultimo_mov["saldo"]
    saldo_final_calculado = saldo_inicial + neto_banco

    periodo_det = extraer_periodo_de_nombre(path.name)
    if not periodo_det and not df.empty and df["fecha"].iloc[0]:
        primera_fecha = df["fecha"].iloc[0]
        periodo_det = f"{primera_fecha.year}-{primera_fecha.month:02d}"

    return {
        "df": df,
        "saldo_inicial": saldo_inicial,
        "saldo_final_registrado": saldo_final_registrado,
        "saldo_final_calculado": saldo_final_calculado,
        "total_creditos": tot_creditos,
        "total_debitos": tot_debitos,
        "neto_periodo": neto_banco,
        "totales_por_clase": dict(totales_clase),
        "totales_por_categoria": dict(totales_categoria),
        "cantidad_movimientos": len(movimientos),
        "periodo": periodo_det or "2026-08",
        "banco": "Galicia",
    }


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.paths import get_path

    parser = argparse.ArgumentParser(description="Parser de extracto oficial Banco Galicia (.csv)")
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke test sobre muestra de Agosto")
    parser.add_argument("--path", type=str, default=None, help="Ruta alternativa al archivo CSV de Galicia")
    args = parser.parse_args()

    test_path = Path(args.path) if args.path else (get_path("conciliacion_bancaria", "1_Entrada/galicia") / "2026_08-Movimientos-Galicia.csv")
    print(f"Probando conciliacion_bancaria.in_banco_galicia sobre: {test_path}")
    res = parsear_banco_galicia(test_path)
    print(f"Total movimientos parseados: {res['cantidad_movimientos']}")
    print(f"Saldo Inicial Calculado:     ${res['saldo_inicial']:>14,.2f}")
    print(f"Total Créditos (+):          ${res['total_creditos']:>14,.2f}")
    print(f"Total Débitos (-):           ${res['total_debitos']:>14,.2f}")
    print(f"Neto Banco:                  ${res['neto_periodo']:>14,.2f}")
    print(f"Saldo Final Calculado:       ${res['saldo_final_calculado']:>14,.2f}")
    print(f"Saldo Final Registrado:      ${res['saldo_final_registrado']:>14,.2f}")
    print("\n--- RESUMEN POR CLASE ---")
    for k, v in res["totales_por_clase"].items():
        print(f"{k:20s}: ${v:>14,.2f}")
    print("\n--- RESUMEN POR CATEGORIA FISCAL ---")
    for k, v in sorted(res["totales_por_categoria"].items()):
        print(f"{k:20s}: ${v:>14,.2f}")
    print("\nPrimeros 5 registros:")
    print(res["df"][["id_origen", "fecha", "comprobante", "numero", "importe", "clase", "categoria"]].head())
