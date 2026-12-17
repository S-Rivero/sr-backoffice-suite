"""
Adaptador oficial para extractos del Banco Galicia (formato .csv).
Módulo: conciliacion_bancaria/in_banco_galicia.py
Responsabilidad:
- Extraer movimientos del Banco Galicia mediante `AdaptadorBancoGalicia(AdaptadorBancoBase)`.
- Clasificar en Operativo vs Fiscal/Bancario delegando la taxonomía común a
  `clasificar_movimiento_estandar()` y preservando reglas particulares de grupo/concepto.
- Mantener la trazabilidad encadenada de operaciones/pagarés y el wrapper
  retrocompatible `parsear_banco_galicia()`.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from sr_backoffice.conciliacion_bancaria.in_banco_universal import (
    AdaptadorBancoBase,
    clasificar_movimiento_estandar,
    parsear_decimal_universal,
    parsear_fecha_universal,
)


def clasificar_movimiento_galicia(desc: str, concepto: str, grupo: str) -> Tuple[str, str, str]:
    """
    Clasifica un movimiento del Banco Galicia según el pipeline de 4 etapas:
    Retorna: (clase, categoria, tipo_comprobante)
    """
    grupo_norm = (grupo or "").upper()
    conc_norm = (concepto or "").upper()
    desc_norm = (desc or "").upper()
    texto = f"{desc_norm} {conc_norm} {grupo_norm}"

    # 1. Impuestos debitados/acreditados por el banco (códigos de grupo Galicia)
    if "000901 - IMPUESTOS" in grupo_norm or any(
        k in conc_norm
        for k in ("IMP.", "IMPUESTO", "PERCEP.", "SELLOS", "LEY 25413", "ING. BRUTOS", "ING.BRUTOS")
    ):
        clase_std, cat_std, _ = clasificar_movimiento_estandar(texto)
        if clase_std == "FISCAL_BANCARIO" and cat_std.startswith("IMP_"):
            return "FISCAL_BANCARIO", cat_std, "IMPUESTO"
        return "FISCAL_BANCARIO", "IMP_OTROS", "IMPUESTO"

    # 2. Comisiones bancarias
    if "000808 - COMISIONES" in grupo_norm or "COMISION" in conc_norm or "COM." in conc_norm:
        return "FISCAL_BANCARIO", "COMISION", "COMISION"

    # 3. Intereses bancarios (saldo deudor, etc.)
    if "000814 - INTERESES" in grupo_norm or "INTERES" in conc_norm or "INTERESES" in conc_norm:
        return "FISCAL_BANCARIO", "INTERES", "INTERES"

    # 4. Operativos (particularidades Galicia + delegación al núcleo estándar)
    if "COMEXT" in texto:
        return "OPERATIVO", "OPERATIVO", "COMEXT"
    if any(k in texto for k in ("VALORES", "FONDO", "PLAZO FIJO")):
        return "OPERATIVO", "OPERATIVO", "INVERSION"

    _, _, tipo_comp = clasificar_movimiento_estandar(texto)
    if tipo_comp not in ("ECHEQ", "TRF", "PAGO_SERV", "PRESTAMO"):
        tipo_comp = "MOV_BANC"
    return "OPERATIVO", "OPERATIVO", tipo_comp


def _extraer_numero_comprobante(nro_comp_raw: str, desc: str, leyendas: str) -> str:
    """Extrae y normaliza el número de comprobante/cheque."""
    raw = (nro_comp_raw or "").strip()
    if raw and raw != "0":
        clean = raw.lstrip("0")
        return clean if clean else "0"

    m_num = re.search(
        r"(?:nro\.?|cheque\s*nro\.?|n\s*op\.?:?)\s*([A-Za-z0-9\-]+)",
        f"{desc} {leyendas}",
        re.IGNORECASE,
    )
    if m_num:
        val = m_num.group(1).strip()
        if (
            val.isdigit()
            or ("-" in val and any(c.isdigit() for c in val))
            or (any(c.isdigit() for c in val) and len(val) >= 3)
        ):
            clean = val.lstrip("0")
            return clean if clean else val

    return ""


class AdaptadorBancoGalicia(AdaptadorBancoBase):
    """Adaptador especializado para extractos CSV de Banco Galicia."""

    slug: str = "galicia"
    banco_nombre: str = "Galicia"
    prefijo_id: str = "BAN"
    cronologia_descendente: bool = False
    extensiones_extracto: Tuple[str, ...] = (".csv",)
    soporta_auditoria_pdf: bool = False

    def extraer_movimientos_crudos(
        self, df_raw: pd.DataFrame, periodo: Optional[str]
    ) -> Tuple[List[Dict[str, Any]], Optional[Decimal], Optional[Decimal]]:
        if df_raw.empty:
            raise ValueError("[ERROR] El archivo de Banco Galicia está vacío.")

        header = [
            str(col).strip().strip('"').strip("\ufeff").lower() if pd.notna(col) else ""
            for col in df_raw.iloc[0]
        ]
        col_indices = {name: idx for idx, name in enumerate(header) if name}

        idx_fecha = col_indices.get("fecha", 0)
        idx_desc = col_indices.get("descripción", col_indices.get("descripcion", 1))
        idx_deb = col_indices.get("débitos", col_indices.get("debitos", 3))
        idx_cred = col_indices.get("créditos", col_indices.get("creditos", 4))
        idx_grupo = col_indices.get("grupo de conceptos", 5)
        idx_conc = col_indices.get("concepto", 6)
        idx_nro_comp = col_indices.get(
            "número de comprobante", col_indices.get("numero de comprobante", 9)
        )
        idx_ley1 = col_indices.get("leyendas adicionales1", 10)
        idx_ley2 = col_indices.get("leyendas adicionales2", 11)
        idx_ley3 = col_indices.get("leyendas adicionales3", 12)
        idx_ley4 = col_indices.get("leyendas adicionales4", 13)
        idx_saldo = col_indices.get("saldo", 15)

        def _celda(row_vals: List[Any], idx: int) -> str:
            if idx < len(row_vals) and pd.notna(row_vals[idx]):
                return str(row_vals[idx]).strip()
            return ""

        movimientos: List[Dict[str, Any]] = []
        fecha_activa = None
        mov_prestamo_idx = 0
        doc_prestamo_activo = None
        monto_base_activo = Decimal("0.00")
        operacion_activa = None
        nombre_op_activa = None

        for r in range(1, len(df_raw)):
            fila_num = r + 1
            row_vals = list(df_raw.iloc[r])
            if not any(pd.notna(x) and str(x).strip() != "" for x in row_vals):
                continue

            fecha = parsear_fecha_universal(_celda(row_vals, idx_fecha))
            if not fecha:
                continue

            desc_raw = _celda(row_vals, idx_desc)
            deb_dec = parsear_decimal_universal(_celda(row_vals, idx_deb))
            cred_dec = parsear_decimal_universal(_celda(row_vals, idx_cred))
            grupo_raw = _celda(row_vals, idx_grupo)
            conc_raw = _celda(row_vals, idx_conc)
            nro_comp_raw = _celda(row_vals, idx_nro_comp)

            leyendas = [
                _celda(row_vals, l_idx)
                for l_idx in (idx_ley1, idx_ley2, idx_ley3, idx_ley4)
                if _celda(row_vals, l_idx)
            ]
            leyendas_str = " - ".join(leyendas)

            # Regla canónica: Crédito (+), Débito (-)
            if cred_dec > Decimal("0.00"):
                importe = cred_dec
            elif deb_dec > Decimal("0.00"):
                importe = -deb_dec
            else:
                importe = Decimal("0.00")

            saldo_raw = _celda(row_vals, idx_saldo)
            saldo_dec = parsear_decimal_universal(saldo_raw) if saldo_raw != "" else None

            clase, categoria, tipo_comp = clasificar_movimiento_galicia(desc_raw, conc_raw, grupo_raw)
            numero = _extraer_numero_comprobante(nro_comp_raw, desc_raw, leyendas_str)

            desc_completa = f"{desc_raw} - {leyendas_str}" if leyendas_str else desc_raw

            # Trazabilidad particular de Galicia: vinculación de operaciones y sus impuestos/comisiones asociados
            if fecha != fecha_activa:
                fecha_activa = fecha
                mov_prestamo_idx = 0
                doc_prestamo_activo = None
                monto_base_activo = Decimal("0.00")
                operacion_activa = None
                nombre_op_activa = None

            operacion_base = None
            nombre_operacion = None

            if "Credito Descuento Documento" in desc_completa:
                mov_prestamo_idx += 1
                doc_prestamo_activo = desc_completa.split("-")[-1].strip()
                monto_base_activo = importe
                operacion_activa = f"DOC_{doc_prestamo_activo}"
                nombre_op_activa = f"Descuento Documento N° {doc_prestamo_activo}"
                base_fmt = (
                    f"${abs(monto_base_activo):,.2f}"
                    .replace(",", "X")
                    .replace(".", ",")
                    .replace("X", ".")
                )
                desc_completa = (
                    f"Credito Descuento Documento - {doc_prestamo_activo} "
                    f"[Mov {mov_prestamo_idx} | Base: {base_fmt}]"
                )
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            elif "Comision Cheque Pagado Por Clearing" in desc_completa:
                per_str = leyendas_str if leyendas_str else "Periodo"
                operacion_activa = f"CLEARING_{per_str.replace(' ', '_')}"
                nombre_op_activa = f"Comisiones Clearing {per_str}"
                operacion_base = operacion_activa
                nombre_operacion = nombre_op_activa

            elif "Intereses Sobre Saldos Deudores" in desc_completa:
                per_str = leyendas_str if leyendas_str else "Periodo"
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

            elif operacion_activa and clase == "FISCAL_BANCARIO":
                es_impuesto = any(
                    k in desc_raw
                    for k in ("Interes Nominal", "Impuesto De Sellos", "Imp. Ing. Brutos", "Iva", "Percep. Iva")
                )
                es_25413_asociado = "Ley 25413" in desc_raw and (
                    "CLEARING" in str(operacion_activa)
                    or "INTERES_DESCUBIERTO" in str(operacion_activa)
                )
                if es_impuesto or es_25413_asociado:
                    operacion_base = operacion_activa
                    nombre_operacion = nombre_op_activa
                    if doc_prestamo_activo and es_impuesto:
                        base_fmt = (
                            f"${abs(monto_base_activo):,.2f}"
                            .replace(",", "X")
                            .replace(".", ",")
                            .replace("X", ".")
                        )
                        desc_completa = (
                            f"[Mov {mov_prestamo_idx} - Doc {doc_prestamo_activo} | Base: {base_fmt}] {desc_raw}"
                        )
                else:
                    operacion_activa = None
                    nombre_op_activa = None
                    doc_prestamo_activo = None
                    monto_base_activo = Decimal("0.00")
            else:
                operacion_activa = None
                nombre_op_activa = None
                doc_prestamo_activo = None
                monto_base_activo = Decimal("0.00")

            movimientos.append(
                {
                    "id_origen": f"BAN_{fila_num:04d}",
                    "fecha": fecha,
                    "comprobante": tipo_comp,
                    "numero": numero,
                    "descripcion": desc_completa,
                    "importe": importe,
                    "clase": clase,
                    "categoria": categoria,
                    "saldo": saldo_dec,
                    "operacion_base": operacion_base,
                    "nombre_operacion": nombre_operacion,
                    "doc_prestamo": doc_prestamo_activo,
                    "monto_base": monto_base_activo if operacion_base else None,
                    "mov_idx": mov_prestamo_idx if operacion_base else None,
                    "grupo_concepto": grupo_raw,
                    "concepto_raw": conc_raw,
                }
            )

        if not movimientos:
            raise ValueError("[ERROR] No se encontraron movimientos válidos en el extracto de Galicia.")

        return movimientos, None, None


def parsear_banco_galicia(ruta_archivo: Path | str, periodo: Optional[str] = None) -> Dict[str, Any]:
    """Wrapper retrocompatible para procesar extractos CSV de Banco Galicia."""
    adaptador = AdaptadorBancoGalicia()
    return adaptador.parsear(ruta_archivo, periodo=periodo)


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.paths import get_path

    parser = argparse.ArgumentParser(description="Parser de extracto oficial Banco Galicia (.csv)")
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke test sobre muestra local")
    parser.add_argument("--path", type=str, default=None, help="Ruta alternativa al archivo CSV de Galicia")
    args = parser.parse_args()

    test_path = (
        Path(args.path)
        if args.path
        else (get_path("conciliacion_bancaria", "1_Entrada/galicia") / "2026_08-Movimientos-Galicia.csv")
    )
    print(f"Probando conciliacion_bancaria.in_banco_galicia sobre: {test_path}")
    res = parsear_banco_galicia(test_path)
    print(f"Total movimientos parseados: {res['cantidad_movimientos']}")
    print(f"Saldo Inicial Calculado:     ${res['saldo_inicial']:>14,.2f}")
    print(f"Saldo Final Registrado:      ${res['saldo_final_registrado']:>14,.2f}")
    print(f"Desvío de Cuadre:            ${res['desvio_cuadre']:>14,.2f}")
