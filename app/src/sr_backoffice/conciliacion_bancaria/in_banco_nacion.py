"""
Adaptador oficial para extractos bancarios de Banco Nación (.csv).
Módulo: conciliacion_bancaria/in_banco_nacion.py
Responsabilidad:
- Extracción de movimientos desde reportes oficiales .csv de Banco Nación.
- Manejo de delimitador coma (,) y formato monetario argentino con símbolo $.
- Inversión de cronología (descendente -> ascendente) mediante AdaptadorBancoBase.
- Tratamiento de la convención de saldos de Banco Nación (saldo previo al movimiento).
- Clasificación de débitos impositivos, comisiones y transferencias en categorías canónicas.
- Normalización al esquema canónico universal compatible 1 a 1 con el ERP.
"""

import sys
from pathlib import Path
from decimal import Decimal
from typing import Optional, Dict, Any, List, Tuple
import pandas as pd

from sr_backoffice.conciliacion_bancaria.in_banco_universal import (
    AdaptadorBancoBase,
    parsear_decimal_universal,
    parsear_fecha_universal,
    limpiar_numero_universal,
)


class AdaptadorBancoNacion(AdaptadorBancoBase):
    """
    Adaptador especializado para extractos de Banco Nación (.csv).
    """
    banco_nombre: str = "Nacion"
    prefijo_id: str = "BNA"
    cronologia_descendente: bool = True

    def clasificar(self, concepto_raw: str) -> Tuple[str, str, str]:
        """
        Clasifica un movimiento de Banco Nación en (clase, categoria, tipo_comprobante).
        """
        c_upper = (concepto_raw or "").strip().upper()

        if "25413" in c_upper:
            return "FISCAL_BANCARIO", "IMP_LEY25413", "IMPUESTO"

        if any(k in c_upper for k in ["SIRCREB", "IB PERCEP", "IIBB", "ING BRUTOS"]):
            return "FISCAL_BANCARIO", "IMP_IIBB", "IMPUESTO"

        if "I.V.A." in c_upper or "IVA" in c_upper:
            return "FISCAL_BANCARIO", "IMP_IVA", "IMPUESTO"

        if "SELLOS" in c_upper:
            return "FISCAL_BANCARIO", "IMP_SELLOS", "IMPUESTO"

        if any(k in c_upper for k in ["COM ", "COMISION", "COMIS", "COM TRANSFE", "COM ECH"]):
            return "FISCAL_BANCARIO", "COMISION", "COMISION"

        if "INTERES" in c_upper:
            return "FISCAL_BANCARIO", "INTERES", "INTERES"

        if "TARJETA" in c_upper or "VISA" in c_upper:
            return "OPERATIVO", "PAGO_VISA", "VISA"

        if "PRESTAMO" in c_upper:
            return "OPERATIVO", "PRESTAMO_BANCARIO", "PRESTAMO"

        if any(k in c_upper for k in ["TRANSF", "DEBIN", "DIS TIT", "INTERBMISMO", "TR O/BCO"]):
            return "OPERATIVO", "TRANSFERENCIAS", "TRF"

        return "OPERATIVO", "OPERATIVO", "MOV_BANC"

    def extraer_movimientos_crudos(
        self, df_raw: pd.DataFrame, periodo: Optional[str]
    ) -> Tuple[List[Dict[str, Any]], Optional[Decimal], Optional[Decimal]]:
        """
        Extrae y normaliza los movimientos del CSV de Banco Nación.
        """
        col_fecha = 0
        col_comp = 1
        col_conc = 2
        col_imp = 3
        col_sld = 4

        # Comprobar si la fila 0 contiene encabezados
        start_r = 1 if "fecha" in str(df_raw.iloc[0, 0]).lower() else 0

        movs: List[Dict[str, Any]] = []
        for r in range(start_r, len(df_raw)):
            row = df_raw.iloc[r]
            f_val = row[col_fecha]
            f_parsed = parsear_fecha_universal(f_val)
            if f_parsed is None:
                continue

            conc_str = str(row[col_conc]).strip() if pd.notna(row[col_conc]) else ""
            imp_dec = parsear_decimal_universal(row[col_imp])
            comp_clean = limpiar_numero_universal(row[col_comp])

            clase, cat, tipo_comp = self.clasificar(conc_str)

            movs.append({
                "fecha": f_parsed,
                "comprobante": tipo_comp,
                "numero": comp_clean,
                "descripcion": conc_str,
                "importe": imp_dec,
                "clase": clase,
                "categoria": cat,
                "saldo": None,  # Se calcula acumulado abajo
            })

        if not movs:
            raise ValueError("[ERROR] No se encontraron movimientos válidos en el extracto de Banco Nación.")

        # En Banco Nación, la columna Saldo de la fila más antigua (última fila de df_raw)
        # representa el saldo de apertura previo al movimiento.
        saldo_ini = parsear_decimal_universal(df_raw.iloc[-1, col_sld])
        # El saldo final del período es el saldo de la fila 0 más el monto de la fila 0
        saldo_fin = parsear_decimal_universal(df_raw.iloc[start_r, col_sld]) + parsear_decimal_universal(df_raw.iloc[start_r, col_imp])

        # Asignar saldos acumulados fila a fila en sentido cronológico (de antiguo a reciente)
        curr_saldo = saldo_ini
        for m in reversed(movs):
            curr_saldo += m["importe"]
            m["saldo"] = curr_saldo

        return movs, saldo_ini, saldo_fin


def parsear_banco_nacion(ruta_archivo: Path | str, periodo: Optional[str] = None) -> Dict[str, Any]:
    """
    Función de entrada estándar para procesar extractos de Banco Nación.
    """
    adaptador = AdaptadorBancoNacion()
    return adaptador.parsear(ruta_archivo, periodo=periodo)


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.paths import get_path

    parser = argparse.ArgumentParser(description="Parser oficial Banco Nación (.csv)")
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke test sobre muestra de Septiembre 2026")
    parser.add_argument("--path", type=str, default=None, help="Ruta alternativa al archivo Nación")
    parser.add_argument("--periodo", type=str, default=None, help="Período YYYY-MM")
    args = parser.parse_args()

    test_path = Path(args.path) if args.path else (get_path("conciliacion_bancaria", "1_Entrada/nacion") / "2026_09-Movimientos-Nacion.csv")
    print(f"Probando conciliacion_bancaria.in_banco_nacion sobre: {test_path.name}")
    res = parsear_banco_nacion(test_path, periodo=args.periodo or "2026-09")

    print(f"Período procesado:           {res['periodo']}")
    print(f"Total movimientos parseados: {res['cantidad_movimientos']}")
    print(f"Saldo Inicial Apertura:      ${res['saldo_inicial']:>16,.2f}")
    print(f"Total Créditos (+):          ${res['total_creditos']:>16,.2f}")
    print(f"Total Débitos (-):           ${res['total_debitos']:>16,.2f}")
    print(f"Neto Período:                ${res['neto_periodo']:>16,.2f}")
    print(f"Saldo Final Calculado:       ${res['saldo_final_calculado']:>16,.2f}")
    print(f"Saldo Final Registrado:      ${res['saldo_final_registrado']:>16,.2f}")
    print(f"Desvío de Cuadre:            ${res['desvio_cuadre']:>16,.2f}")
    print("\n--- RESUMEN POR CLASE ---")
    for k, v in sorted(res["totales_por_clase"].items()):
        print(f"  {k:20s}: ${v:>16,.2f}")
    print("\n--- RESUMEN POR CATEGORIA ---")
    for k, v in sorted(res["totales_por_categoria"].items()):
        print(f"  {k:20s}: ${v:>16,.2f}")
    print("\nPrimeros 5 registros normalizados (orden cronológico ascendente):")
    cols = ["id_origen", "fecha", "comprobante", "numero", "descripcion", "importe", "clase", "categoria", "concepto_estandar"]
    print(res["df"][cols].head())
