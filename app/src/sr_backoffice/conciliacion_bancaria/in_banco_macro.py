"""
Adaptador oficial para extractos bancarios de Banco Macro (.xls).
Módulo: conciliacion_bancaria/in_banco_macro.py
Responsabilidad:
- Extracción de movimientos desde reportes nativos .xls (BIFF8) de Banco Macro.
- Detección dinámica de cabecera de cuenta (filas 0-6) y fila de datos (fila 7).
- Inversión de cronología (descendente -> ascendente) mediante AdaptadorBancoBase.
- Clasificación de débitos impositivos, comisiones y haberes en categorías canónicas.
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


class AdaptadorBancoMacro(AdaptadorBancoBase):
    """
    Adaptador especializado para extractos de Banco Macro (.xls).
    """
    banco_nombre: str = "Macro"
    prefijo_id: str = "MAC"
    cronologia_descendente: bool = True

    def clasificar(self, concepto_raw: str, causal: str = "") -> Tuple[str, str, str]:
        """
        Clasifica un movimiento de Banco Macro en (clase, categoria, tipo_comprobante).
        """
        c_upper = (concepto_raw or "").strip().upper()
        causal_str = str(causal).strip()

        # 1. Impuestos Ley 25413 (Causal 1684 común en Macro)
        if "25413" in c_upper or causal_str == "1684":
            return "FISCAL_BANCARIO", "IMP_LEY25413", "IMPUESTO"

        # 2. Impuestos provinciales (IIBB / SIRCREB) (Causal 1469 común en Macro)
        if any(k in c_upper for k in ["ING BRUTOS", "INGRESOS BRUTOS", "SIRCREB", "IIBB"]) or causal_str == "1469":
            return "FISCAL_BANCARIO", "IMP_IIBB", "IMPUESTO"

        # 3. Impuesto de Sellos
        if "SELLOS" in c_upper:
            return "FISCAL_BANCARIO", "IMP_SELLOS", "IMPUESTO"

        # 4. IVA
        if "IVA" in c_upper:
            return "FISCAL_BANCARIO", "IMP_IVA", "IMPUESTO"

        # 5. Comisiones bancarias / mantenimiento
        if any(k in c_upper for k in ["MANTENIMIENTO", "COMISION", "COM.", "PAQUETE"]):
            return "FISCAL_BANCARIO", "COMISION", "COMISION"

        # 6. Intereses por adelanto / descubierto (Causales 4 y 5 comunes en Macro)
        if any(k in c_upper for k in ["INTER.", "INTERES", "ADEL.CC"]) or causal_str in ("4", "5"):
            return "FISCAL_BANCARIO", "INTERES", "INTERES"

        # 7. Operaciones comerciales / de nómina
        if any(k in c_upper for k in ["REMUNERACIONES", "HABERES", "SUELDOS"]) or causal_str == "1693":
            return "OPERATIVO", "SUELDOS", "SUELDOS"

        if "TARJETA" in c_upper or "VISA" in c_upper:
            return "OPERATIVO", "PAGO_VISA", "VISA"

        if any(k in c_upper for k in ["TRANSF", "DATANET"]):
            return "OPERATIVO", "TRANSFERENCIAS", "TRF"

        if "AFIP" in c_upper or "ARCA" in c_upper:
            return "OPERATIVO", "SERVICIOS_Y_MORATORIAS", "PAGO_SERV"

        if "PRESTAMO" in c_upper:
            return "OPERATIVO", "PRESTAMO_BANCARIO", "PRESTAMO"

        return "OPERATIVO", "OPERATIVO", "MOV_BANC"

    def extraer_movimientos_crudos(
        self, df_raw: pd.DataFrame, periodo: Optional[str]
    ) -> Tuple[List[Dict[str, Any]], Optional[Decimal], Optional[Decimal]]:
        """
        Localiza la cabecera real de Macro y extrae los movimientos de datos.
        """
        # Localizar fila de encabezados buscando 'fecha' y 'concepto'
        h_idx = None
        for r in range(15):
            vals = [str(x).strip().lower() for x in df_raw.iloc[r] if pd.notna(x)]
            if "fecha" in vals and "concepto" in vals:
                h_idx = r
                break

        if h_idx is None:
            raise ValueError("[ERROR] No se pudo localizar la fila de encabezados en el archivo de Banco Macro.")

        # Identificar índices de columnas en la fila h_idx
        row_headers = [str(x).strip().lower() if pd.notna(x) else "" for x in df_raw.iloc[h_idx]]
        col_fecha = next(i for i, h in enumerate(row_headers) if "fecha" in h)
        col_ref = next(i for i, h in enumerate(row_headers) if "referencia" in h or "nro" in h)
        col_causal = next((i for i, h in enumerate(row_headers) if "causal" in h), None)
        col_conc = next(i for i, h in enumerate(row_headers) if "concepto" in h)
        col_imp = next(i for i, h in enumerate(row_headers) if "importe" in h or "monto" in h)
        col_sld = next(i for i, h in enumerate(row_headers) if "saldo" in h)

        movs: List[Dict[str, Any]] = []

        for r in range(h_idx + 1, len(df_raw)):
            row = df_raw.iloc[r]
            f_val = row[col_fecha]
            f_parsed = parsear_fecha_universal(f_val)
            if f_parsed is None:
                continue

            conc_str = str(row[col_conc]).strip() if pd.notna(row[col_conc]) else ""
            if any(kw in conc_str.lower() for kw in ["empresa:", "operador:", "fecha de descarga"]):
                continue

            causal_val = str(row[col_causal]).strip() if col_causal is not None and pd.notna(row[col_causal]) else ""
            imp_dec = parsear_decimal_universal(row[col_imp])
            sld_dec = parsear_decimal_universal(row[col_sld])
            num_clean = limpiar_numero_universal(row[col_ref])

            clase, cat, tipo_comp = self.clasificar(conc_str, causal_val)

            movs.append({
                "fecha": f_parsed,
                "comprobante": tipo_comp,
                "numero": num_clean,
                "descripcion": conc_str,
                "importe": imp_dec,
                "clase": clase,
                "categoria": cat,
                "saldo": sld_dec,
            })

        if not movs:
            raise ValueError("[ERROR] No se encontraron movimientos válidos en el extracto de Macro.")

        # Dado que Macro viene en orden descendente:
        # El saldo final del período es el saldo del registro más reciente (movs[0])
        saldo_fin = movs[0]["saldo"]
        # El saldo inicial de apertura es el saldo inmediatamente anterior al registro más antiguo (movs[-1])
        saldo_ini = movs[-1]["saldo"] - movs[-1]["importe"]

        return movs, saldo_ini, saldo_fin


def parsear_banco_macro(ruta_archivo: Path | str, periodo: Optional[str] = None) -> Dict[str, Any]:
    """
    Función de entrada estándar para procesar extractos de Banco Macro.
    """
    adaptador = AdaptadorBancoMacro()
    return adaptador.parsear(ruta_archivo, periodo=periodo)


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.paths import get_path

    parser = argparse.ArgumentParser(description="Parser oficial Banco Macro (.xls)")
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke test sobre muestra de Septiembre 2026")
    parser.add_argument("--path", type=str, default=None, help="Ruta alternativa al archivo Macro")
    parser.add_argument("--periodo", type=str, default=None, help="Período YYYY-MM")
    args = parser.parse_args()

    test_path = Path(args.path) if args.path else (get_path("conciliacion_bancaria", "1_Entrada/macro") / "2026_09-Movimientos-Macro.xls")
    print(f"Probando conciliacion_bancaria.in_banco_macro sobre: {test_path.name}")
    res = parsear_banco_macro(test_path, periodo=args.periodo or "2026-09")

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
