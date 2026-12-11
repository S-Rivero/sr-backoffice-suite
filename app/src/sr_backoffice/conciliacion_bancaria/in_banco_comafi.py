"""
Adaptador oficial para extractos bancarios de Banco Comafi (.xlsx).
Módulo: conciliacion_bancaria/in_banco_comafi.py
Responsabilidad:
- Extracción de movimientos desde reportes oficiales .xlsx de Banco Comafi.
- Inversión de cronología (descendente -> ascendente) mediante AdaptadorBancoBase.
- Delimitación estricta del período contable (corte de movimientos de mes anterior con Fecha de Carga 31/08).
- Clasificación de débitos impositivos y comisiones en categorías canónicas (IMP_LEY25413, IMP_IVA, IMP_IIBB, etc.).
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


class AdaptadorBancoComafi(AdaptadorBancoBase):
    """
    Adaptador especializado para extractos de Banco Comafi (.xlsx).
    """
    banco_nombre: str = "Comafi"
    prefijo_id: str = "COM"
    cronologia_descendente: bool = True

    def clasificar(self, desc_raw: str) -> Tuple[str, str, str]:
        """
        Clasifica un movimiento de Comafi en (clase, categoria, tipo_comprobante).
        """
        desc = (desc_raw or "").strip().upper()

        if "TARJETA DE CREDITO" in desc or "VISA" in desc:
            return "OPERATIVO", "PAGO_VISA", "VISA"

        if "IMPUESTO A LOS DEBITOS" in desc or "LEY 25413" in desc:
            return "FISCAL_BANCARIO", "IMP_LEY25413", "IMPUESTO"

        if "IIBB" in desc or "INGRESOS BRUTOS" in desc:
            return "FISCAL_BANCARIO", "IMP_IIBB", "IMPUESTO"

        if "IVA" in desc:
            return "FISCAL_BANCARIO", "IMP_IVA", "IMPUESTO"

        if "SELLOS" in desc:
            return "FISCAL_BANCARIO", "IMP_SELLOS", "IMPUESTO"

        if "COMISI" in desc or "SERVICIO CAJA" in desc or "RESUMEN DE CUENTA" in desc:
            return "FISCAL_BANCARIO", "COMISION", "COMISION"

        if "INTERES" in desc or "DESCUBIERTO" in desc or "ACUERDO" in desc:
            return "FISCAL_BANCARIO", "INTERES", "INTERES"

        return "OPERATIVO", "OPERATIVO", "MOV_BANC"

    def extraer_movimientos_crudos(
        self, df_raw: pd.DataFrame, periodo: Optional[str]
    ) -> Tuple[List[Dict[str, Any]], Optional[Decimal], Optional[Decimal]]:
        """
        Mapea las columnas de Comafi y filtra por Fecha de Carga del período objetivo.
        """
        headers = [str(x).strip().lower() for x in df_raw.iloc[0]]

        col_id = next(i for i, h in enumerate(headers) if "id" in h or "operaci" in h)
        col_fecha_carga = next(i for i, h in enumerate(headers) if "carga" in h)
        col_desc = next(i for i, h in enumerate(headers) if "descrip" in h and "ampliada" not in h)
        col_imp = next(i for i, h in enumerate(headers) if "importe" in h or "monto" in h)
        col_sld = next(i for i, h in enumerate(headers) if "saldo" in h)

        target_m = int(periodo.split("-")[1]) if periodo and "-" in periodo else None
        target_y = int(periodo.split("-")[0]) if periodo and "-" in periodo else None

        movs: List[Dict[str, Any]] = []
        saldo_ini: Optional[Decimal] = None
        saldo_fin: Optional[Decimal] = None

        for r in range(1, len(df_raw)):
            row = df_raw.iloc[r]
            f_carga = parsear_fecha_universal(row[col_fecha_carga])
            if f_carga is None:
                continue

            # Si no se pasó período, inferir del primer registro válido encontrado
            if target_m is None or target_y is None:
                target_y = f_carga.year
                target_m = f_carga.month

            # Comafi viene en orden descendente (de fin a principio de mes).
            # Si el registro pertenece al mes anterior (ej. 31/08), el primer registro que encontramos
            # tiene el saldo acumulado con el que abre el período objetivo.
            if f_carga.year < target_y or (f_carga.year == target_y and f_carga.month < target_m):
                if saldo_ini is None:
                    saldo_ini = parsear_decimal_universal(row[col_sld])
                continue

            # Registros del período objetivo
            if f_carga.year == target_y and f_carga.month == target_m:
                if saldo_fin is None:
                    # El primer registro del período en orden descendente tiene el saldo final oficial
                    saldo_fin = parsear_decimal_universal(row[col_sld])

                d_str = str(row[col_desc]).strip() if pd.notna(row[col_desc]) else ""
                clase, cat, tipo_comp = self.clasificar(d_str)

                movs.append({
                    "fecha": f_carga,
                    "comprobante": tipo_comp,
                    "numero": limpiar_numero_universal(row[col_id]),
                    "descripcion": d_str,
                    "importe": parsear_decimal_universal(row[col_imp]),
                    "clase": clase,
                    "categoria": cat,
                    "saldo": parsear_decimal_universal(row[col_sld]),
                })

        return movs, saldo_ini, saldo_fin


def parsear_banco_comafi(ruta_archivo: Path | str, periodo: Optional[str] = None) -> Dict[str, Any]:
    """
    Función de entrada estándar para procesar extractos de Banco Comafi.
    """
    adaptador = AdaptadorBancoComafi()
    return adaptador.parsear(ruta_archivo, periodo=periodo)


if __name__ == "__main__":
    import argparse
    from sr_backoffice.core.paths import get_path

    parser = argparse.ArgumentParser(description="Parser oficial Banco Comafi (.xlsx)")
    parser.add_argument("--test", action="store_true", help="Ejecuta smoke test sobre muestra de Septiembre 2026")
    parser.add_argument("--path", type=str, default=None, help="Ruta alternativa al archivo Comafi")
    parser.add_argument("--periodo", type=str, default=None, help="Período YYYY-MM")
    args = parser.parse_args()

    test_path = Path(args.path) if args.path else (get_path("conciliacion_bancaria", "1_Entrada/comafi") / "2026_09-Movimientos-Comafi.xlsx")
    print(f"Probando conciliacion_bancaria.in_banco_comafi sobre: {test_path.name}")
    res = parsear_banco_comafi(test_path, periodo=args.periodo or "2026-09")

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
