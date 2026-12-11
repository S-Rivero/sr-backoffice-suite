import os
import sys
import re
import glob
from datetime import datetime, date

import pandas as pd
import pypdf

from sr_backoffice.core.config_negocio import get_tiendas
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

COLUMNAS_FACTURAS_A = ["Cliente", "Fecha", "Monto", "NroFactura", "Tienda", "CodigoCliente", "OR"]


def _resolver_codigos_tiendas_fa() -> tuple[str, str, str, dict[int, str]]:
    tiendas = get_tiendas(solo_habilitadas=True)
    cod_ml = "ML"
    cod_tn = "TN"
    cod_woo = "WC"
    vendedor_a_tienda: dict[int, str] = {}

    for t in tiendas:
        cod = str(t.get("codigo", "")).strip().upper()
        plat = str(t.get("plataforma", "")).strip().lower()
        if not cod:
            continue
        if plat == "mercadolibre":
            cod_ml = cod
        elif plat == "tiendanube":
            cod_tn = cod
        elif plat == "woocommerce":
            cod_woo = cod
        mp_cfg = t.get("mp") or {}
        an_cfg = t.get("analytics") or {}
        for v in list(mp_cfg.get("vendedores_erp") or []) + list(an_cfg.get("vendedores") or []):
            try:
                vendedor_a_tienda[int(v)] = cod
            except (TypeError, ValueError):
                pass

    return cod_ml, cod_tn, cod_woo, vendedor_a_tienda


def determinar_tienda_por_or(text: str) -> tuple:
    """
    Determina la tienda configurada a partir del número de orden OR y reglas fallback.
    Retorna `(tienda, or_str)`.
    """
    cod_ml, cod_tn, cod_woo, vendedor_a_tienda = _resolver_codigos_tiendas_fa()

    match_or = re.search(r"OR:\s*(\d+)", text)
    or_str = match_or.group(1) if match_or else ""

    if or_str:
        if len(or_str) >= 10 or or_str.startswith("200"):
            return cod_ml, or_str
        try:
            val_num = int(or_str)
            if val_num >= 5555:
                return cod_woo, or_str
            return cod_tn, or_str
        except ValueError:
            pass

    if "REMML" in text:
        return cod_ml, or_str

    for cod_vend, cod_tienda in vendedor_a_tienda.items():
        if f"V:{cod_vend}" in text:
            return cod_tienda, or_str

    if "V:7000" in text:
        return cod_ml, or_str
    if "V:7003" in text:
        return cod_woo, or_str
    if "V:7001" in text:
        return cod_tn, or_str

    return cod_tn, or_str


def ejecutar_extraccion_facturas_a(mes, anio):
    """
    Extrae datos de las Facturas A en PDF para tiendas configuradas
    y genera `{anio}_{mes} - Pendientes FacturasA.xlsx` en `comprobantes_pendientes`.
    """
    folder_pdfs = obtener_ruta("facturas_a_tiendas")
    folder_dest = obtener_ruta("comprobantes_pendientes")
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    file_salida = os.path.join(folder_dest, f"{anio_str}_{mes_str} - Pendientes FacturasA.xlsx")

    if not folder_pdfs or not os.path.exists(folder_pdfs):
        return

    if not os.path.exists(folder_dest):
        os.makedirs(folder_dest, exist_ok=True)

    try:
        cutoff_date = date(int(anio), int(mes), 1)
    except Exception as e:
        print(f"  [ERROR] Mes o Año inválido: {e}")
        return

    files = sorted(glob.glob(os.path.join(folder_pdfs, "*.pdf")))
    resultados = []

    for f in files:
        try:
            reader = pypdf.PdfReader(f)
            if not reader.pages:
                continue
            text = reader.pages[0].extract_text() or ""

            # 1. Extraer Fecha
            match_fecha = re.search(r"Fecha:\s*(\d{2}/\d{2}/\d{4})", text)
            if not match_fecha:
                print(f"  [AVISO] No se encontró fecha en {os.path.basename(f)}")
                continue

            fecha_str = match_fecha.group(1)
            fecha_dt = datetime.strptime(fecha_str, "%d/%m/%Y").date()

            if fecha_dt < cutoff_date:
                continue

            # 2. Extraer Número de Factura
            match_factura = re.search(r"N[.°\s]*(\d{5}-\d{8})", text)
            factura_num = match_factura.group(1) if match_factura else None
            if not factura_num:
                print(f"  [AVISO] No se encontró número de factura en {os.path.basename(f)}")
                continue

            match_clean = re.search(r"-(\d+)$", factura_num)
            clean_num = str(int(match_clean.group(1))) if match_clean else factura_num

            tipo = "FACPA"
            text_upper = text.upper()
            if "NOTA DE CRÉDITO" in text_upper or "NOTA DE CREDITO" in text_upper or "NC" in text_upper:
                if "CÓD. N°: 03" in text_upper or "CÓD. N°: 203" in text_upper:
                    tipo = "NCEPA"
            nro_completo = f"{tipo} - {clean_num}"

            # 3. Extraer Código de Cliente
            match_code = re.search(r"\((\d+[A-Z]+)", text)
            codigo_cliente = match_code.group(1) if match_code else "Desconocido"

            # 4. Extraer Monto Total
            match_total = re.search(r"\$\s*([\d\.]+,\d{2})\s*TOTAL", text)
            if not match_total:
                match_total = re.search(r"TOTAL\s*\$\s*([\d\.]+,\d{2})", text, re.IGNORECASE)
            total = float(match_total.group(1).replace(".", "").replace(",", ".")) if match_total else 0.0

            # 5. Determinar Tienda y OR
            tienda, or_str = determinar_tienda_por_or(text)

            resultados.append(
                {
                    "Cliente": codigo_cliente,
                    "Fecha": fecha_dt,
                    "Monto": total,
                    "NroFactura": nro_completo,
                    "Tienda": tienda,
                    "CodigoCliente": codigo_cliente,
                    "OR": or_str,
                }
            )

        except Exception as e:
            print(f"  [AVISO] Error al leer {os.path.basename(f)}: {e}")

    if resultados:
        df = pd.DataFrame(resultados)[COLUMNAS_FACTURAS_A]
        df.to_excel(file_salida, index=False)
        print(
            f"    -> Escaneados {len(files)} PDFs Facturas A ({len(df)} facturas procesadas para {mes_str}/{anio_str})"
        )
    else:
        df_empty = pd.DataFrame(columns=COLUMNAS_FACTURAS_A)
        df_empty.to_excel(file_salida, index=False)
        print(
            f"    -> Escaneados {len(files)} PDFs Facturas A (0 facturas para el período {mes_str}/{anio_str})"
        )


extraer_facturas_a = ejecutar_extraccion_facturas_a

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        ejecutar_extraccion_facturas_a(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python in_pdf_facturasa.py <MM> <AAAA>")
