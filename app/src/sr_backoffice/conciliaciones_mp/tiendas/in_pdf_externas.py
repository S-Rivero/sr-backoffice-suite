import os
import sys
import re
import glob
from datetime import datetime, date

import pandas as pd
import pypdf

from sr_backoffice.core.config_negocio import get_tiendas
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta


def _obtener_tienda_externa() -> dict | None:
    """Devuelve la primera tienda habilitada con `plataforma == 'custom_pdf'` (si existe)."""
    for tienda in get_tiendas(solo_habilitadas=True):
        if str(tienda.get("plataforma", "")).strip().lower() == "custom_pdf":
            return tienda
    return None


def ejecutar_extraccion_externas(mes, anio):
    """
    Extrae comprobantes desde PDFs de facturas externas (`1_Entrada/facturas_externas/`)
    cuando existe una tienda `custom_pdf` habilitada o PDFs en dicha carpeta.
    Si no aplica, opera como no-op limpio sin errores.
    """
    tienda_ext = _obtener_tienda_externa()
    folder_pdfs = obtener_ruta("facturas_externas")
    folder_dest = obtener_ruta("comprobantes_pendientes")
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    file_salida = os.path.join(folder_dest, f"{anio_str}_{mes_str} - Pendientes Externas.xlsx")

    files = sorted(glob.glob(os.path.join(folder_pdfs, "*.pdf"))) if os.path.exists(folder_pdfs) else []
    if tienda_ext is None and not files:
        return

    if not os.path.exists(folder_pdfs):
        print(f"  [AVISO] La carpeta origen de facturas externas '{folder_pdfs}' no existe.")
        return

    if not os.path.exists(folder_dest):
        os.makedirs(folder_dest, exist_ok=True)

    try:
        cutoff_date = date(int(anio), int(mes), 1)
    except Exception as e:
        print(f"  [ERROR] Mes o Año inválido: {e}")
        return

    codigo_ext = str(tienda_ext.get("codigo", "EXT")).strip().upper() if tienda_ext else "EXT"
    nombre_ext = str(tienda_ext.get("nombre", "Externas")).strip() if tienda_ext else "Externas"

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
            match_factura = re.search(r"N.\s*(\d{5}-\d{8})", text)
            if not match_factura:
                match_factura = re.search(r"N°\s*(\d{5}-\d{8})", text)

            factura_num = match_factura.group(1) if match_factura else None
            if not factura_num:
                print(f"  [AVISO] No se encontró número de factura en {os.path.basename(f)}")
                continue

            match_clean = re.search(r"-(\d+)$", factura_num)
            clean_num = str(int(match_clean.group(1))) if match_clean else factura_num

            # 3. Determinar Tipo (FACPA o FEB)
            tipo = "FACPA"
            text_upper = text.upper()
            if (
                "CONSUMIDOR FINAL" in text_upper
                or "EXENTO" in text_upper
                or "CÓD. N°: 06" in text_upper
                or "CÓD. N°: 206" in text_upper
            ):
                tipo = "FEB"

            nro_completo = f"{tipo} - {clean_num}"

            # 4. Extraer Código de Cliente
            match_code = re.search(r"\((\d+[A-Z]+)", text)
            codigo_cliente = match_code.group(1) if match_code else "Desconocido"

            # 5. Extraer Monto Total
            match_total = re.search(r"\$\s*([\d\.]+,\d{2})\s*TOTAL", text)
            if not match_total:
                match_total = re.search(r"TOTAL\s*\$\s*([\d\.]+,\d{2})", text, re.IGNORECASE)

            total = float(match_total.group(1).replace(".", "").replace(",", ".")) if match_total else 0.0

            resultados.append(
                {
                    "Cliente": codigo_ext,
                    "Fecha": fecha_dt,
                    "Monto": total,
                    "NroFactura": nro_completo,
                    "CodigoCliente": codigo_cliente,
                }
            )
        except Exception:
            pass

    if resultados:
        df = pd.DataFrame(resultados)[["Cliente", "Fecha", "Monto", "NroFactura", "CodigoCliente"]]
        df.to_excel(file_salida, index=False)
        print(f"    -> Escaneados {len(files)} PDFs {nombre_ext} ({len(df)} facturas procesadas)")
    elif tienda_ext is not None:
        df_empty = pd.DataFrame(columns=["Cliente", "Fecha", "Monto", "NroFactura", "CodigoCliente"])
        df_empty.to_excel(file_salida, index=False)
        print(f"    -> Escaneados {len(files)} PDFs {nombre_ext} (0 facturas para el período)")


extraer_facturas_externas = ejecutar_extraccion_externas

if __name__ == "__main__":
    if len(sys.argv) == 3:
        ejecutar_extraccion_externas(sys.argv[1], sys.argv[2])
    else:
        print("Uso: python in_pdf_externas.py <MM> <AAAA>")
