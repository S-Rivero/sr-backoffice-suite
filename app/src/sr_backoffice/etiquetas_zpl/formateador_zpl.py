# -*- coding: utf-8 -*-
"""
SR BackOffice Suite — Conversor de Etiquetas ZPL (etiquetas_zpl/formateador_zpl.py)
=====================================================================================
Convierte etiquetas ZPL de Mercado Libre Full (2 columnas) a formato térmico de
3 columnas (29mm x 20mm @ 203 DPI), resolviendo rutas dinámicamente vía `core.paths`.
"""

from __future__ import annotations

import argparse
import os
import re
import ssl
import sys
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

from sr_backoffice.core.paths import get_path


def extraer_fecha_nombre(filename: Union[str, Path]) -> str:
    """
    Intenta extraer la fecha del nombre del archivo y la retorna formateada como AAAA_MM_DD.
    Si no la encuentra, retorna la fecha actual formateada como AAAA_MM_DD.
    """
    name = Path(filename).stem
    # Buscar patrón de fecha DD_MM_AAAA o DD-MM-AAAA
    m = re.search(r"(\d{2})[-_](\d{2})[-_](\d{4})", name)
    if m:
        dia, mes, anio = m.groups()
        return f"{anio}_{mes}_{dia}"

    # Buscar patrón de fecha AAAA_MM_DD o AAAA-MM-DD
    m2 = re.search(r"(\d{4})[-_](\d{2})[-_](\d{2})", name)
    if m2:
        anio, mes, dia = m2.groups()
        return f"{anio}_{mes}_{dia}"

    # Fallback fecha actual
    return datetime.now().strftime("%Y_%m_%d")


def parse_ml_zpl(file_path_or_content: Union[str, Path]) -> List[Dict[str, str]]:
    """
    Parsea un archivo ZPL o cadena de texto de Mercado Libre Full (2 columnas)
    y extrae información estructurada de cada etiqueta (código, título, código universal).
    """
    ruta_str = str(file_path_or_content)
    if os.path.exists(ruta_str):
        with open(ruta_str, "r", encoding="utf-8") as f:
            content = f.read()
    else:
        content = ruta_str

    blocks = re.findall(r"\^XA(.*?)\^XZ", content, re.DOTALL)
    labels: List[Dict[str, str]] = []

    for b in blocks:
        fo_matches = re.findall(r"\^FO(\d+),(\d+)(.*?)\^FS", b, re.DOTALL)

        col1_cmds = []
        col2_cmds = []
        for x, y, body in fo_matches:
            if int(x) < 200:
                col1_cmds.append((int(x), int(y), body))
            else:
                col2_cmds.append((int(x), int(y), body))

        for col_cmds in [col1_cmds, col2_cmds]:
            if not col_cmds:
                continue
            code = ""
            title = ""
            univ_code = ""
            for x, y, body in col_cmds:
                # Código de barras
                bc_m = re.search(r"\^BC[^\^]*\^FD([^\^]+)", body) or re.search(
                    r"\^B3[^\^]*\^FD([^\^]+)", body
                )
                if bc_m:
                    code = bc_m.group(1).strip()
                # Título
                if "^FB" in body:
                    fd_m = re.search(r"\^FD([^\^]*)", body)
                    if fd_m and fd_m.group(1).strip():
                        title = fd_m.group(1).strip()
                # Código Universal
                if "Universal Code" in body or (
                    "^FD" in body and not bc_m and "^FB" not in body
                ):
                    fd_m = re.search(r"\^FD([^\^]*)", body)
                    if fd_m:
                        val = fd_m.group(1).strip()
                        if val and val != code:
                            univ_code = val
            if code or title:
                labels.append(
                    {
                        "code": code,
                        "title": title,
                        "univ_code": univ_code,
                    }
                )
    return labels


def wrap_text_zpl(text: str, max_chars: int = 19, max_lines: int = 3) -> str:
    """
    Ajusta el texto cortando en espacios en hasta max_lines renglones (máx max_chars por renglón).
    Inserta saltos de línea ZPL \\& para que no se corten las palabras.
    """
    # Limpiar saltos previos si el texto ya venía con \&
    clean_text = text.replace(r"\&", " ").replace("\\&", " ").replace("&", " ")
    words = clean_text.split(" ")
    lines: List[str] = []
    current_line: List[str] = []
    current_length = 0

    for word in words:
        if not word:
            continue
        vis_len = len(re.sub(r"_[0-9A-Fa-f]{2}", "X", word))
        if current_line and (current_length + 1 + vis_len) > max_chars:
            lines.append(" ".join(current_line))
            current_line = [word]
            current_length = vis_len
        else:
            current_line.append(word)
            current_length += (1 + vis_len) if len(current_line) > 1 else vis_len

    if current_line:
        lines.append(" ".join(current_line))

    lines = lines[:max_lines]
    return "\\&".join(lines)


def generate_3col_zpl(
    labels: List[Dict[str, str]],
    dpi: int = 203,
    module_width: int = 1,
    bc_height: int = 52,
    bc_type: str = "B3",
    max_title_chars: int = 19,
    max_title_lines: int = 3,
    title_font_height: int = 14,
    title_font_width: int = 12,
    univ_font_height: int = 13,
    univ_font_width: int = 12,
) -> str:
    """
    Genera código ZPL formateado para 3 columnas de 29mm x 20mm a 203 DPI (8 dots/mm).
    """
    dots_per_mm = 8 if dpi == 203 else 12
    margin_left = 2 * dots_per_mm       # 16 dots (2mm)
    col_width = 29 * dots_per_mm        # 232 dots (29mm)
    gap_h = 3 * dots_per_mm             # 24 dots (3mm)
    label_height = 20 * dots_per_mm     # 160 dots (20mm)
    total_width = margin_left + (col_width * 3) + (gap_h * 2)  # 760 dots (95mm)

    col_offsets = [
        margin_left,                            # Col 1: 16 dots (2mm)
        margin_left + col_width + gap_h,        # Col 2: 272 dots (34mm)
        margin_left + (col_width + gap_h) * 2,  # Col 3: 528 dots (66mm)
    ]

    zpl_output: List[str] = []

    for i in range(0, len(labels), 3):
        chunk = labels[i : i + 3]

        page_zpl = [
            "^XA",
            "^CI28",
            f"^PW{total_width}",
            f"^LL{label_height}",
            "^LS0",
        ]

        for col_idx, item in enumerate(chunk):
            x_off = col_offsets[col_idx]
            code = item["code"]
            title = item["title"]
            univ_code = item["univ_code"]

            # Calcular ancho del código de barras y centrado en la columna
            if bc_type == "B3":
                bc_width = (len(code) * 16 + 55) * module_width
                bc_x = x_off + max(5, (col_width - bc_width) // 2)
                bc_cmd = f"^FO{bc_x},4^BY{module_width},3,{bc_height}^B3N,N,{bc_height},N,N^FD{code}^FS"
            else:
                bc_width = (len(code) * 11 + 35) * module_width
                bc_x = x_off + max(5, (col_width - bc_width) // 2)
                bc_cmd = f"^FO{bc_x},4^BY{module_width},3,{bc_height}^BCN,{bc_height},N,N^FD{code}^FS"

            # 1. Barcode
            page_zpl.append(bc_cmd)

            # 2. SKU descriptivo
            page_zpl.append(
                f"^FO{x_off},60^A0N,20,20^FB{col_width},1,0,C^FH^FD{code}^FS"
            )

            # 3. Título del producto (Hasta 3 líneas centradas)
            wrapped_title = wrap_text_zpl(
                title, max_chars=max_title_chars, max_lines=max_title_lines
            )
            page_zpl.append(
                f"^FO{x_off},78^A0N,{title_font_height},{title_font_width}^FB{col_width},{max_title_lines},0,C^FH^FD{wrapped_title}^FS"
            )

            # 4. Código Universal (al pie Y=128)
            if univ_code:
                page_zpl.append(
                    f"^FO{x_off},128^A0N,{univ_font_height},{univ_font_width}^FB{col_width},1,0,C^FH^FDUniversal Code: {univ_code.replace('Universal Code: ', '')}^FS"
                )

        page_zpl.append("^XZ")
        zpl_output.append("\n".join(page_zpl))

    return "\n\n".join(zpl_output)


def renderizar_etiquetas_png(zpl_content: str, dpmm: str = "8dpmm") -> Optional[bytes]:
    """
    Renderiza la primera página de etiquetas ZPL llamando a la API pública de Labelary.
    Retorna bytes de la imagen PNG, o None si no hay conexión.
    """
    url = f"https://api.labelary.com/v1/printers/{dpmm}/labels/3.74x0.79/0/"
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE

    req = urllib.request.Request(
        url,
        data=zpl_content.encode("utf-8"),
        headers={
            "Accept": "image/png",
            "Content-Type": "application/x-www-form-urlencoded",
        },
    )

    try:
        with urllib.request.urlopen(req, context=ctx, timeout=8) as response:
            return response.read()
    except Exception as e:
        print(f"[AVISO] No se pudo renderizar previsualización online: {e}")
        return None


def buscar_archivos_etiquetas_entrada(
    carpeta_entrada: Optional[Union[str, Path]] = None,
) -> List[Path]:
    """
    Retorna la lista de archivos ZPL / TXT encontrados en la carpeta de entrada del módulo `etiquetas_zpl`.
    """
    carpeta = Path(carpeta_entrada) if carpeta_entrada else get_path("etiquetas_zpl", "1_Entrada")
    if not carpeta.exists():
        return []

    archivos: List[Path] = []
    for f in carpeta.glob("*.*"):
        if f.is_file() and f.suffix.lower() in [".txt", ".zpl"]:
            archivos.append(f)

    archivos.sort(key=lambda x: x.stat().st_mtime, reverse=True)
    return archivos


def ejecutar_formateo_etiquetas(
    ruta_archivo: Optional[Union[str, Path]] = None,
    dir_salida: Optional[Union[str, Path]] = None,
) -> Optional[Dict[str, Any]]:
    """
    Orquestador principal para formatear archivos ZPL de Mercado Libre Full.
    Guarda el archivo formateado en `2_Resultados/AAAA_MM_DD - Etiquetas ML Formateadas.txt`.
    """
    print("====================================================")
    print("   FORMATEADOR DE ETIQUETAS ML FULL (3 COLUMNAS)")
    print("====================================================")

    carpeta_entrada = get_path("etiquetas_zpl", "1_Entrada")
    carpeta_salida = Path(dir_salida) if dir_salida else get_path("etiquetas_zpl", "2_Resultados")

    if not ruta_archivo:
        disponibles = buscar_archivos_etiquetas_entrada(carpeta_entrada)
        if not disponibles:
            print(
                f"[ERROR] No se encontraron archivos .txt o .zpl en:\n        {carpeta_entrada}"
            )
            return None
        ruta_archivo = disponibles[0]
        print(f"[INFO] Archivo más reciente detectado: {ruta_archivo.name}")
    else:
        ruta_archivo = Path(ruta_archivo)

    if not ruta_archivo.exists():
        print(f"[ERROR] El archivo especificado no existe: {ruta_archivo}")
        return None

    print(f"[INFO] Leyendo archivo: {ruta_archivo.name}")
    labels = parse_ml_zpl(str(ruta_archivo))
    if not labels:
        print("[ERROR] No se pudieron extraer etiquetas válidas del archivo.")
        return None

    print(f"[INFO] Total de etiquetas detectadas: {len(labels)}")
    zpl_result = generate_3col_zpl(labels)

    # Formar nombre de salida: AAAA_MM_DD - Etiquetas ML Formateadas.txt
    fecha_tag = extraer_fecha_nombre(ruta_archivo.name)
    nombre_salida = f"{fecha_tag} - Etiquetas ML Formateadas.txt"
    carpeta_salida.mkdir(parents=True, exist_ok=True)

    ruta_salida = carpeta_salida / nombre_salida
    with open(ruta_salida, "w", encoding="utf-8") as f:
        f.write(zpl_result)

    print("\n[ÉXITO] Archivo formateado a 3 columnas guardado en:")
    print(f"        {ruta_salida}")
    print("====================================================\n")
    return {
        "ruta_salida": str(ruta_salida),
        "total_etiquetas": len(labels),
        "zpl_content": zpl_result,
        "fecha_tag": fecha_tag,
    }


def _ejecutar_self_test() -> int:
    """Ejecuta una validación rápida en memoria (sin escritura en disco) para CI/pytest."""
    zpl_muestra = (
        "^XA\n"
        "^FO10,10^BCN,50,N,N^FDDEMO00001^FS\n"
        "^FO10,70^FB200,2,0,C^FDBotella Termica 500ml Acero^FS\n"
        "^FO10,120^FDUniversal Code: 7790000000011^FS\n"
        "^FO300,10^BCN,50,N,N^FDDEMO00002^FS\n"
        "^FO300,70^FB200,2,0,C^FDVaso Termico 350ml^FS\n"
        "^FO300,120^FDUniversal Code: 7790000000028^FS\n"
        "^XZ\n"
        "^XA\n"
        "^FO10,10^BCN,50,N,N^FDDEMO00003^FS\n"
        "^FO10,70^FB200,2,0,C^FDTermo Clasico 1 Litro^FS\n"
        "^FO10,120^FDUniversal Code: 7790000000035^FS\n"
        "^FO300,10^BCN,50,N,N^FDDEMO00004^FS\n"
        "^FO300,70^FB200,2,0,C^FDMate Doble Pared^FS\n"
        "^FO300,120^FDUniversal Code: 7790000000042^FS\n"
        "^XZ\n"
        "^XA\n"
        "^FO10,10^BCN,50,N,N^FDDEMO00005^FS\n"
        "^FO10,70^FB200,2,0,C^FDBombilla Acero Inoxidable^FS\n"
        "^FO10,120^FDUniversal Code: 7790000000059^FS\n"
        "^XZ\n"
    )
    labels = parse_ml_zpl(zpl_muestra)
    assert len(labels) == 5, f"Se esperaban 5 etiquetas, se obtuvieron {len(labels)}"
    zpl_out = generate_3col_zpl(labels)
    bloques = re.findall(r"\^XA(.*?)\^XZ", zpl_out, re.DOTALL)
    assert len(bloques) == 2, f"Se esperaban 2 filas (3+2), se obtuvieron {len(bloques)}"
    assert extraer_fecha_nombre("Etiquetas-ML - 16_11_2026.txt") == "2026_11_16"
    assert extraer_fecha_nombre("Etiquetas_ML_Demo_2026_01_15.txt") == "2026_01_15"
    print("[SELF-TEST OK] parse_ml_zpl (5 etiquetas) + generate_3col_zpl (2 filas) + fechas.")
    return 0


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Formateador de Etiquetas Mercado Libre Full (2 col -> 3 col)"
    )
    parser.add_argument(
        "archivo",
        nargs="?",
        default=None,
        help="Ruta opcional a archivo .txt/.zpl específico. Si se omite, procesa el más reciente de entrada.",
    )
    parser.add_argument(
        "-o",
        "--salida",
        default=None,
        help="Carpeta de salida alternativa (por defecto: datos/07_Conversor_Etiquetas_ZPL/2_Resultados).",
    )
    parser.add_argument(
        "--test",
        action="store_true",
        help="Ejecuta self-test en memoria y sale.",
    )
    args = parser.parse_args()

    if args.test:
        raise SystemExit(_ejecutar_self_test())

    res = ejecutar_formateo_etiquetas(args.archivo, dir_salida=args.salida)
    if res is None:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
