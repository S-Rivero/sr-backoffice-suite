"""
Generadores de archivos importables listos para subir a las plataformas web
configuradas en `negocio*.json`:
- Mercado Libre (Importar_<COD_ML>_<LOTE>.xlsx): clon fiel del .xlsx original preservando
  hojas ocultas, encabezados filas 1-6, validaciones y estilos; solo actualiza celdas
  de Precio y Precio mayorista de las publicaciones matcheadas.
- Tienda Nube (Importar_<COD_TN>_<LOTE>.csv): preserva 100% de filas, delimitador ';',
  encoding y saltos de línea originales; actualiza únicamente el precio de filas matcheadas.
- WooCommerce (Importar_<COD_WC>_<LOTE>.csv): preserva estructura UTF-8-SIG
  (ID, SKU, Nombre, Precio normal) lista para importar.

Cumple Capa 1 (Decimal exacto + resiliencia PermissionError en Windows).
"""

from __future__ import annotations

import csv
import io
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Dict, List, Optional

import openpyxl
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from sr_backoffice.core.config_negocio import get_erp_config  # noqa: E402
from sr_backoffice.core.excel_writer import (  # noqa: E402
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    COLOR_LIGHT_GRAY,
    COLOR_PENDING_YELLOW,
    FONT_BOLD,
    FONT_NORMAL,
    aplicar_estilo_cabecera,
    autoajustar_columnas,
)
from sr_backoffice.nivelacion_precios.cfg_maestro import (  # noqa: E402
    MaestroConfig,
    decimal_a_celda_excel,
    guardar_bytes_resiliente,
    guardar_workbook_resiliente,
    normalizar_sku,
    normalizar_texto,
    parsear_decimal_seguro,
    parsear_entero_positivo,
)
from sr_backoffice.nivelacion_precios.in_tiendas import DatosDS, DatosML, DatosTN  # noqa: E402
from sr_backoffice.nivelacion_precios.proc_nivelacion import (  # noqa: E402
    AjusteManual,
    DetalleFilaDS,
    DetalleFilaML,
    DetalleFilaTN,
    ResultadoNivelacion,
)


def _formatear_precio_tn(valor: Decimal) -> str:
    """
    Formatea un precio Decimal al formato nativo de Tienda Nube ('5,669.00', '229,276.80').
    """
    q = valor.quantize(Decimal("0.01"))
    return f"{q:,.2f}"


def _formatear_precio_ds(valor: Decimal) -> str:
    """
    Formatea un precio Decimal al formato nativo de WooCommerce ('89400' si entero,
    '89400.50' si posee decimales, sin separadores de miles).
    """
    if valor == valor.to_integral_value():
        return str(int(valor))
    return f"{valor.quantize(Decimal('0.01')):.2f}"


def exportar_importable_ml(
    datos_ml: DatosML,
    detalles_ml: List[DetalleFilaML],
    ruta_destino: Path,
) -> Path:
    """
    Clona fielmente el Excel original de Mercado Libre (manteniendo hojas 'Ayuda',
    'hidden', 'dropdown_options_hidden', filas 1-6, estilos y validaciones) y
    actualiza exclusivamente las celdas de Precio y Precio mayorista correspondientes.
    """
    wb = openpyxl.load_workbook(datos_ml.ruta_origen, data_only=False)
    try:
        ws = wb[datos_ml.hoja]
        for det in detalles_ml:
            if not det.modificar_en_archivo:
                continue
            if det.precio_nuevo is not None:
                ws.cell(det.row_idx, datos_ml.col_price).value = decimal_a_celda_excel(
                    det.precio_nuevo
                )
            for nivel, nuevo_precio_tier in det.escalones_nuevos.items():
                col_tier = det.tier_cols_map.get(nivel)
                if col_tier:
                    ws.cell(det.row_idx, col_tier).value = decimal_a_celda_excel(
                        nuevo_precio_tier
                    )
        return guardar_workbook_resiliente(wb, ruta_destino)
    finally:
        wb.close()


COLUMNAS_EXPORT_TN = [
    "Identificador de URL",
    "Nombre",
    "Categorías",
    "Nombre de propiedad 1",
    "Valor de propiedad 1",
    "Nombre de propiedad 2",
    "Valor de propiedad 2",
    "Nombre de propiedad 3",
    "Valor de propiedad 3",
    "Precio",
    "Precio promocional",
    "SKU",
]


def exportar_importable_tn(
    datos_tn: DatosTN,
    detalles_tn: List[DetalleFilaTN],
    ruta_destino: Path,
) -> Path:
    """
    Genera Importar_TN_<LOTE>.csv preservando el 100% de las filas, el delimitador ';',
    saltos de línea y encoding original, proyectando únicamente las 12 columnas oficiales
    de actualización de precios en Tienda Nube (URL, Nombre, Categorías, Propiedades 1-3,
    Precio, Precio promocional, SKU).
    """
    det_por_idx: Dict[int, DetalleFilaTN] = {d.row_idx: d for d in detalles_tn}
    idx_orig = {h.strip(): i for i, h in enumerate(datos_tn.headers)}
    indices_salida = [idx_orig.get(col) for col in COLUMNAS_EXPORT_TN]

    buffer = io.StringIO(newline="")
    writer = csv.writer(
        buffer,
        delimiter=datos_tn.delimitador,
        quotechar='"',
        quoting=csv.QUOTE_MINIMAL,
        lineterminator=datos_tn.lineterminator,
    )
    writer.writerow(COLUMNAS_EXPORT_TN)

    for idx, fila_cruda in enumerate(datos_tn.filas_crudas):
        fila_trab = list(fila_cruda)
        det = det_por_idx.get(idx)
        if det and det.modificar_en_archivo:
            if det.precio_nuevo is not None:
                while len(fila_trab) <= datos_tn.col_precio:
                    fila_trab.append("")
                fila_trab[datos_tn.col_precio] = _formatear_precio_tn(det.precio_nuevo)
            if det.modificar_promo_en_archivo and det.promo_nueva is not None:
                while len(fila_trab) <= datos_tn.col_promo:
                    fila_trab.append("")
                fila_trab[datos_tn.col_promo] = _formatear_precio_tn(det.promo_nueva)

        fila_out = [
            fila_trab[i_col] if (i_col is not None and i_col < len(fila_trab)) else ""
            for i_col in indices_salida
        ]
        writer.writerow(fila_out)

    contenido = buffer.getvalue().encode(datos_tn.encoding, errors="replace")
    return guardar_bytes_resiliente(contenido, ruta_destino)


def exportar_importable_ds(
    datos_ds: DatosDS,
    detalles_ds: List[DetalleFilaDS],
    ruta_destino: Path,
) -> Path:
    """
    Genera Importar_DS_<LOTE>.csv preservando la estructura UTF-8-SIG de WooCommerce
    (ID, SKU, Nombre, Precio normal y opcionalmente Precio rebajado/Oferta).
    Si algún producto recibió Precio Promo manual y el CSV original no traía columna de
    oferta, agrega automáticamente la columna estándar 'Precio rebajado' de WooCommerce.
    """
    det_por_idx: Dict[int, DetalleFilaDS] = {d.row_idx: d for d in detalles_ds}
    requiere_col_promo = any(
        d.modificar_promo_en_archivo and d.promo_nueva is not None for d in detalles_ds
    )
    headers_out = list(datos_ds.headers)
    col_promo = datos_ds.col_promo
    agregar_col_promo = False
    if requiere_col_promo and col_promo is None:
        headers_out.append("Precio rebajado")
        col_promo = len(headers_out) - 1
        agregar_col_promo = True

    buffer = io.StringIO(newline="")
    writer = csv.writer(
        buffer,
        delimiter=datos_ds.delimitador,
        quotechar='"',
        quoting=csv.QUOTE_MINIMAL,
        lineterminator=datos_ds.lineterminator,
    )
    writer.writerow(headers_out)

    for idx, fila_cruda in enumerate(datos_ds.filas_crudas):
        fila_out = list(fila_cruda)
        if agregar_col_promo:
            while len(fila_out) < len(headers_out):
                fila_out.append("")
        det = det_por_idx.get(idx)
        if det and det.modificar_en_archivo:
            if det.precio_nuevo is not None:
                while len(fila_out) <= datos_ds.col_precio:
                    fila_out.append("")
                fila_out[datos_ds.col_precio] = _formatear_precio_ds(det.precio_nuevo)
            if (
                det.modificar_promo_en_archivo
                and det.promo_nueva is not None
                and col_promo is not None
            ):
                while len(fila_out) <= col_promo:
                    fila_out.append("")
                fila_out[col_promo] = _formatear_precio_ds(det.promo_nueva)
        writer.writerow(fila_out)

    enc_out = datos_ds.encoding or "utf-8-sig"
    contenido = buffer.getvalue().encode(enc_out, errors="replace")
    return guardar_bytes_resiliente(contenido, ruta_destino)


def _nombre_erp_etiqueta() -> str:
    try:
        nom = str(get_erp_config().get("nombre", "ERP")).strip()
        return nom or "ERP"
    except Exception:
        return "ERP"


def exportar_lista_web_sin_iva(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    ruta_destino: Path,
) -> Path:
    """
    Genera Lista_Web_Sin_IVA_<LOTE>.xlsx listo para el ERP con únicamente 3 columnas:
    SKU, Producto y Precio Sin IVA (aritmética Decimal exacta: Final_Base / (1 + IVA_DEFAULT) a 2 decimales).
    """
    erp_nom = _nombre_erp_etiqueta()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Lista_{erp_nom}_Sin_IVA"[:31]

    headers = [
        "SKU",
        "Producto",
        "Precio Sin IVA",
    ]
    ws.append(headers)

    factor_iva = Decimal("1") + maestro.parametros.iva_default
    for item in res.comparativa:
        precio_sin_iva = (
            (item.final_tn / factor_iva).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if factor_iva > Decimal("0")
            else item.final_tn
        )
        ws.append(
            [
                item.sku,
                item.producto,
                decimal_a_celda_excel(precio_sin_iva),
            ]
        )

    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_zebra = PatternFill(
        start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid"
    )
    fmt_moneda = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'

    for r in range(2, len(res.comparativa) + 2):
        ws.row_dimensions[r].height = 19
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = FONT_BOLD if c in (1, 3) else FONT_NORMAL
            cell.border = borde
            if r % 2 == 1:
                cell.fill = fill_zebra
            if c == 3:
                cell.number_format = fmt_moneda
                cell.alignment = ALIGN_RIGHT
            else:
                cell.alignment = ALIGN_LEFT

    ws.auto_filter.ref = f"A1:C{max(len(res.comparativa) + 1, 2)}"
    autoajustar_columnas(ws, min_width=14, max_width=52)
    return guardar_workbook_resiliente(wb, ruta_destino)


def exportar_tabla_conciliadora(
    res: ResultadoNivelacion,
    maestro: MaestroConfig,
    ruta_destino: Path,
) -> Path:
    """
    Genera Tabla_Conciliadora_<LOTE>.xlsx cruzando por SKU los IDs reales de las tiendas
    junto con los 3 precios consolidados:
    Precio Base Sin IVA (ERP), Precio Base con IVA (TN+WC) y Precio con Recargo (ML).
    """
    erp_nom = _nombre_erp_etiqueta()
    cod_ml = res.cod_ml
    cod_tn = res.cod_tn
    cod_wc = res.cod_wc
    cfg_ml = maestro.obtener_tienda_por_plataforma("mercadolibre")
    rec_ml_pct = f"{cfg_ml.recargo_pct * Decimal('100'):.0f}%"

    # Recolectar IDs reales desde los detalles del lote (prioridad sobre Maestro)
    ml_ids_por_sku: Dict[str, List[str]] = {}
    for d in res.detalle_ml:
        if d.sku and d.item_id and d.estado not in {"INTACTO_MULTIPACK_ML", "COMBO_CALCULADO"}:
            lst = ml_ids_por_sku.setdefault(d.sku, [])
            if d.item_id not in lst:
                lst.append(d.item_id)

    tn_ids_por_sku: Dict[str, List[str]] = {}
    for d in res.detalle_tn:
        if d.sku and d.url_id and d.tipo_fila != "COMBO":
            lst = tn_ids_por_sku.setdefault(d.sku, [])
            if d.url_id not in lst:
                lst.append(d.url_id)

    ds_ids_por_sku: Dict[str, List[str]] = {}
    for d in res.detalle_ds:
        if d.sku and d.id_ds:
            lst = ds_ids_por_sku.setdefault(d.sku, [])
            if d.id_ds not in lst:
                lst.append(d.id_ds)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tabla_Conciliadora"

    headers = [
        "SKU",
        "Marca",
        "Producto",
        f"ID_{cod_ml}",
        f"ID_{cod_tn}",
        f"ID_{cod_wc}",
        f"Precio Base Sin IVA ({erp_nom})",
        f"Precio Base con IVA ({cod_tn}+{cod_wc})",
        f"Precio con {rec_ml_pct} Recargo ({cod_ml})",
        f"Origen {cod_tn}/{cod_wc}",
    ]
    ws.append(headers)

    factor_iva = Decimal("1") + maestro.parametros.iva_default
    for item in res.comparativa:
        eq = maestro.equivalencias_por_sku.get(item.sku)
        id_ml_txt = ", ".join(ml_ids_por_sku.get(item.sku, [])) or (eq.mla_id if eq else "")
        id_tn_txt = ", ".join(tn_ids_por_sku.get(item.sku, [])) or (eq.id_tn if eq else "")
        id_ds_txt = ", ".join(ds_ids_por_sku.get(item.sku, [])) or (eq.id_ds if eq else "")

        precio_sin_iva = (
            (item.final_tn / factor_iva).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if factor_iva > Decimal("0")
            else item.final_tn
        )
        ws.append(
            [
                item.sku,
                item.marca,
                item.producto,
                id_ml_txt,
                id_tn_txt,
                id_ds_txt,
                decimal_a_celda_excel(precio_sin_iva),
                decimal_a_celda_excel(item.final_tn),
                decimal_a_celda_excel(item.final_ml),
                item.origen_ganador,
            ]
        )

    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "D2"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_zebra = PatternFill(
        start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid"
    )
    fmt_moneda = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'

    for r in range(2, len(res.comparativa) + 2):
        ws.row_dimensions[r].height = 19
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = FONT_BOLD if c in (1, 7, 8, 9) else FONT_NORMAL
            cell.border = borde
            if r % 2 == 1:
                cell.fill = fill_zebra
            if c in (7, 8, 9):
                cell.number_format = fmt_moneda
                cell.alignment = ALIGN_RIGHT
            elif c in (6, 10):
                cell.alignment = ALIGN_CENTER
            else:
                cell.alignment = ALIGN_LEFT

    ws.auto_filter.ref = f"A1:J{max(len(res.comparativa) + 1, 2)}"
    autoajustar_columnas(ws, min_width=13, max_width=46)
    return guardar_workbook_resiliente(wb, ruta_destino)


COLUMNAS_AJUSTES_MANUALES = [
    "Tienda",
    "Fila",
    "Identificador",
    "Motivo",
    "SKU",
    "Producto",
    "Precio Anterior",
    "Precio Calculado",
    "Promo Anterior",
    "Promo Calculada",
    "Mayorista 1 Ant ML",
    "Precio Bruto",
    "Precio Promo",
    "Precio Mayorista",
    "Ignorar",
    "Notas",
]


def _escribir_hoja_precios_referencia(
    wb: openpyxl.Workbook, res: ResultadoNivelacion
) -> None:
    """
    Crea o actualiza la solapa 'Precios_Referencia' dentro de Ajustes_Manuales_<LOTE>.xlsx
    con el listado consolidado de productos y precios finales (TN_DS, ML y Bulto TN)
    para consulta rápida y uso directo en fórmulas de Excel (ej. BUSCARV / suma de combos).
    """
    nombre_hoja = "Precios_Referencia"
    if nombre_hoja in wb.sheetnames:
        idx_pos = wb.sheetnames.index(nombre_hoja)
        del wb[nombre_hoja]
        ws_ref = wb.create_sheet(nombre_hoja, index=idx_pos)
    else:
        pos = 1 if len(wb.sheetnames) >= 1 else 0
        ws_ref = wb.create_sheet(nombre_hoja, index=pos)

    cod_ml = res.cod_ml
    cod_tn = res.cod_tn
    cod_wc = res.cod_wc
    headers_ref = [
        "SKU",
        "Marca",
        "Producto",
        f"Precio {cod_tn}_{cod_wc}",
        f"Precio {cod_ml}",
        "Cant Bulto",
        f"Precio Bulto {cod_tn}",
        f"Origen {cod_tn}/{cod_wc}",
    ]
    ws_ref.append(headers_ref)

    items_ord = sorted(
        res.comparativa,
        key=lambda it: (it.marca.upper(), it.producto.upper(), it.sku),
    )
    for it in items_ord:
        ws_ref.append(
            [
                it.sku,
                it.marca,
                it.producto,
                decimal_a_celda_excel(it.final_tn),
                decimal_a_celda_excel(it.final_ml),
                it.cant_bulto,
                decimal_a_celda_excel(it.final_bulto_tn),
                it.origen_ganador,
            ]
        )

    aplicar_estilo_cabecera(ws_ref, row_idx=1)
    ws_ref.row_dimensions[1].height = 24
    ws_ref.freeze_panes = "A2"
    ws_ref.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_zebra = PatternFill(
        start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid"
    )
    fmt_moneda = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'

    for r in range(2, len(items_ord) + 2):
        ws_ref.row_dimensions[r].height = 19
        for c in range(1, len(headers_ref) + 1):
            cell = ws_ref.cell(r, c)
            cell.font = FONT_BOLD if c in (1, 4, 5) else FONT_NORMAL
            cell.border = borde
            if r % 2 == 1:
                cell.fill = fill_zebra
            if c in (4, 5, 7):
                cell.number_format = fmt_moneda
                cell.alignment = ALIGN_RIGHT
            elif c == 6:
                cell.number_format = "#,##0"
                cell.alignment = ALIGN_RIGHT
            elif c == 8:
                cell.alignment = ALIGN_CENTER
            else:
                cell.alignment = ALIGN_LEFT

    ws_ref.auto_filter.ref = f"A1:H{max(len(items_ord) + 1, 2)}"
    autoajustar_columnas(ws_ref, min_width=13, max_width=48)


def resolver_siguiente_ruta_ajustes(ruta_base: Path) -> Path:
    """
    Si `ruta_base` (ej. Ajustes_Manuales_L76.xlsx) no existe, la devuelve tal cual.
    Si ya existe, busca la primera instancia libre con sufijo incremental:
      '<stem> - 1.xlsx', '<stem> - 2.xlsx', ..., '<stem> - N.xlsx'.
    """
    ruta_base = Path(ruta_base)
    if not ruta_base.exists():
        return ruta_base
    n = 1
    while True:
        candidato = ruta_base.with_name(f"{ruta_base.stem} - {n}{ruta_base.suffix}")
        if not candidato.exists():
            return candidato
        n += 1


def resolver_ultimo_ajustes_manuales(ruta_base: Path) -> Optional[Path]:
    """
    Devuelve la instancia más reciente de Ajustes_Manuales para el lote entre
    '<stem>.xlsx' y '<stem> - N.xlsx' (priorizando fecha de modificación más reciente
    y desempatando por mayor N). Si no existe ninguno, retorna None.
    """
    ruta_base = Path(ruta_base)
    carpeta = ruta_base.parent
    if not carpeta.exists():
        return None
    patron = re.compile(
        rf"^{re.escape(ruta_base.stem)}(?: - (\d+))?{re.escape(ruta_base.suffix)}$",
        re.IGNORECASE,
    )
    encontrados: List[tuple[float, int, Path]] = []
    for item in carpeta.iterdir():
        if not item.is_file() or item.name.startswith("~$"):
            continue
        m = patron.match(item.name)
        if m:
            num = int(m.group(1)) if m.group(1) else 0
            encontrados.append((item.stat().st_mtime, num, item))
    if not encontrados:
        return None
    encontrados.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return encontrados[0][2]


def generar_planilla_ajustes_manuales(
    res: ResultadoNivelacion,
    ruta_destino: Path,
    sobrescribir: bool = False,
) -> Path:
    """
    Genera siempre una planilla fresca de Ajustes_Manuales_<LOTE>.xlsx (con solapas
    Ajustes_Manuales, Precios_Referencia e Instrucciones) sin sobrescribir existentes:
    si ya existe, crea '<nombre> - 1.xlsx', '<nombre> - 2.xlsx', etc.
    """
    ruta_destino = Path(ruta_destino)
    if not sobrescribir:
        ruta_destino = resolver_siguiente_ruta_ajustes(ruta_destino)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ajustes_Manuales"
    ws.append(COLUMNAS_AJUSTES_MANUALES)

    filas_out: List[List[object]] = []
    skus_baja_ml = {
        r.sku for r in res.comparativa if r.origen_ml == "BAJA_ML_VS_VIGENTE"
    }

    desglose_por_fila = {
        (c.tienda, c.fila): c.desglose for c in res.combos_calculados
    }

    cod_ml = res.cod_ml
    cod_tn = res.cod_tn
    cod_wc = res.cod_wc

    # 1. ML: Combos calculados (para chequeo/override), Combos sin SKU, Multipacks, Alertas baja ML, Sin cruce
    for d in res.detalle_ml:
        motivo = ""
        if d.estado == "COMBO_CALCULADO":
            motivo = "COMBO_CALCULADO"
        elif d.estado == "INTACTO_COMBO_SIN_SKU":
            motivo = "COMBO_SIN_SKU"
        elif d.estado == "INTACTO_MULTIPACK_ML":
            motivo = "MULTIPACK_ML"
        elif d.sku and d.sku in skus_baja_ml:
            motivo = "ML_BAJA_VS_VIGENTE"
        elif d.estado == "SIN_CRUCE_LISTA_NUEVA":
            motivo = "SIN_CRUCE_LISTA_NUEVA"
        if not motivo:
            continue
        filas_out.append(
            [
                cod_ml,
                d.row_idx,
                d.item_id,
                motivo,
                d.sku,
                d.titulo,
                decimal_a_celda_excel(d.precio_anterior),
                decimal_a_celda_excel(d.precio_nuevo),
                None,
                None,
                decimal_a_celda_excel(d.mayorista1_anterior),
                None,
                None,
                None,
                "",
                desglose_por_fila.get((cod_ml, d.row_idx), ""),
            ]
        )

    # 2. TN: Combos calculados, Combos sin SKU, Promos manuales, Sin cruce
    for d in res.detalle_tn:
        motivo = ""
        if d.estado == "COMBO_CALCULADO":
            motivo = "COMBO_CALCULADO"
        elif d.estado == "INTACTO_COMBO_SIN_SKU":
            motivo = "COMBO_SIN_SKU"
        elif d.estado == "INTACTO_PROMO_MANUAL":
            motivo = "PROMO_MANUAL_TN"
        elif d.estado == "SIN_CRUCE_LISTA_NUEVA":
            motivo = "SIN_CRUCE_LISTA_NUEVA"
        if not motivo:
            continue
        prod_txt = f"{d.nombre} [{d.prop1}]" if d.prop1 else d.nombre
        filas_out.append(
            [
                cod_tn,
                d.row_idx + 2,
                d.url_id,
                motivo,
                d.sku,
                prod_txt,
                decimal_a_celda_excel(d.precio_anterior),
                decimal_a_celda_excel(d.precio_nuevo),
                decimal_a_celda_excel(d.promo_vigente),
                decimal_a_celda_excel(d.promo_nueva),
                None,
                None,
                None,
                None,
                "",
                desglose_por_fila.get((cod_tn, d.row_idx + 2), ""),
            ]
        )

    # 3. WooCommerce: Combos calculados, Combos sin SKU, Sin cruce
    for d in res.detalle_ds:
        motivo = ""
        if d.estado == "COMBO_CALCULADO":
            motivo = "COMBO_CALCULADO"
        elif d.estado == "INTACTO_COMBO_SIN_SKU":
            motivo = "COMBO_SIN_SKU"
        elif d.estado == "SIN_CRUCE_LISTA_NUEVA":
            motivo = "SIN_CRUCE_LISTA_NUEVA"
        if not motivo:
            continue
        filas_out.append(
            [
                cod_wc,
                d.row_idx + 2,
                d.id_ds,
                motivo,
                d.sku,
                d.nombre,
                decimal_a_celda_excel(d.precio_anterior),
                decimal_a_celda_excel(d.precio_nuevo),
                decimal_a_celda_excel(d.promo_vigente),
                decimal_a_celda_excel(d.promo_nueva),
                None,
                None,
                None,
                None,
                "",
                desglose_por_fila.get((cod_wc, d.row_idx + 2), ""),
            ]
        )

    # Ordenar priorizando Combos calculados, Combos sin SKU, Multipacks, Alertas ML y Promos arriba
    orden_motivo = {
        "COMBO_CALCULADO": 0,
        "COMBO_SIN_SKU": 1,
        "MULTIPACK_ML": 2,
        "ML_BAJA_VS_VIGENTE": 3,
        "PROMO_MANUAL_TN": 4,
        "SIN_CRUCE_LISTA_NUEVA": 5,
    }
    filas_out.sort(key=lambda r: (orden_motivo.get(str(r[3]), 9), str(r[0]), int(r[1])))

    for row in filas_out:
        ws.append(row)

    aplicar_estilo_cabecera(ws, row_idx=1)
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "G2"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="D9D9D9")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_zebra = PatternFill(
        start_color=COLOR_LIGHT_GRAY, end_color=COLOR_LIGHT_GRAY, fill_type="solid"
    )
    fill_edit = PatternFill(
        start_color=COLOR_PENDING_YELLOW,
        end_color=COLOR_PENDING_YELLOW,
        fill_type="solid",
    )
    fmt_moneda = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'

    for r in range(2, len(filas_out) + 2):
        ws.row_dimensions[r].height = 19
        for c in range(1, len(COLUMNAS_AJUSTES_MANUALES) + 1):
            cell = ws.cell(r, c)
            cell.font = FONT_BOLD if c in (1, 8, 10, 12) else FONT_NORMAL
            cell.border = borde
            if c in (12, 13, 14, 15):
                cell.fill = fill_edit
            elif r % 2 == 1:
                cell.fill = fill_zebra

            if c in (1, 4, 15):
                cell.alignment = ALIGN_CENTER
            elif c == 2:
                cell.alignment = ALIGN_RIGHT
                cell.number_format = "#,##0"
            elif c in (7, 8, 9, 10, 11, 12, 13, 14):
                cell.number_format = fmt_moneda
                cell.alignment = ALIGN_RIGHT
            else:
                cell.alignment = ALIGN_LEFT

    dv_ign = DataValidation(type="list", formula1='"SI,NO"', allow_blank=True)
    ws.add_data_validation(dv_ign)
    dv_ign.add(f"O2:O{max(len(filas_out) + 100, 200)}")

    ws.auto_filter.ref = f"A1:P{max(len(filas_out) + 1, 2)}"
    autoajustar_columnas(ws, min_width=12, max_width=46)

    # Hoja 2: Precios_Referencia (TN_DS y ML) para consulta rápida y fórmulas
    _escribir_hoja_precios_referencia(wb, res)

    # Hoja 3: Instrucciones breves
    ws_info = wb.create_sheet("Instrucciones")
    ws_info.append(["Columna Editable", "Cómo usarla"])
    for fila_info in [
        ("Precio Bruto (Col L)", f"{cod_tn}: va a 'Precio' (tachado). {cod_wc}: va a 'Precio normal'. {cod_ml}: se usa en 'Precio' solo si dejás Precio Promo vacío."),
        ("Precio Promo (Col M)", f"{cod_tn}: va a 'Precio promocional'. {cod_wc}: va a 'Precio rebajado' (Oferta). {cod_ml}: va directo a 'Precio' (tiene prioridad sobre Bruto)."),
        ("Precio Mayorista (Col N)", f"Solo {cod_ml} (opcional): override manual del escalón 'Precio mayorista 1' para productos individuales."),
        ("Ignorar (Col O)", "Escribí 'SI' (o 'X') si esa fila NO va y querés dejarla 100% intacta en el archivo importable."),
        ("Solapa Precios_Referencia", f"Trae todos los productos con su Precio {cod_tn}_{cod_wc}, Precio {cod_ml} y Precio Bulto {cod_tn} listos para referenciar en fórmulas."),
        ("Cómo aplicar", "Guardá y cerrá este Excel. Luego en la App activá 'Incorporar Ajustes Manuales' y apretá Ejecutar."),
    ]:
        ws_info.append(list(fila_info))
    aplicar_estilo_cabecera(ws_info, row_idx=1)
    autoajustar_columnas(ws_info, min_width=24, max_width=80)

    return guardar_workbook_resiliente(wb, ruta_destino)


def cargar_ajustes_manuales(ruta_ajustes: Path) -> List[AjusteManual]:
    """
    Lee Ajustes_Manuales_<LOTE>.xlsx (data_only=True para evaluar fórmulas de Excel)
    y retorna únicamente las filas donde el usuario cargó al menos un valor manual
    (Precio Manual Nuevo, Promo Manual TN o Mayorista 1 Manual ML) en Decimal exacto.
    """
    ruta_ajustes = Path(ruta_ajustes)
    if not ruta_ajustes.exists():
        return []

    wb = openpyxl.load_workbook(ruta_ajustes, data_only=True, read_only=True)
    try:
        hoja = "Ajustes_Manuales" if "Ajustes_Manuales" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[hoja]
        it = ws.iter_rows(values_only=True)
        hdr = next(it, None)
        if not hdr:
            return []

        cols = {
            str(h).strip().upper(): idx
            for idx, h in enumerate(hdr)
            if h is not None and str(h).strip()
        }

        def _get(row, *nombres):
            for n in nombres:
                idx = cols.get(n)
                if idx is not None and idx < len(row):
                    return row[idx]
            return None

        ajustes: List[AjusteManual] = []
        for row in it:
            if not row:
                continue
            tienda = normalizar_texto(_get(row, "TIENDA")).upper()
            if not tienda:
                continue

            precio_bruto = parsear_decimal_seguro(
                _get(row, "PRECIO BRUTO", "PRECIO_BRUTO", "PRECIO MANUAL NUEVO", "PRECIO_MANUAL_NUEVO")
            )
            precio_promo = parsear_decimal_seguro(
                _get(row, "PRECIO PROMO", "PRECIO_PROMO", "PROMO MANUAL TN", "PROMO_MANUAL_TN")
            )
            precio_may = parsear_decimal_seguro(
                _get(row, "PRECIO MAYORISTA", "PRECIO_MAYORISTA", "MAYORISTA 1 MANUAL ML", "MAYORISTA_1_MANUAL_ML")
            )
            ign_txt = normalizar_texto(_get(row, "IGNORAR", "OMITIR")).upper()
            ignorar = ign_txt in {"SI", "SÍ", "S", "X", "1", "TRUE", "YES", "Y"}

            if not ignorar and precio_bruto is None and precio_promo is None and precio_may is None:
                continue

            fila_num = parsear_entero_positivo(_get(row, "FILA"))
            ident = normalizar_texto(_get(row, "IDENTIFICADOR"))
            sku = normalizar_sku(_get(row, "SKU"))
            notas = normalizar_texto(_get(row, "NOTAS"))

            ajustes.append(
                AjusteManual(
                    tienda=tienda,
                    fila=fila_num,
                    identificador=ident,
                    sku=sku,
                    precio_bruto=precio_bruto,
                    precio_promo=precio_promo,
                    precio_mayorista=precio_may,
                    ignorar=ignorar,
                    notas=notas,
                )
            )
        return ajustes
    finally:
        wb.close()


def exportar_todos_importables(
    res: ResultadoNivelacion,
    datos_ml: Optional[DatosML],
    datos_tn: Optional[DatosTN],
    datos_ds: Optional[DatosDS],
    rutas_lote: Dict[str, Path],
) -> Dict[str, Optional[Path]]:
    """Exporta los importables de todas las plataformas cargadas y retorna las rutas escritas."""
    cod_ml = res.cod_ml
    cod_tn = res.cod_tn
    cod_wc = res.cod_wc
    salidas: Dict[str, Optional[Path]] = {cod_ml: None, cod_tn: None, cod_wc: None}

    if datos_ml is not None:
        ruta_ml = rutas_lote.get(f"import_{cod_ml.lower()}") or rutas_lote["import_ml"]
        salidas[cod_ml] = exportar_importable_ml(datos_ml, res.detalle_ml, ruta_ml)
    if datos_tn is not None:
        ruta_tn = rutas_lote.get(f"import_{cod_tn.lower()}") or rutas_lote["import_tn"]
        salidas[cod_tn] = exportar_importable_tn(datos_tn, res.detalle_tn, ruta_tn)
    if datos_ds is not None:
        ruta_wc = (
            rutas_lote.get(f"import_{cod_wc.lower()}")
            or rutas_lote.get("import_wc")
            or rutas_lote["import_ds"]
        )
        salidas[cod_wc] = exportar_importable_ds(datos_ds, res.detalle_ds, ruta_wc)
    return salidas
