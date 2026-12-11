import os
import re
import pandas as pd

from sr_backoffice.core.config_negocio import get_erp_config, get_tiendas
from sr_backoffice.conciliaciones_mp.rutas import obtener_ruta

COLUMNAS_FINALES = ["Cliente", "Fecha", "Monto", "NroFactura", "Tienda", "CodigoCliente"]


def limpiar_nro_factura(texto, prefijo=None):
    if pd.isna(texto):
        return texto
    texto_str = str(texto).strip()
    match_full = re.search(r"^(\d+)-(\d+)$", texto_str)
    if match_full:
        pos_num = str(int(match_full.group(1)))
        nro_num = str(int(match_full.group(2)))
        tipo = prefijo if prefijo else ""
        return f"{tipo} {pos_num}-{nro_num}".strip() if tipo else f"{pos_num}-{nro_num}"

    match = re.search(r"-(\d+)$", texto_str)
    if match:
        nro_final = str(int(match.group(1)))
        tipo = prefijo if prefijo else ""
        if not tipo:
            tipo_match = re.match(r"^([A-Z]+)\s", texto_str)
            tipo = tipo_match.group(1) if tipo_match else ""
        return f"{tipo} - {nro_final}".strip() if tipo else nro_final
    return texto_str


def es_pos_gestionado(raw_nro):
    if pd.isna(raw_nro):
        return True
    match = re.search(r"^(\d+)-", str(raw_nro).strip())
    if match:
        return int(match.group(1)) in [6, 7]
    return True


def _construir_mapeos_tiendas() -> tuple[set[str], dict[str, str], dict[int, str]]:
    """
    Construye dinámicamente desde `config_negocio`:
      - `clientes_validos`: `{cliente_consumidor_final}` + `mp.clientes_erp_legacy` de cada tienda
      - `cliente_legacy_a_tienda`: `{cliente_legacy -> codigo_tienda}`
      - `vendedor_a_tienda`: `{cod_vendedor_int -> codigo_tienda}` desde `mp.vendedores_erp` y `analytics.vendedores`
    """
    cliente_cf = str(get_erp_config().get("cliente_consumidor_final", "CF_GENERAL")).strip().upper() or "CF_GENERAL"
    clientes_validos: set[str] = {cliente_cf}
    cliente_legacy_a_tienda: dict[str, str] = {}
    vendedor_a_tienda: dict[int, str] = {}

    for tienda in get_tiendas(solo_habilitadas=True):
        cod = str(tienda.get("codigo", "")).strip().upper()
        if not cod:
            continue
        mp_cfg = tienda.get("mp") or {}
        an_cfg = tienda.get("analytics") or {}

        for cli in mp_cfg.get("clientes_erp_legacy") or []:
            cli_u = str(cli).strip().upper()
            if cli_u:
                clientes_validos.add(cli_u)
                cliente_legacy_a_tienda[cli_u] = cod

        vendedores = list(mp_cfg.get("vendedores_erp") or [])
        if str(tienda.get("plataforma", "")).strip().lower() == "mercadolibre":
            vendedores.extend(an_cfg.get("vendedores") or [])
        for v in vendedores:
            try:
                vendedor_a_tienda[int(v)] = cod
            except (TypeError, ValueError):
                pass

    return clientes_validos, cliente_legacy_a_tienda, vendedor_a_tienda


def asignar_tienda(row, cliente_legacy_a_tienda=None, vendedor_a_tienda=None):
    if cliente_legacy_a_tienda is None or vendedor_a_tienda is None:
        _, cli_map, vend_map = _construir_mapeos_tiendas()
        if cliente_legacy_a_tienda is None:
            cliente_legacy_a_tienda = cli_map
        if vendedor_a_tienda is None:
            vendedor_a_tienda = vend_map

    cliente = str(row["Cliente"]).strip().upper()
    try:
        cod_vend_val = int(float(row["CodigoVendedor"]))
    except Exception:
        cod_vend_val = None

    if cliente in cliente_legacy_a_tienda:
        return cliente_legacy_a_tienda[cliente]
    if cod_vend_val is not None and cod_vend_val in vendedor_a_tienda:
        return vendedor_a_tienda[cod_vend_val]
    return "CFINAL"


def cargar_comprobantes_tiendas(mes: str, anio: str) -> pd.DataFrame:
    """Carga y estandariza comprobantes pendientes de tiendas (AAAA_MM - Pendientes Tiendas.xlsx con fallback a PendTien-AAAA-MM.xlsx)."""
    mes_str = str(mes).zfill(2)
    anio_str = str(anio).strip()
    path_comp_pend = obtener_ruta("comprobantes_pendientes")

    posibles_archivos = [
        os.path.join(path_comp_pend, f"{anio_str}_{mes_str} - Pendientes Tiendas.xlsx"),
        os.path.join(path_comp_pend, f"PendTien-{anio_str}-{mes_str}.xlsx"),
        os.path.join(path_comp_pend, f"PendTien-{anio_str}-{mes}.xlsx"),
    ]

    file_tiendas = next((p for p in posibles_archivos if os.path.exists(p)), None)

    if not file_tiendas:
        print(f"[AVISO] No se encontró el archivo de comprobantes Tiendas para el período {mes_str}/{anio_str}")
        return pd.DataFrame(columns=COLUMNAS_FINALES)

    try:
        clientes_validos, cliente_legacy_a_tienda, vendedor_a_tienda = _construir_mapeos_tiendas()

        df_comp = pd.read_excel(file_tiendas, header=None)
        rightmost_col = df_comp.columns[-1]
        df_comp_filtered = df_comp[[1, 5, 6, 4, 3, rightmost_col]].copy()
        df_comp_filtered.columns = ["Cliente", "Fecha", "Monto", "RawNro", "Tipo", "CodigoVendedor"]

        mask_validos = df_comp_filtered["Cliente"].astype(str).str.strip().str.upper().isin(clientes_validos)
        df_comp_final = df_comp_filtered[mask_validos].copy()
        df_comp_final = df_comp_final[df_comp_final["RawNro"].apply(es_pos_gestionado)].copy()

        df_comp_final["Tienda"] = df_comp_final.apply(
            lambda r: asignar_tienda(
                r,
                cliente_legacy_a_tienda=cliente_legacy_a_tienda,
                vendedor_a_tienda=vendedor_a_tienda,
            ),
            axis=1,
        )
        df_comp_final["NroFactura"] = df_comp_final.apply(
            lambda row: limpiar_nro_factura(row["RawNro"], row["Tipo"]),
            axis=1,
        )
        df_comp_final["CodigoCliente"] = df_comp_final["Cliente"]

        return df_comp_final[COLUMNAS_FINALES].copy()
    except Exception as e:
        print(f"[ERROR] Falló la lectura de comprobantes Tiendas: {e}")
        return pd.DataFrame(columns=COLUMNAS_FINALES)
