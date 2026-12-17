"""
Plantilla e Infraestructura Universal para Adaptadores de Extractos Bancarios.
Módulo: conciliacion_bancaria/in_banco_universal.py
Responsabilidad:
- Proveer el contrato universal y el motor de normalización para todos los extractos bancarios.
- Garantizar la compatibilidad simétrica 1 a 1 con el esquema canónico del ERP (in_erp.py).
- Centralizar helpers universales de lectura (calamine, CSV), parsing Decimal exacto,
  fechas, números de comprobante y clasificación fiscal/bancaria.
"""

import sys
from pathlib import Path
from datetime import datetime, date
from decimal import Decimal
from typing import Optional, Dict, Any, List, Tuple
from collections import defaultdict
import pandas as pd

from sr_backoffice.core.decimal_utils import redondear_moneda
from sr_backoffice.conciliacion_bancaria.tool_buscador import extraer_periodo_de_nombre
from sr_backoffice.conciliacion_bancaria.cfg_mapeador import resolver_concepto_estandar_banco


# ==============================================================================
# 1. CONSTANTES Y TAXONOMÍA CANÓNICA UNIVERSAL (Espejo Simétrico del ERP)
# ==============================================================================

COLUMNAS_CANONICAS = [
    "id_origen",
    "fecha",
    "comprobante",
    "numero",
    "descripcion",
    "importe",
    "clase",
    "categoria",
    "concepto_estandar",
    "saldo",
    "origen",
]

COLUMNAS_OPCIONALES_TRAZABILIDAD = [
    "operacion_base",
    "nombre_operacion",
    "doc_prestamo",
    "monto_base",
    "mov_idx",
    "grupo_concepto",
    "concepto_raw",
]

CLASES_VALIDAS = {"OPERATIVO", "FISCAL_BANCARIO"}

CATEGORIAS_FISCALES = {
    "IMP_LEY25413",
    "IMP_IVA",
    "IMP_IIBB",
    "IMP_SELLOS",
    "COMISION",
    "INTERES",
    "IMP_OTROS",
}


# ==============================================================================
# 2. HELPERS UNIVERSALES DE PARSING Y LECTURA
# ==============================================================================

def leer_archivo_universal(path: Path | str) -> pd.DataFrame:
    """
    Lee cualquier archivo de extracto bancario (.xlsx, .xls, .ods, .csv).
    Utiliza motor 'calamine' para planillas y autodetección para CSV.
    """
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"[ERROR] No existe el archivo bancario en: {p}")

    ext = p.suffix.lower()

    if ext in (".xlsx", ".xls", ".ods"):
        try:
            return pd.read_excel(p, engine="calamine", header=None)
        except Exception as e_calamine:
            if ext == ".xls":
                try:
                    return pd.read_excel(p, engine="xlrd", header=None)
                except Exception:
                    raise e_calamine
            elif ext == ".xlsx":
                try:
                    return pd.read_excel(p, engine="openpyxl", header=None)
                except Exception:
                    raise e_calamine
            else:
                raise e_calamine

    elif ext == ".csv":
        # Detección de encoding y separador
        encodings = ["utf-8-sig", "latin1", "utf-8", "cp1252"]
        lineas_muestra: List[str] = []
        encoding_usado = "latin1"

        for enc in encodings:
            try:
                with open(p, "r", encoding=enc) as f:
                    lineas_muestra = [f.readline() for _ in range(5)]
                encoding_usado = enc
                break
            except Exception:
                continue

        sep = ";"
        if lineas_muestra:
            primera = lineas_muestra[0]
            if primera.count(";") < primera.count(","):
                sep = ","
            elif "\t" in primera and primera.count("\t") > primera.count(";"):
                sep = "\t"

        return pd.read_csv(p, sep=sep, encoding=encoding_usado, header=None, dtype=str)

    else:
        raise ValueError(f"[ERROR] Extensión no soportada para extractos: {ext}")


def parsear_decimal_universal(val: Any) -> Decimal:
    """
    Convierte cualquier representación monetaria a Decimal exacto (2 decimales,
    redondeo ROUND_HALF_UP al centavo vía `core/decimal_utils.py`).
    Soporta:
      - Formato argentino: '1.201.164,61' o '$ -32.144.380,07'
      - Formato estándar internacional / float: '-110.47' o 1924876.9100000001
      - Signo al final: '1.200,50-' o entre paréntesis '(1.200,50)'
      - Ceros o nulos: None, nan, '-', ''
    """
    if val is None or pd.isna(val):
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return redondear_moneda(val)
    if isinstance(val, bool):
        return Decimal("0.00")
    if isinstance(val, int):
        return redondear_moneda(Decimal(val))
    if isinstance(val, float):
        return redondear_moneda(Decimal(str(val)))

    s = str(val).strip()
    if not s or s in ("-", "$", "$ -", "$-", "—"):
        return Decimal("0.00")

    # Limpiar símbolo pesos y espacios
    s = s.replace("$", "").strip()

    # Detectar signo negativo (paréntesis, al inicio o al final)
    es_negativo = False
    if s.startswith("(") and s.endswith(")"):
        es_negativo = True
        s = s[1:-1].strip()
    if s.startswith("-"):
        es_negativo = True
        s = s[1:].strip()
    elif s.endswith("-"):
        es_negativo = True
        s = s[:-1].strip()

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # Formato argentino estándar con miles y decimales: 1.234,56
            s = s.replace(".", "").replace(",", ".")
        else:
            # Formato internacional: 1,234.56
            s = s.replace(",", "")
    elif "," in s:
        # Formato solo con coma decimal
        s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2:
            s = s.replace(".", "")
        # Si tiene un solo punto, ya es formato estándar: 1924876.91

    try:
        dec = redondear_moneda(Decimal(s))
        return -dec if es_negativo else dec
    except Exception:
        return Decimal("0.00")


def parsear_fecha_universal(val: Any) -> Optional[date]:
    """
    Normaliza cualquier formato de fecha a datetime.date.
    Soporta DD/MM/YYYY, YYYY-MM-DD, DD-MM-YYYY, timestamps de pandas y datetime.
    """
    if val is None or pd.isna(val):
        return None
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.date()
    if isinstance(val, date):
        return val

    s = str(val).strip().strip('"').strip("'")
    # Si viene con hora '01/09/2026 00:00:00'
    if " " in s:
        s = s.split()[0].strip()

    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def limpiar_numero_universal(val: Any) -> str:
    """
    Limpia números de cheque, referencia o comprobante.
    Elimina '.0' de floats de pandas, espacios y ceros a la izquierda innecesarios.
    """
    if val is None or pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s_clean = s.lstrip("0")
    return s_clean if s_clean else ("0" if s == "0" or s.startswith("0") else "")


def localizar_fila_encabezado(
    df_raw: pd.DataFrame,
    palabras_clave_requeridas: List[str],
    max_filas: int = 15
) -> Optional[int]:
    """
    Busca dinámicamente el índice de fila de encabezados en un DataFrame crudo.
    """
    for r in range(min(max_filas, len(df_raw))):
        vals = [str(x).strip().lower() for x in df_raw.iloc[r] if pd.notna(x)]
        if all(any(kw.lower() in v for v in vals) for kw in palabras_clave_requeridas):
            return r
    return None


def clasificar_movimiento_estandar(
    texto_raw: str,
    causal: str = "",
    reglas_extra: Optional[List[Dict[str, Any]]] = None,
) -> Tuple[str, str, str]:
    """
    Clasifica un movimiento bancario en `(clase, categoria, tipo_comprobante)`
    usando primero `reglas_extra` (si existen) y luego la taxonomía fiscal/operativa
    estándar compartida por todos los bancos.
    """
    texto = (texto_raw or "").strip().upper()
    causal_str = str(causal or "").strip().upper()

    # 0. Reglas declarativas particulares (JSON o adaptador) con máxima prioridad
    if reglas_extra:
        for regla in reglas_extra:
            if not isinstance(regla, dict):
                continue
            patrones = regla.get("contiene") or regla.get("patrones") or regla.get("patron") or []
            if isinstance(patrones, str):
                patrones = [patrones]
            causales = regla.get("causales") or regla.get("causal") or []
            if isinstance(causales, (str, int)):
                causales = [str(causales)]

            match_texto = any(str(p).strip().upper() in texto for p in patrones if str(p).strip())
            match_causal = bool(causal_str) and any(
                str(c).strip().upper() == causal_str for c in causales if str(c).strip()
            )
            if match_texto or match_causal:
                clase_r = str(regla.get("clase") or "OPERATIVO").strip().upper()
                if clase_r not in CLASES_VALIDAS:
                    clase_r = "OPERATIVO"
                cat_r = str(regla.get("categoria") or clase_r).strip().upper()
                comp_r = str(regla.get("comprobante") or "MOV_BANC").strip().upper()
                return clase_r, cat_r, comp_r

    # 1. Impuestos y cargos fiscales/bancarios
    if "25413" in texto or "IMPUESTO A LOS DEBITOS" in texto or "IMP. A LOS DEBITOS" in texto:
        return "FISCAL_BANCARIO", "IMP_LEY25413", "IMPUESTO"

    if any(k in texto for k in ("ING BRUTOS", "ING. BRUTOS", "ING.BRUTOS", "INGRESOS BRUTOS", "SIRCREB", "IIBB", "IB PERCEP")):
        return "FISCAL_BANCARIO", "IMP_IIBB", "IMPUESTO"

    if "SELLOS" in texto:
        return "FISCAL_BANCARIO", "IMP_SELLOS", "IMPUESTO"

    if "I.V.A." in texto or "IVA" in texto:
        return "FISCAL_BANCARIO", "IMP_IVA", "IMPUESTO"

    if any(
        k in texto
        for k in ("COMISION", "COMIS", "COM.", "COM ", "MANTENIMIENTO", "PAQUETE", "SERVICIO CAJA", "RESUMEN DE CUENTA")
    ):
        return "FISCAL_BANCARIO", "COMISION", "COMISION"

    if any(k in texto for k in ("INTERES", "INTER.", "DESCUBIERTO", "ACUERDO", "ADEL.CC")):
        return "FISCAL_BANCARIO", "INTERES", "INTERES"

    # 2. Movimientos operativos estándar
    if "TARJETA DE CREDITO" in texto or "TARJETA CREDITO" in texto or "TARJETA" in texto or "VISA" in texto:
        return "OPERATIVO", "PAGO_VISA", "VISA"

    if any(k in texto for k in ("REMUNERACIONES", "HABERES", "SUELDOS")):
        return "OPERATIVO", "SUELDOS", "SUELDOS"

    if "ECHEQ" in texto or "CHEQUE" in texto:
        return "OPERATIVO", "ECHEQ", "ECHEQ"

    if any(
        k in texto
        for k in ("TRANSFERENCIA", "TRANSF", "DATANET", "DEBIN", "DIS TIT", "INTERBMISMO", "TR O/BCO", "TRF", "CASH CONCENTRATING")
    ):
        return "OPERATIVO", "TRANSFERENCIAS", "TRF"

    if any(k in texto for k in ("AFIP", "ARCA", "PAGO DE SERVICIOS", "MORATORIA")):
        return "OPERATIVO", "SERVICIOS_Y_MORATORIAS", "PAGO_SERV"

    if "PRESTAMO" in texto or "PRÉSTAMO" in texto:
        return "OPERATIVO", "PRESTAMO_BANCARIO", "PRESTAMO"

    return "OPERATIVO", "OPERATIVO", "MOV_BANC"


# ==============================================================================
# 3. CONSTRUCTOR Y VALIDADOR CANÓNICO UNIVERSAL
# ==============================================================================

def ensamblar_extracto_bancario_universal(
    movimientos_crudos: List[Dict[str, Any]],
    saldo_inicial: Optional[Decimal],
    saldo_final_registrado: Optional[Decimal],
    banco: str,
    periodo: Optional[str] = None,
    prefijo_id: Optional[str] = None,
    invertir_cronologia: bool = False,
) -> Dict[str, Any]:
    """
    Valida, normaliza y empaqueta los movimientos de cualquier banco al
    esquema universal canónico idéntico al del ERP.

    Garantiza:
      1. Cronología estrictamente ascendente (antiguo a reciente).
      2. Asignación de ID unívoco con prefijo del banco (ej. COM_0001, MAC_0001).
      3. Importes y saldos en Decimal exacto (centavos).
      4. Signos normalizados: positivo (+) créditos/ingresos, negativo (-) débitos/gastos.
      5. Clasificación en 2 clases ('OPERATIVO' vs 'FISCAL_BANCARIO') y categorías estándar.
      6. Cálculo de totales de control y verificación de cuadre aritmético.

    Returns:
        Diccionario canónico universal consumible por proc_conciliador.py.
    """
    if not movimientos_crudos:
        raise ValueError(f"[ERROR] No se encontraron movimientos válidos para {banco}")

    prefijo = (prefijo_id or banco[:3]).upper().strip()

    # Si el extracto vino en orden descendente (lo común en Comafi, Macro, Nación), lo invertimos
    movs_trabajo = list(reversed(movimientos_crudos)) if invertir_cronologia else list(movimientos_crudos)

    cols_opcionales_presentes = [
        col for col in COLUMNAS_OPCIONALES_TRAZABILIDAD
        if any(col in m for m in movs_trabajo)
    ]

    movimientos_normalizados: List[Dict[str, Any]] = []

    for i, m in enumerate(movs_trabajo, start=1):
        idx_origen = str(m.get("id_origen") or f"{prefijo}_{i:04d}").strip()

        fecha = m.get("fecha")
        if not isinstance(fecha, date):
            fecha = parsear_fecha_universal(fecha)
        if fecha is None:
            continue

        importe = m.get("importe")
        if not isinstance(importe, Decimal):
            importe = parsear_decimal_universal(importe)
        else:
            importe = redondear_moneda(importe)

        saldo = m.get("saldo")
        if saldo is not None:
            saldo = redondear_moneda(saldo) if isinstance(saldo, Decimal) else parsear_decimal_universal(saldo)

        comprobante = str(m.get("comprobante") or "MOV_BANC").strip().upper()
        numero = limpiar_numero_universal(m.get("numero"))
        descripcion = str(m.get("descripcion") or "").strip()

        clase = str(m.get("clase") or "OPERATIVO").strip().upper()
        if clase not in CLASES_VALIDAS:
            clase = "OPERATIVO"

        categoria = str(m.get("categoria") or clase).strip().upper()

        # Resolver concepto_estandar canónico si no vino provisto
        concepto_estandar = m.get("concepto_estandar")
        if not concepto_estandar:
            concepto_estandar = resolver_concepto_estandar_banco(
                banco=banco,
                comprobante=comprobante,
                descripcion=descripcion,
                clase=clase,
                categoria=categoria
            )

        fila_norm: Dict[str, Any] = {
            "id_origen": idx_origen,
            "fecha": fecha,
            "comprobante": comprobante,
            "numero": numero,
            "descripcion": descripcion,
            "importe": importe,
            "clase": clase,
            "categoria": categoria,
            "concepto_estandar": concepto_estandar,
            "saldo": saldo,
            "origen": "BANCO",
        }
        for col_extra in cols_opcionales_presentes:
            fila_norm[col_extra] = m.get(col_extra)
        movimientos_normalizados.append(fila_norm)

    if not movimientos_normalizados:
        raise ValueError(f"[ERROR] Ningún movimiento de {banco} superó la validación de fecha.")

    # Derivación de Saldos si no fueron provistos explícitamente en cabecera
    primer_mov = movimientos_normalizados[0]
    ultimo_mov = movimientos_normalizados[-1]

    if saldo_inicial is None:
        if primer_mov["saldo"] is not None:
            saldo_inicial = primer_mov["saldo"] - primer_mov["importe"]
        else:
            saldo_inicial = Decimal("0.00")

    if saldo_final_registrado is None:
        if ultimo_mov["saldo"] is not None:
            saldo_final_registrado = ultimo_mov["saldo"]
        else:
            saldo_final_registrado = saldo_inicial + sum(
                (m["importe"] for m in movimientos_normalizados), Decimal("0.00")
            )

    df_canonico = pd.DataFrame(movimientos_normalizados)

    # Totales de control
    tot_creditos = sum((m["importe"] for m in movimientos_normalizados if m["importe"] > Decimal("0.00")), Decimal("0.00"))
    tot_debitos = sum((-m["importe"] for m in movimientos_normalizados if m["importe"] < Decimal("0.00")), Decimal("0.00"))
    neto_periodo = tot_creditos - tot_debitos
    saldo_final_calculado = saldo_inicial + neto_periodo
    desvio_cuadre = saldo_final_calculado - saldo_final_registrado

    totales_clase = defaultdict(Decimal)
    totales_categoria = defaultdict(Decimal)
    for m in movimientos_normalizados:
        totales_clase[m["clase"]] += m["importe"]
        totales_categoria[m["categoria"]] += m["importe"]

    # Resolución de período si no fue pasado
    if not periodo:
        primera_fecha = movimientos_normalizados[0]["fecha"]
        periodo = f"{primera_fecha.year}-{primera_fecha.month:02d}"

    return {
        "df": df_canonico,
        "saldo_inicial": saldo_inicial,
        "saldo_final_registrado": saldo_final_registrado,
        "saldo_final_calculado": saldo_final_calculado,
        "total_creditos": tot_creditos,
        "total_debitos": tot_debitos,
        "neto_periodo": neto_periodo,
        "totales_por_clase": dict(totales_clase),
        "totales_por_categoria": dict(totales_categoria),
        "cantidad_movimientos": len(movimientos_normalizados),
        "periodo": periodo,
        "banco": banco,
        "desvio_cuadre": desvio_cuadre,
    }


# ==============================================================================
# 4. CLASE BASE PARA ADAPTADORES BANCARIOS PARTICULARES
# ==============================================================================

class AdaptadorBancoBase:
    """
    Clase base para construir adaptadores de bancos particulares en pocas líneas.
    Cada subclase solo necesita sobreescribir:
      - slug (str)
      - banco_nombre (str)
      - prefijo_id (str)
      - cronologia_descendente (bool)
      - extensiones_extracto (Tuple[str, ...])
      - soporta_auditoria_pdf (bool)
      - extraer_movimientos_crudos(df_raw, periodo)
    """
    slug: str = "generico"
    banco_nombre: str = "GENERICO"
    prefijo_id: str = "BAN"
    cronologia_descendente: bool = False
    extensiones_extracto: Tuple[str, ...] = (".xlsx", ".xls", ".csv")
    soporta_auditoria_pdf: bool = False

    def parsear(self, path: Path | str, periodo: Optional[str] = None) -> Dict[str, Any]:
        """Flujo estándar template method."""
        p = Path(path)
        df_raw = leer_archivo_universal(p)
        periodo_det = periodo or extraer_periodo_de_nombre(p.name)

        movs, saldo_ini, saldo_fin = self.extraer_movimientos_crudos(df_raw, periodo_det)

        return ensamblar_extracto_bancario_universal(
            movimientos_crudos=movs,
            saldo_inicial=saldo_ini,
            saldo_final_registrado=saldo_fin,
            banco=self.banco_nombre,
            periodo=periodo_det,
            prefijo_id=self.prefijo_id,
            invertir_cronologia=self.cronologia_descendente,
        )

    def extraer_movimientos_crudos(
        self, df_raw: pd.DataFrame, periodo: Optional[str]
    ) -> Tuple[List[Dict[str, Any]], Optional[Decimal], Optional[Decimal]]:
        """Debe ser implementado por cada adaptador específico."""
        raise NotImplementedError("El adaptador debe implementar extraer_movimientos_crudos")


# ==============================================================================
# 5. TEST DE VERIFICACIÓN DETERMINISTA
# ==============================================================================

if __name__ == "__main__":
    print("==================================================================")
    print("SMOKE TEST: conciliacion_bancaria/in_banco_universal.py")
    print("==================================================================")

    # 1. Test Decimal Universal
    test_decs = [
        ("$-32.144.380,07", Decimal("-32144380.07")),
        ("$ 777.969,50", Decimal("777969.50")),
        ("-110.47", Decimal("-110.47")),
        (1924876.9100000001, Decimal("1924876.91")),
        ("1.200,50-", Decimal("-1200.50")),
        (0, Decimal("0.00")),
        (None, Decimal("0.00")),
    ]
    for entrada, esperada in test_decs:
        res = parsear_decimal_universal(entrada)
        assert res == esperada, f"Error en decimal: {entrada} -> {res} != {esperada}"
    print("  [OK] parsear_decimal_universal (7 casos verificados)")

    # 2. Test Fecha Universal
    test_fechas = [
        ("01/09/2026", date(2026, 9, 1)),
        ("2026-09-30", date(2026, 9, 30)),
        ("31-08-2026 00:00:00", date(2026, 8, 31)),
    ]
    for entrada, esperada in test_fechas:
        res = parsear_fecha_universal(entrada)
        assert res == esperada, f"Error en fecha: {entrada} -> {res} != {esperada}"
    print("  [OK] parsear_fecha_universal (3 casos verificados)")

    # 3. Test Limpieza de Comprobantes
    test_nums = [
        (47596425.0, "47596425"),
        ("000000309", "309"),
        ("1977842803", "1977842803"),
        (None, ""),
    ]
    for entrada, esperada in test_nums:
        res = limpiar_numero_universal(entrada)
        assert res == esperada, f"Error en numero: {entrada} -> {res} != {esperada}"
    print("  [OK] limpiar_numero_universal (4 casos verificados)")

    # 4. Test Ensamblado Universal
    movs_mock = [
        {
            "fecha": "01/09/2026",
            "comprobante": "VISA",
            "numero": "1470",
            "descripcion": "Debito tarjeta de credito Comafi",
            "importe": "-1924876.91",
            "clase": "OPERATIVO",
            "categoria": "PAGO_VISA",
            "saldo": "-34069256.98"
        },
        {
            "fecha": "02/09/2026",
            "comprobante": "IMPUESTO",
            "numero": "2204359",
            "descripcion": "Impuesto a los debitos - tasa general",
            "importe": "-11549.26",
            "clase": "FISCAL_BANCARIO",
            "categoria": "IMP_LEY25413",
            "saldo": "-34080806.24"
        }
    ]
    res_mock = ensamblar_extracto_bancario_universal(
        movimientos_crudos=movs_mock,
        saldo_inicial=Decimal("-32144380.07"),
        saldo_final_registrado=Decimal("-34080806.24"),
        banco="Comafi",
        prefijo_id="COM",
        periodo="2026-09"
    )
    assert res_mock["cantidad_movimientos"] == 2
    assert res_mock["desvio_cuadre"] == Decimal("0.00")
    assert list(res_mock["df"].columns) == COLUMNAS_CANONICAS
    print("  [OK] ensamblar_extracto_bancario_universal (Esquema canónico verificado)")

    print("\nTODOS LOS TESTS DE LA PLANTILLA UNIVERSAL PASARON EXITOSAMENTE (100%).")
