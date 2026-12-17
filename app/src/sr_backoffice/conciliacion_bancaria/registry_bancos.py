"""
Registro Enchufable y Adaptador Declarativo JSON para Entidades Bancarias.
Módulo: conciliacion_bancaria/registry_bancos.py

Responsabilidad:
- Implementar `AdaptadorBancoPerfil(AdaptadorBancoBase)` para parsear cualquier
  extracto tabular configurado en `bancos.perfiles_extracto.<slug>` sin escribir
  código Python (soportando columna única `importe` o par `debito`/`credito`).
- Mantener el registro enchufable de adaptadores bancarios Python y resolver
  dinámicamente el adaptador y las extensiones válidas para cualquier entidad.
"""

from __future__ import annotations

import copy
import unicodedata
from decimal import Decimal
from typing import Any, Callable, Dict, List, Optional, Tuple, Type, Union

import pandas as pd

from sr_backoffice.core import config_negocio
from sr_backoffice.conciliacion_bancaria.in_banco_universal import (
    AdaptadorBancoBase,
    clasificar_movimiento_estandar,
    limpiar_numero_universal,
    localizar_fila_encabezado,
    parsear_decimal_universal,
    parsear_fecha_universal,
)

AdaptadorFactory = Union[Type[AdaptadorBancoBase], Callable[[], AdaptadorBancoBase]]

_REGISTRO_ADAPTADORES: Dict[str, AdaptadorFactory] = {}
_BUILTINS_CARGADOS: bool = False
_EXTENSIONES_FALLBACK: Tuple[str, ...] = (".xlsx", ".xls", ".csv")


def _normalizar_slug(texto: Any) -> str:
    raw = str(texto or "").strip()
    if not raw:
        return ""
    nfkd = unicodedata.normalize("NFKD", raw)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


def _normalizar_header(texto: Any) -> str:
    raw = str(texto or "").strip().strip('"').strip("\ufeff")
    nfkd = unicodedata.normalize("NFKD", raw)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


def _resolver_columna(
    spec: Any,
    row_headers: List[str],
    *,
    nombre_campo: str,
    obligatorio: bool = False,
) -> Optional[int]:
    """Resuelve un índice de columna por entero o lista/string de encabezados candidatos."""
    if spec is None or spec == "":
        if obligatorio:
            raise ValueError(f"[ERROR PERFIL BANCO] Falta definir la columna obligatoria '{nombre_campo}'.")
        return None
    if isinstance(spec, int):
        if 0 <= spec < len(row_headers):
            return spec
        if obligatorio:
            raise ValueError(
                f"[ERROR PERFIL BANCO] Índice de columna fuera de rango para '{nombre_campo}': {spec}"
            )
        return None

    candidatos = [spec] if isinstance(spec, str) else list(spec)
    cands_norm = [_normalizar_header(c) for c in candidatos if str(c).strip()]

    # 1ª pasada: coincidencia exacta
    for cand in cands_norm:
        for idx, h in enumerate(row_headers):
            if h == cand:
                return idx
    # 2ª pasada: coincidencia por subcadena
    for cand in cands_norm:
        for idx, h in enumerate(row_headers):
            if cand in h:
                return idx

    if obligatorio:
        raise ValueError(
            f"[ERROR PERFIL BANCO] No se encontró la columna '{nombre_campo}' "
            f"(buscando {candidatos}) en encabezados {row_headers}."
        )
    return None


class AdaptadorBancoPerfil(AdaptadorBancoBase):
    """
    Adaptador tabular genérico gobernado 100% por un perfil declarativo JSON en
    `bancos.perfiles_extracto.<slug>`.
    Soporta:
      - Columna única `importe` (positivo crédito, negativo débito)
      - Par separado `debito` / `credito`
      - Cronología ascendente o descendente
      - Fila de encabezado fija o autodetectada por palabras clave
      - Reglas de exclusión de filas, `saldo_es_previo`, `filtrar_por_periodo` y
        `reglas_clasificacion_extra`.
    """

    def __init__(
        self,
        slug: str,
        perfil: Dict[str, Any],
        entidad: Optional[Dict[str, Any]] = None,
    ) -> None:
        self.slug = _normalizar_slug(slug) or "perfil"
        ent = entidad or {}
        self.perfil = copy.deepcopy(perfil or {})
        self.banco_nombre = str(
            ent.get("nombre")
            or self.perfil.get("nombre")
            or self.slug.replace("_", " ").title()
        ).strip()
        self.prefijo_id = str(
            ent.get("prefijo_id")
            or self.perfil.get("prefijo_id")
            or self.slug[:3]
            or "BAN"
        ).strip().upper()
        self.cronologia_descendente = bool(self.perfil.get("cronologia_descendente", False))
        exts_raw = (
            ent.get("extensiones_extracto")
            or self.perfil.get("extensiones_extracto")
            or _EXTENSIONES_FALLBACK
        )
        exts_norm = tuple(
            e if str(e).startswith(".") else f".{e}"
            for e in (str(x).strip().lower() for x in exts_raw)
            if e
        )
        self.extensiones_extracto = exts_norm or _EXTENSIONES_FALLBACK
        self.soporta_auditoria_pdf = bool(
            ent.get("auditoria_pdf", self.perfil.get("auditoria_pdf", False))
        )

    def _detectar_fila_encabezado(self, df_raw: pd.DataFrame) -> int:
        if self.perfil.get("fila_encabezado") is not None:
            return int(self.perfil["fila_encabezado"])

        palabras = self.perfil.get("palabras_encabezado")
        if isinstance(palabras, list) and palabras:
            idx = localizar_fila_encabezado(
                df_raw,
                [str(p) for p in palabras],
                max_filas=int(self.perfil.get("max_filas_encabezado", 25)),
            )
            if idx is None:
                raise ValueError(
                    f"[ERROR PERFIL {self.banco_nombre}] No se localizó la fila de encabezados "
                    f"con palabras clave {palabras}."
                )
            return idx

        cols_cfg = self.perfil.get("columnas", {})
        pistas: List[str] = []
        for campo in ("fecha", "importe", "debito", "credito", "descripcion"):
            spec = cols_cfg.get(campo)
            if isinstance(spec, str) and spec.strip():
                pistas.append(spec.strip())
            elif isinstance(spec, list) and spec:
                pistas.append(str(spec[0]).strip())
            if len(pistas) >= 2:
                break
        if pistas:
            idx = localizar_fila_encabezado(df_raw, pistas, max_filas=25)
            if idx is not None:
                return idx
        return 0

    def extraer_movimientos_crudos(
        self, df_raw: pd.DataFrame, periodo: Optional[str]
    ) -> Tuple[List[Dict[str, Any]], Optional[Decimal], Optional[Decimal]]:
        if df_raw.empty:
            raise ValueError(f"[ERROR PERFIL {self.banco_nombre}] El archivo está vacío.")

        h_idx = self._detectar_fila_encabezado(df_raw)
        row_headers = [_normalizar_header(x) if pd.notna(x) else "" for x in df_raw.iloc[h_idx]]
        cols_cfg = self.perfil.get("columnas", {})
        if not isinstance(cols_cfg, dict):
            raise ValueError(f"[ERROR PERFIL {self.banco_nombre}] Falta la sección 'columnas'.")

        col_fecha = _resolver_columna(
            cols_cfg.get("fecha", ["fecha"]),
            row_headers,
            nombre_campo="fecha",
            obligatorio=True,
        )
        col_desc = _resolver_columna(
            cols_cfg.get("descripcion"),
            row_headers,
            nombre_campo="descripcion",
            obligatorio=False,
        )
        col_num = _resolver_columna(
            cols_cfg.get("numero"),
            row_headers,
            nombre_campo="numero",
            obligatorio=False,
        )
        col_saldo = _resolver_columna(
            cols_cfg.get("saldo"),
            row_headers,
            nombre_campo="saldo",
            obligatorio=False,
        )
        col_causal = _resolver_columna(
            cols_cfg.get("causal"),
            row_headers,
            nombre_campo="causal",
            obligatorio=False,
        )
        col_imp = _resolver_columna(
            cols_cfg.get("importe"),
            row_headers,
            nombre_campo="importe",
            obligatorio=False,
        )
        col_deb = _resolver_columna(
            cols_cfg.get("debito"),
            row_headers,
            nombre_campo="debito",
            obligatorio=False,
        )
        col_cred = _resolver_columna(
            cols_cfg.get("credito"),
            row_headers,
            nombre_campo="credito",
            obligatorio=False,
        )

        if col_imp is None and (col_deb is None or col_cred is None):
            raise ValueError(
                f"[ERROR PERFIL {self.banco_nombre}] Debe definirse 'columnas.importe' "
                f"o el par 'columnas.debito' + 'columnas.credito'."
            )

        ignorar_kws = [
            str(k).strip().lower()
            for k in self.perfil.get("ignorar_filas_contiene", [])
            if str(k).strip()
        ]
        reglas_extra = self.perfil.get("reglas_clasificacion_extra") or []
        filtrar_periodo = bool(self.perfil.get("filtrar_por_periodo", False))
        saldo_es_previo = bool(self.perfil.get("saldo_es_previo", False))

        target_y: Optional[int] = None
        target_m: Optional[int] = None
        if filtrar_periodo and periodo and "-" in periodo:
            partes_p = periodo.split("-")
            target_y, target_m = int(partes_p[0]), int(partes_p[1])

        movs: List[Dict[str, Any]] = []
        saldo_ini: Optional[Decimal] = None
        saldo_fin: Optional[Decimal] = None

        for r in range(h_idx + 1, len(df_raw)):
            row = df_raw.iloc[r]
            fecha = parsear_fecha_universal(row[col_fecha])
            if fecha is None:
                continue

            desc_str = (
                str(row[col_desc]).strip()
                if col_desc is not None and pd.notna(row[col_desc])
                else ""
            )
            if ignorar_kws:
                fila_texto = " ".join(
                    str(v).strip().lower() for v in row if pd.notna(v)
                )
                if any(kw in desc_str.lower() or kw in fila_texto for kw in ignorar_kws):
                    continue

            if filtrar_periodo:
                if target_y is None or target_m is None:
                    target_y, target_m = fecha.year, fecha.month
                if fecha.year < target_y or (fecha.year == target_y and fecha.month < target_m):
                    if self.cronologia_descendente and col_saldo is not None and saldo_ini is None:
                        if pd.notna(row[col_saldo]):
                            saldo_ini = parsear_decimal_universal(row[col_saldo])
                    continue
                if fecha.year > target_y or (fecha.year == target_y and fecha.month > target_m):
                    continue

            if col_imp is not None:
                importe = parsear_decimal_universal(row[col_imp])
            else:
                deb_dec = abs(parsear_decimal_universal(row[col_deb]))
                cred_dec = abs(parsear_decimal_universal(row[col_cred]))
                if cred_dec > Decimal("0.00") and deb_dec == Decimal("0.00"):
                    importe = cred_dec
                elif deb_dec > Decimal("0.00") and cred_dec == Decimal("0.00"):
                    importe = -deb_dec
                else:
                    importe = cred_dec - deb_dec

            saldo_val: Optional[Decimal] = None
            if col_saldo is not None and pd.notna(row[col_saldo]):
                saldo_val = parsear_decimal_universal(row[col_saldo])

            num_val = limpiar_numero_universal(row[col_num]) if col_num is not None else ""
            causal_val = (
                str(row[col_causal]).strip()
                if col_causal is not None and pd.notna(row[col_causal])
                else ""
            )

            clase, categoria, tipo_comp = clasificar_movimiento_estandar(
                desc_str,
                causal=causal_val,
                reglas_extra=reglas_extra,
            )

            movs.append(
                {
                    "fecha": fecha,
                    "comprobante": tipo_comp,
                    "numero": num_val,
                    "descripcion": desc_str,
                    "importe": importe,
                    "clase": clase,
                    "categoria": categoria,
                    "saldo": saldo_val,
                }
            )

        if not movs:
            raise ValueError(
                f"[ERROR PERFIL {self.banco_nombre}] No se encontraron movimientos válidos en el extracto."
            )

        if saldo_es_previo and col_saldo is not None:
            orden_crono = list(reversed(movs)) if self.cronologia_descendente else movs
            if orden_crono[0]["saldo"] is not None:
                saldo_ini = orden_crono[0]["saldo"]
                curr = saldo_ini
                for m in orden_crono:
                    curr += m["importe"]
                    m["saldo"] = curr
                saldo_fin = curr
        elif self.cronologia_descendente:
            if saldo_fin is None and movs[0]["saldo"] is not None:
                saldo_fin = movs[0]["saldo"]
            if saldo_ini is None and movs[-1]["saldo"] is not None:
                saldo_ini = movs[-1]["saldo"] - movs[-1]["importe"]

        return movs, saldo_ini, saldo_fin


# ==============================================================================
# REGISTRO ENCHUFABLE DE ADAPTADORES BANCARIOS
# ==============================================================================

def registrar_adaptador(slug: str, clase_o_factory: AdaptadorFactory) -> None:
    """Registra una clase o factory de adaptador bancario bajo su `slug` normalizado."""
    key = _normalizar_slug(slug)
    if not key:
        raise ValueError("El slug del adaptador bancario no puede estar vacío.")
    _REGISTRO_ADAPTADORES[key] = clase_o_factory


def _asegurar_builtins_cargados() -> None:
    """Carga perezosa de los adaptadores Python built-in (evita imports circulares)."""
    global _BUILTINS_CARGADOS
    if _BUILTINS_CARGADOS:
        return
    _BUILTINS_CARGADOS = True

    from sr_backoffice.conciliacion_bancaria.in_banco_comafi import AdaptadorBancoComafi
    from sr_backoffice.conciliacion_bancaria.in_banco_galicia import AdaptadorBancoGalicia
    from sr_backoffice.conciliacion_bancaria.in_banco_macro import AdaptadorBancoMacro
    from sr_backoffice.conciliacion_bancaria.in_banco_nacion import AdaptadorBancoNacion

    _REGISTRO_ADAPTADORES.setdefault("galicia", AdaptadorBancoGalicia)
    _REGISTRO_ADAPTADORES.setdefault("comafi", AdaptadorBancoComafi)
    _REGISTRO_ADAPTADORES.setdefault("macro", AdaptadorBancoMacro)
    _REGISTRO_ADAPTADORES.setdefault("nacion", AdaptadorBancoNacion)


def _instanciar_adaptador(clase_o_factory: AdaptadorFactory) -> AdaptadorBancoBase:
    inst = clase_o_factory()
    if not isinstance(inst, AdaptadorBancoBase):
        raise TypeError(
            f"El adaptador registrado debe devolver una instancia de AdaptadorBancoBase, "
            f"se recibió {type(inst).__name__}."
        )
    return inst


def obtener_adaptador(banco_o_slug: str) -> AdaptadorBancoBase:
    """
    Resuelve y devuelve una instancia de `AdaptadorBancoBase` para `banco_o_slug`.

    Orden de resolución:
      1. Configuración de entidad en `config_negocio` (`adaptador`: `'perfil'` o slug explícito).
      2. Adaptador Python registrado en `_REGISTRO_ADAPTADORES`.
      3. Perfil tabular declarativo en `bancos.perfiles_extracto`.
    """
    _asegurar_builtins_cargados()

    key = _normalizar_slug(banco_o_slug)
    if not key:
        raise ValueError("Debe especificarse un nombre o slug de banco.")

    entidad = config_negocio.get_banco_entidad(banco_o_slug)
    perfiles = config_negocio.get_bancos_perfiles_extracto()

    slug_efectivo = _normalizar_slug((entidad or {}).get("slug") or key)
    adaptador_cfg = _normalizar_slug((entidad or {}).get("adaptador") or "")

    # 1. Perfil explícito en configuración de entidad
    if adaptador_cfg == "perfil":
        perfil = perfiles.get(slug_efectivo) or perfiles.get(key)
        if not perfil:
            raise ValueError(
                f"[ERROR] La entidad '{slug_efectivo}' declara adaptador='perfil', "
                f"pero no existe `bancos.perfiles_extracto.{slug_efectivo}`."
            )
        return AdaptadorBancoPerfil(slug_efectivo, perfil, entidad=entidad)

    # 2. Adaptador Python explícito o por slug
    for cand in (adaptador_cfg, slug_efectivo, key):
        if cand and cand in _REGISTRO_ADAPTADORES:
            return _instanciar_adaptador(_REGISTRO_ADAPTADORES[cand])

    # 3. Fallback automático a perfil JSON declarativo
    for cand in (slug_efectivo, key):
        if cand and cand in perfiles:
            return AdaptadorBancoPerfil(cand, perfiles[cand], entidad=entidad)

    raise NotImplementedError(
        f"No existe adaptador Python ni perfil JSON registrado para el banco '{banco_o_slug}'."
    )


def obtener_extensiones_banco(banco_o_slug: str) -> Tuple[str, ...]:
    """Retorna las extensiones de extracto válidas para la entidad bancaria."""
    entidad = config_negocio.get_banco_entidad(banco_o_slug)
    if entidad and entidad.get("extensiones_extracto"):
        return tuple(str(e).lower() for e in entidad["extensiones_extracto"])

    try:
        adaptador = obtener_adaptador(banco_o_slug)
        if adaptador.extensiones_extracto:
            return tuple(str(e).lower() for e in adaptador.extensiones_extracto)
    except Exception:
        pass

    return _EXTENSIONES_FALLBACK


def listar_adaptadores(solo_habilitados: bool = True) -> List[Dict[str, Any]]:
    """Lista todas las entidades configuradas indicando su modo de adaptador y disponibilidad."""
    _asegurar_builtins_cargados()
    entidades = config_negocio.get_bancos_entidades(solo_habilitadas=solo_habilitados)
    perfiles = config_negocio.get_bancos_perfiles_extracto()

    resultado: List[Dict[str, Any]] = []
    for ent in entidades:
        slug = ent["slug"]
        adaptador_cfg = ent.get("adaptador", slug)
        disponible = (
            adaptador_cfg in _REGISTRO_ADAPTADORES
            or slug in _REGISTRO_ADAPTADORES
            or slug in perfiles
        )
        resultado.append(
            {
                "slug": slug,
                "nombre": ent.get("nombre", slug.title()),
                "habilitada": bool(ent.get("habilitada", True)),
                "adaptador": adaptador_cfg,
                "prefijo_id": ent.get("prefijo_id", slug[:3].upper()),
                "extensiones_extracto": tuple(ent.get("extensiones_extracto", _EXTENSIONES_FALLBACK)),
                "soporta_auditoria_pdf": bool(ent.get("auditoria_pdf", False)),
                "disponible": disponible,
            }
        )
    return resultado
