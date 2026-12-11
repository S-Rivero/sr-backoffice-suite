# DEC-001 — Almacenamiento Vertical por Módulo y Contrato `modulos.json`

- **Estado:** Aceptada
- **Fecha:** 2026-12-04
- **Alcance:** `app/config/modulos.json`, `core/paths.py`, `core/sync_carpetas.py`, `datos/`

---

## 1. Contexto

En el entorno productivo legacy, los insumos, archivos intermedios y resultados de múltiples procesos administrativos convivían en carpetas horizontales acopladas a nombres físicos y prefijos numéricos fijos. Reordenar o renombrar una carpeta operativa rompía scripts que dependían de rutas absolutas hardcodeadas.

Se necesitaba una organización de datos fácil de navegar para el usuario final en el explorador de archivos, pero completamente desacoplada del código Python.

---

## 2. Decisión

Adoptar un esquema de **almacenamiento vertical por módulo** bajo `datos/<id>_<nombre>` gobernado por un contrato declarativo único (`app/config/modulos.json`):

1. **Clave técnica inmutable (`slug`):** el código Python consulta siempre por `slug` (ej. `conciliacion_bancaria`, `subdiarios_iva`, `analytics_ecommerce`) mediante `get_path(slug, subruta)` en `core/paths.py`.
2. **Atributos mutables declarativos:** el prefijo numérico (`id`), el nombre de carpeta (`nombre`), el orden visual (`orden_gui`), las subcarpetas internas y las `dependencias_lectura` entre módulos se configuran en `modulos.json`.
3. **Sincronización segura en 2 fases:** `core/sync_carpetas.py` escribe un marcador `.module_meta.json` en cada carpeta y aplica cambios de posición (*insert & shift*) o renombre en 2 fases (renombrado temporal intermedio → destino definitivo) para evitar colisiones de nombres en Windows.
4. **Resolución en cascada:** las dependencias de solo-lectura entre módulos se resuelven dinámicamente vía `get_dependencias_modulo(slug)` sin duplicar rutas.

---

## 3. Alternativas Consideradas

- **Mantener carpetas horizontales compartidas (`entrada/`, `intermedio/`, `resultados/`):** descartada porque mezcla dominios heterogéneos y dificulta el aislamiento operativo por módulo.
- **Usar nombres de carpeta como identificador en el código:** descartada porque impide renombrar o reordenar carpetas desde configuración sin refactorizar el código fuente.
- **Renombrado directo en 1 fase:** descartada por fallar ante intercambios de prefijo numérico (ej. mover posición `04` a `02` desplaza `02` y `03` en cascada).

---

## 4. Consecuencias

- **Positivas:** cero rutas hardcodeadas; reordenamiento y renombre seguros de carpetas sin romper importaciones ni dependencias cruzadas; separación clara entre código (`app/`) y datos operativos (`datos/`, ignorado por Git).
- **Trade-offs:** toda carpeta nueva o dependencia entre módulos debe declararse primero en `app/config/modulos.json` y sincronizarse con `python -m sr_backoffice sync --asegurar`.

---

## 5. Evidencia en Código

- [app/config/modulos.json](../../app/config/modulos.json) — Definición declarativa de los 7 módulos, subcarpetas y dependencias de solo-lectura.
- [app/src/sr_backoffice/core/paths.py](../../app/src/sr_backoffice/core/paths.py) — Resolución dinámica por `slug` (`get_module_dir`, `get_path`, `get_dependencias_modulo`, `listar_modulos`).
- [app/src/sr_backoffice/core/sync_carpetas.py](../../app/src/sr_backoffice/core/sync_carpetas.py) — Sincronización en 2 fases (`asegurar_estructura`, `sincronizar_en_disco`, `mover_modulo`, `renombrar_modulo`).
