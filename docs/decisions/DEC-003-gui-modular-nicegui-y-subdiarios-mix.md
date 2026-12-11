# DEC-003 — Interfaz Modular NiceGUI 3.16+ y Vista Mix en Subdiarios IVA

- **Estado:** Aceptada
- **Fecha:** 2026-12-04
- **Alcance:** `app/src/sr_backoffice/gui/`

---

## 1. Contexto

La interfaz gráfica original concentraba ~3.200 líneas (~119 KB) en un único archivo `gui_app.py`, mezclando definición de estado, escaneo del sistema de archivos, ejecución de procesos, encabezados y todas las pestañas de negocio. Además, presentaba referencias visuales a scripts `.bat` y construía widgets a nivel de módulo, lo cual entraba en conflicto con el modelo de ciclo de vida de **NiceGUI 3.16+**.

---

## 2. Decisión

Descomponer el monolito en un subpaquete modular `app/src/sr_backoffice/gui/` con responsabilidades estrictas:

1. **Separación de capas UI:**
   - `app.py`: ensamblador principal, CLI de GUI (`--check`, `--port`, `--host`, `--no-browser`) y función `construir_interfaz()` invocada vía `ui.run(root=construir_interfaz, ...)` (compatible con NiceGUI 3.16+).
   - `state.py`: identidad visual (**SR BackOffice Suite** — *Operaciones, Finanzas & E-Commerce*) y fábrica de estado inicial.
   - `scanners.py`: escaneadores deterministas de insumos y diagnóstico `ejecutar_diagnostico()`.
   - `components/`: componentes transversales (`header.py`, `console.py`, `fs_actions.py`, `config_dialogs.py`).
   - `tabs/`: un archivo dedicado por módulo de negocio (`tab_bancos.py`, `tab_mp.py`, `tab_proveedores.py`, `tab_subdiarios.py`, `tab_analytics.py`, `tab_precios_web.py`, `tab_etiquetas_zpl.py`) más `tab_config.py`, registrados en `TAB_BUILDERS` y ensamblados dinámicamente 1:1 según `modulos.json`.
   - `gui_app.py`: shim mínimo de retrocompatibilidad (`32` líneas).
2. **Decisiones de UX funcional cerradas antes del refactor:**
   - **`Subdiarios IVA` (`tab_subdiarios.py`):** vista unificada *Mix* que agrupa Conciliación Compras/Ventas (con indicador explícito para evolución multi-período futura) junto a la auditoría de Correlatividad de Ventas.
   - **`Analytics E-Com` (`tab_analytics.py`):** priorizar la sub-pestaña de **Contribución Marginal** en primer lugar, seguida por **Análisis de Ingresos**.
3. **Eliminación de referencias `.bat` en la UI:** todas las acciones visibles reflejan operaciones de dominio, no nombres de archivos batch.

---

## 3. Alternativas Consideradas

- **Refactorizar internamente manteniendo un único `gui_app.py`:** descartada por mantener alto acoplamiento y dificultar cambios aislados por módulo.
- **Migrar de NiceGUI a otro framework frontend:** descartada para preservar velocidad de iteración en Python puro y soporte nativo de escritorio (`pywebview`) + navegador local.

---

## 4. Consecuencias

- **Positivas:** cada pestaña se mantiene por debajo de `360` líneas (máximo global del subpaquete: `426` líneas en `scanners.py` sobre `19` archivos actuales); arranque HTTP `200` verificado en pruebas automatizadas; adición o reordenamiento de pestañas gobernado por `modulos.json`.
- **Trade-offs:** al lanzar pruebas HTTP headless de NiceGUI desde `pytest` en un subproceso, es obligatorio depurar variables `PYTEST_*` del entorno hijo (`app/tests/test_gui_check.py`).

---

## 5. Evidencia en Código

- [app/src/sr_backoffice/gui/app.py](../../app/src/sr_backoffice/gui/app.py) — Entrypoint modular y `ui.run(root=construir_interfaz, ...)`.
- [app/src/sr_backoffice/gui/tabs/tab_subdiarios.py](../../app/src/sr_backoffice/gui/tabs/tab_subdiarios.py) — Vista Mix de Subdiarios IVA (Compras/Ventas + Correlatividad).
- [app/src/sr_backoffice/gui/tabs/tab_analytics.py](../../app/src/sr_backoffice/gui/tabs/tab_analytics.py) — Sub-tabs priorizando Contribución Marginal e Ingresos.
- [app/tests/test_gui_check.py](../../app/tests/test_gui_check.py) — Verificación `--check` y arranque HTTP `200` headless.
- Análisis ampliado con métricas antes/después: [Caso de Estudio 01](../case-studies/01-refactor-gui-s2/README.md).
