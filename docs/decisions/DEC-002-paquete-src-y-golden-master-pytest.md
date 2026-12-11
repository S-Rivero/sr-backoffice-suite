# DEC-002 — Paquete Estándar `app/src/sr_backoffice/` y Red Golden Master con `pytest`

- **Estado:** Aceptada
- **Fecha:** 2026-12-04
- **Alcance:** `app/pyproject.toml`, `app/src/sr_backoffice/`, `app/examples/`, `app/tests/`

---

## 1. Contexto

Los motores de negocio nacieron como scripts independientes con prefijos de módulo en una carpeta plana. Ese esquema dificultaba las importaciones limpias, el empaquetado estándar, la ejecución reproducible en entornos portables y la verificación automática de regresión antes de refactorizar.

---

## 2. Decisión

1. **Empaquetado estándar con layout `src/`:**
   - Consolidar los 7 módulos de negocio, `core/`, `services/` y `gui/` dentro de `app/src/sr_backoffice/` (`116` archivos `.py` actuales), declarados en `app/pyproject.toml` bajo el paquete `sr-backoffice-suite`.
   - Mantener compatibilidad dual: instalación editable (`pip install --no-deps -e ./app`) y ejecución directa mediante `PYTHONPATH=app/src` para entornos Windows con Python Portable sin conexión.
2. **Red de regresión determinista aislada (`pytest` + Golden Master `$0.00`):**
   - Incorporar 7 datasets DEMO sintéticos y anonimizados en `app/examples/` (uno por módulo), cada uno con carpetas `input/` y `expected/`.
   - Validar paridad contable exacta (`$0.00`) mediante `core/golden_master.py` y una suite `pytest` (`app/tests/`) que opera 100% sobre `tmp_path` sin leer ni escribir en `datos/`.

---

## 3. Alternativas Consideradas

- **Mantener scripts planos con manipulación de `sys.path` en cada archivo:** descartada por generar fragilidad en imports relativos y bloquear la instalación como paquete Python estándar.
- **Testear contra muestras recortadas de archivos reales en `datos/`:** descartada por riesgo de exposición de datos sensibles y falta de reproducibilidad en clones limpios del repositorio.

---

## 4. Consecuencias

- **Positivas:** cualquier cambio en motores, rutas, servicios o GUI se verifica en segundos con `python -m pytest app/tests -v` (`50/50` tests pasando de forma aislada); el repositorio es auto-contenido y reproducible en máquinas nuevas.
- **Trade-offs:** cualquier modificación intencional en la estructura de un reporte de salida requiere actualizar de manera controlada su referencia `expected/` en `app/examples/` y justificar la diferencia.

---

## 5. Evidencia en Código

- [app/pyproject.toml](../../app/pyproject.toml) — Configuración de `setuptools`, entrypoints `sr-backoffice` / `sr-backoffice-gui` y sección `tool.pytest.ini_options`.
- [app/src/sr_backoffice/core/golden_master.py](../../app/src/sr_backoffice/core/golden_master.py) — Motor de comparación y auditoría de paridad `$0.00`.
- [app/tests/conftest.py](../../app/tests/conftest.py) — Fixtures de aislamiento completo sobre `tmp_path`.
- [app/tests/test_examples_demo.py](../../app/tests/test_examples_demo.py) — Pruebas E2E de los 7 datasets sintéticos de `app/examples/`.
- [app/tests/test_core.py](../../app/tests/test_core.py) — Pruebas unitarias de `core/` (rutas, `Decimal`, sincronización y utilidades).
