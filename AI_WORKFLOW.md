# Flujo de Ingeniería Asistida por IA (`AI_WORKFLOW.md`)

Este documento describe la metodología viva con la que se diseña, mantiene, corrige y evoluciona **SR BackOffice Suite** asistido por agentes de IA. Cubre todo el espectro de trabajo del repositorio: desde correcciones puntuales y nuevas integraciones de negocio hasta refactorizaciones arquitectónicas de gran alcance.

---

## 1. Principios Rectores

1. **Ceremonia proporcional al riesgo:** no todos los cambios requieren el mismo nivel de planificación. Un ajuste puntual se resuelve en minutos; un cambio estructural se diseña antes de tocar una sola línea de código.
2. **Verdad en disco, nunca suposiciones:** toda tarea parte de inspeccionar el código y la configuración real involucrada, sin inventar rutas, firmas ni comportamientos.
3. **Verificación determinista obligatoria:** la palabra del agente nunca sustituye a la evidencia en consola. Todo cambio se valida con compilación, diagnósticos propios del sistema y pruebas automatizadas aisladas.
4. **Revelación progresiva de la documentación:**
   - **Raíz del repositorio:** visión general ([README.md](README.md)), metodología (`AI_WORKFLOW.md`), reglas operativas ([AGENTS.md](AGENTS.md)) e historial ([CHANGELOG.md](CHANGELOG.md)).
   - **Registro de decisiones:** [docs/decisions/](docs/decisions/README.md) con registros buscables `DEC-XXX`.
   - **Casos de estudio:** [docs/case-studies/](docs/case-studies/README.md) como vitrina curada de transformaciones de alto impacto (máximo 2 casos activos).

---

## 2. Ciclo Común y Carriles de Trabajo

Cualquier modificación en el repositorio atraviesa cuatro pasos base:

```text
1. Inspección real del código  ->  2. Alcance proporcional al riesgo  ->  3. Implementación (invariantes)  ->  4. Validación por consola
```

Para evitar tanto la improvisación como la burocracia innecesaria, el flujo se adapta en **tres carriles según el impacto del cambio**:

| Carril | Cuándo aplicarlo | Flujo de sesiones | Nivel / Esfuerzo recomendado | Artefactos requeridos |
| :--- | :--- | :--- | :--- | :--- |
| **Rápido** | Bugfix acotado, ajuste de texto/UI, corrección de un parser o formato Excel. | **1 sesión directa** (inspección mínima → edición → validación). | `Low` / `Medium` (modelo ágil en una sola pasada). | Salida de `pytest` / `gui --check` en verde. Sin `DEC` ni Handoff. |
| **Evolutivo** | Nueva regla contable, alta de un banco/proveedor, nueva opción CLI/GUI o mejora acotada de un módulo. | **1 sesión con mini-plan** (acuerdo breve de alcance → implementación + pruebas). | `Medium` (o `High` puntual si la regla de dominio es compleja). | Pruebas en `app/tests/` (y dataset en `app/examples/` si cambia un pipeline) + nota en `CHANGELOG.md`. |
| **Estructural** | Refactors mayores, nuevas capas de plataforma, cambios en contratos entre módulos o rediseños de UX. | **2 sesiones separadas** (Diseño y Arquitectura → Ejecución Continua). | **Diseño / Planificación:** `High` · **Implementación:** `Medium` *(excepción `High` solo en implementaciones complejas)*. | Plan por bloques `B1..Bn`, Handoff determinista, registro `DEC-XXX` y `CHANGELOG.md`. |

> **Criterio de esfuerzo vs. tamaño:** reservar `High` para razonamiento arquitectónico, trade-offs y planificación; con un Handoff preciso, un ejecutor `Medium` implementa de forma consistente y eficiente. Se admite elevar la implementación a `High` ante alta complejidad técnica, pero si la exigencia surge por **extensión excesiva**, se recomienda **fraccionar** el alcance en fases más acotadas en lugar de ejecutar una corrida monolítica.

---

## 3. Detalle del Carril Estructural (2 Roles / 2 Sesiones)

Cuando un cambio toca múltiples archivos críticos o redefine contratos del sistema, se evita fragmentar el trabajo en múltiples agentes efímeros (que pierden contexto y disparan el costo) y se separa en **dos sesiones limpias**:

```text
[Sesión 1: Diseño y Arquitectura]              [Sesión 2: Ejecución Continua]
  1. Relevamiento acotado (3-6 archivos)         1. Lectura íntegra del plan
  2. Revisión visual previa de decisiones  --->  2. Ejecución secuencial B1..Bn
  3. Partición en 2-4 Bloques Cohesivos          3. Validación determinista local
  4. Emisión de Handoff determinista             4. Reporte de cierre con evidencia
```

### Sesión 1 — Diseño y Arquitectura

- **Relevamiento acotado:** se inspeccionan únicamente los archivos clave involucrados para basar el diseño en el estado real del repositorio.
- **Revisión visual previa de decisiones:** cuando existen múltiples trade-offs (por ejemplo, taxonomía de pestañas, contratos de servicios, precedencia de configuración o cambios de UX), las alternativas se comparan mediante una revisión visual/interactiva previa a la codificación para cerrar decisiones explícitas sin retrabajo.
- **Partición en Bloques Cohesivos (`B1..Bn`):** el alcance se divide en 2 a 4 bloques ordenados con dependencias claras (ej. infraestructura → lógica/UI → pruebas y verificación).
- **Handoff determinista:** fija archivos objetivo, reglas inmutables, comandos exactos de validación y criterio `PASS`.

### Sesión 2 — Ejecución Continua

- **Contexto limpio y caché caliente:** un único agente ejecutor implementa `B1..Bn` de forma secuencial en un solo hilo, preservando coherencia entre módulos y eficiencia de *Prompt Cache*.
- **Cierre verificable:** entrega un reporte estructurado con estado de cada bloque (`PASS`/`FAIL`), inventario de archivos tocados, salidas reales de consola y hallazgos relevantes para la siguiente iteración.

---

## 4. Salvaguardas de Ingeniería

Aplican a **todos los carriles** sin excepción para garantizar seguridad en un sistema administrativo y financiero:

### 4.1 Paridad Golden Master (`$0.00`) sobre datasets sintéticos

- La suite incluye 7 datasets DEMO sintéticos en `app/examples/` (uno por cada módulo operativo) con pares `input/` y `expected/`.
- El motor `app/src/sr_backoffice/core/golden_master.py` y las pruebas E2E (`app/tests/test_examples_demo.py`) verifican que los pipelines mantengan consistencia con tolerancia `$0.00` en importes clave.
- Cualquier ajuste en motores de cálculo, parsers o escritura Excel debe preservar la paridad o actualizar de forma explícita y justificada el dataset de referencia.

### 4.2 Validación determinista por consola

Antes de cerrar cualquier cambio, se ejecutan comandos reproducibles desde la raíz del repositorio:

```powershell
# 1. Compilación de sintaxis del paquete
python -m compileall -q app/src/sr_backoffice

# 2. Diagnóstico determinista de la GUI (imports, rutas y escaneadores sin levantar servidor)
python -m sr_backoffice gui --check

# 3. Suite automatizada aislada en tmp_path
python -m pytest app/tests -v
```

### 4.3 Regla Fail-Fast (Circuit Breaker)

- Si una validación determinista falla, el agente diagnostica y corrige directamente sobre su contexto activo.
- Ante **2 intentos fallidos consecutivos** sobre el mismo bloqueo no previsto, se **detiene de inmediato**, evita parches especulativos y reporta el error exacto junto con el diagnóstico al responsable humano.

### 4.4 Aislamiento estricto de datos reales

- La carpeta `datos/` (datos operativos reales), `.env` y `app/config/entorno.local.json` están bloqueados por `.gitignore`.
- Toda la suite `pytest` corre de forma aislada sobre `tmp_path` (`app/tests/conftest.py`), garantizando que ninguna prueba lea ni modifique archivos productivos.

---

## 5. Gobernanza Viva en el Repositorio

La documentación evoluciona junto con el código siguiendo tres reglas simples:

1. **Decisiones arquitectónicas ([docs/decisions/](docs/decisions/README.md)):**
   - Toda decisión estructural que afecte contratos entre capas, almacenamiento, seguridad, CLI/GUI o arquitectura de módulos se registra como `DEC-XXX-<breve-descripcion>.md` y se enlaza en [docs/decisions/README.md](docs/decisions/README.md).
2. **Historial de cambios ([CHANGELOG.md](CHANGELOG.md)):**
   - Todo cambio relevante (carriles evolutivo y estructural, o fixes visibles) se anota bajo `## [Unreleased]` siguiendo *Keep a Changelog 1.1.0* y *SemVer*. Al publicar un release, se consolida bajo la nueva versión fechada.
3. **Casos de estudio ([docs/case-studies/](docs/case-studies/README.md)):**
   - Se mantiene una vitrina curada de **máximo 2 casos** con métricas verificables de problemas complejos de ingeniería. Un caso nuevo reemplaza al anterior o completa el cupo disponible.

---

## 6. Frontera Público / Privado

Este repositorio contiene únicamente el código fuente estandarizado, la configuración plantilla (`.env.example`, `app/config/entorno.example.json`), los datasets sintéticos de prueba (`app/examples/`) y la documentación de ingeniería sanitizada.

Quedan explícitamente **fuera del repositorio**:
- Datos contables, fiscales, bancarios o comerciales reales (`datos/`).
- Credenciales, variables locales (`.env`, `app/config/entorno.local.json`) y rutas específicas de estaciones de trabajo.
- Herramientas internas de gestión de sesiones, tableros HTML auxiliares de decisión y motores internos de generación de prompts utilizados durante la fase de diseño privado.
