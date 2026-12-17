# Registro de Decisiones Arquitectónicas (`docs/decisions/`)

Este directorio centraliza las decisiones técnicas y arquitectónicas relevantes de **SR BackOffice Suite** en un formato conciso, buscable y trazable contra el código real del repositorio.

---

## Índice de Decisiones

| ID | Título | Estado | Fecha | Archivo |
| :--- | :--- | :--- | :--- | :--- |
| **DEC-001** | Almacenamiento vertical por módulo y contrato declarativo `modulos.json` | Aceptada | 2026-12-04 | [DEC-001-almacenamiento-vertical-y-modulos-json.md](DEC-001-almacenamiento-vertical-y-modulos-json.md) |
| **DEC-002** | Layout estándar `app/src/sr_backoffice/` y red de regresión Golden Master con `pytest` | Aceptada | 2026-12-04 | [DEC-002-paquete-src-y-golden-master-pytest.md](DEC-002-paquete-src-y-golden-master-pytest.md) |
| **DEC-003** | Refactorización de GUI monolítica a arquitectura modular NiceGUI 3.16+ y vista Mix de Subdiarios | Aceptada | 2026-12-04 | [DEC-003-gui-modular-nicegui-y-subdiarios-mix.md](DEC-003-gui-modular-nicegui-y-subdiarios-mix.md) |
| **DEC-004** | Capa de servicios (`TaskRunner`, `ServiceResult`, `registry`) y CLI unificada | Aceptada | 2026-12-04 | [DEC-004-capa-servicios-taskrunner-y-cli.md](DEC-004-capa-servicios-taskrunner-y-cli.md) |
| **DEC-005** | Configuración externa portable con precedencia estricta y panel GUI seguro (*dry-run* + bloqueo) | Aceptada | 2026-12-04 | [DEC-005-config-externa-precedencia-y-panel-seguro.md](DEC-005-config-externa-precedencia-y-panel-seguro.md) |
| **DEC-006** | Configuración declarativa de negocio (`negocio.json`) y publicación incremental | Aceptada | 2026-12-07 | [DEC-006-configuracion-negocio-declarativa-y-publicacion-incremental.md](DEC-006-configuracion-negocio-declarativa-y-publicacion-incremental.md) |
| **DEC-007** | Estructura de carpetas para usuario no técnico (`Propuesta 1`) y sistema técnico aislado | Aceptada | 2026-12-09 | [DEC-007-estructura-carpetas-usuario-no-tecnico-y-sistema-aislado.md](DEC-007-estructura-carpetas-usuario-no-tecnico-y-sistema-aislado.md) |
| **DEC-008** | Rediseño visual NiceGUI, sistema de temas (`--sr-*`) y ergonomía operativa (`v0.2.0`) | Aceptada | 2026-12-11 | [DEC-008-rediseño-visual-nicegui-y-temas.md](DEC-008-rediseño-visual-nicegui-y-temas.md) |
| **DEC-009** | Ingesta modal Drag & Drop, flujo estándar de 3 bloques y fix Win32 Explorer foreground (`v0.2.1`) | Aceptada | 2026-12-15 | [DEC-009-ingesta-modal-drag-drop-y-flujo-tres-bloques.md](DEC-009-ingesta-modal-drag-drop-y-flujo-tres-bloques.md) |
| **DEC-010** | Separación de configuración de usuario (`%LOCALAPPDATA%`) vs sistema (`app/config/`) y fix `gui --check` (`v0.2.3`) | Aceptada | 2026-12-16 | [DEC-010-separacion-config-usuario-y-sistema.md](DEC-010-separacion-config-usuario-y-sistema.md) |
| **DEC-011** | Ventana responsiva `1366×768`, densidad UI (`GUI_DENSITY`) y estilo nativo Win32 + ícono `SR` (`v0.2.4`) | Aceptada | 2026-12-16 | [DEC-011-ventana-responsiva-y-estilo-nativo-win32.md](DEC-011-ventana-responsiva-y-estilo-nativo-win32.md) |
| **DEC-012** | Lock distribuido Multi-PC por módulo (`O_CREAT | O_EXCL`) y sincronización viva en cabecera (`v0.2.5`) | Aceptada | 2026-12-16 | [DEC-012-lock-distribuido-multipc-por-modulo.md](DEC-012-lock-distribuido-multipc-por-modulo.md) |
| **DEC-013** | Conciliación bancaria modular, registro enchufable (`AdaptadorBancoPerfil`) y GUI 100% dinámica (`F1`) | Aceptada | 2026-12-17 | [DEC-013-conciliacion-bancaria-modular-y-dinamica.md](DEC-013-conciliacion-bancaria-modular-y-dinamica.md) |

---

## Convención de Nombres y Creación de Nuevas Decisiones

- **Nomenclatura:** `DEC-XXX-<breve-descripcion-en-kebab-case>.md` (numeración secuencial de 3 dígitos: `DEC-006`, `DEC-007`, etc.).
- **Cuándo crear un `DEC`:** ante cualquier cambio que altere contratos entre capas, esquema de datos/carpetas, invariantes de dominio, seguridad, CLI/GUI o arquitectura de módulos.
- **Actualización obligatoria:** al crear un nuevo archivo `DEC-XXX`, agregar su fila correspondiente en la tabla superior y mencionar el cambio en [CHANGELOG.md](../../CHANGELOG.md).

---

## Plantilla Mínima (`DEC-XXX`)

```markdown
# DEC-XXX — Título Conciso de la Decisión

- **Estado:** Propuesta | Aceptada | Reemplazada por DEC-YYY
- **Fecha:** AAAA-MM-DD
- **Alcance:** Módulo(s) o capa(s) afectadas

## 1. Contexto
Problema técnico u operativo que motiva la decisión y restricciones existentes.

## 2. Decisión
Qué se resolvió implementar y cuál es el contrato resultante.

## 3. Alternativas Consideradas
Opciones evaluadas y por qué se descartaron.

## 4. Consecuencias
Beneficios obtenidos, trade-offs aceptados y reglas a respetar a futuro.

## 5. Evidencia en Código
Rutas relativas reales dentro del repositorio donde vive la implementación.
```
