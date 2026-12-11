"""
Fixtures compartidas de aislamiento total para la suite `pytest` de SR BackOffice Suite.

Garantía de aislamiento:
- Todo test que use `sandbox_env` redirige `SR_DATA_DIR`, `PROV_ARCHIVE_DIR` y
  `GOLDEN_MASTER_DIR` a subdirectorios efímeros dentro de `tmp_path` y ejecuta
  `paths.recargar_paths()` al inicio y al cierre.
- Nunca se ensucia la carpeta local `datos/` ni el entorno productivo.
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, Iterator

import pytest

from sr_backoffice.core import paths, sync_carpetas


@pytest.fixture()
def sandbox_env(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Iterator[Dict[str, Path]]:
    """Crea un sandbox de datos 100% aislado en `tmp_path` con la estructura de 7 módulos."""
    datos_root = tmp_path / "datos"
    prov_archive = tmp_path / "_archivo_proveedores_tmp"
    golden_dir = tmp_path / "_golden_master_tmp"

    datos_root.mkdir(parents=True, exist_ok=True)
    prov_archive.mkdir(parents=True, exist_ok=True)
    golden_dir.mkdir(parents=True, exist_ok=True)

    monkeypatch.setenv("SR_DATA_DIR", str(datos_root))
    monkeypatch.setenv("PROV_ARCHIVE_DIR", str(prov_archive))
    monkeypatch.setenv("GOLDEN_MASTER_DIR", str(golden_dir))
    paths.recargar_paths()

    sync_carpetas.asegurar_estructura(
        crear_gitkeep=False,
        crear_accesos=False,
    )

    try:
        yield {
            "tmp_path": tmp_path,
            "datos_root": datos_root.resolve(),
            "prov_archive": prov_archive.resolve(),
            "golden_dir": golden_dir.resolve(),
            "examples_dir": paths.DIR_EXAMPLES.resolve(),
        }
    finally:
        monkeypatch.undo()
        paths.recargar_paths()
