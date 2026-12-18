"""
Tests de diagnóstico, modularidad, higiene y arranque headless HTTP 200 de `sr_backoffice.gui`.
"""

from __future__ import annotations

import os
import re
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import pytest

from datetime import datetime

from sr_backoffice.core.paths import DIR_CONFIG, listar_modulos, recargar_paths
from sr_backoffice.gui import app as gui_main
from sr_backoffice.gui import gui_app, scanners
from sr_backoffice.gui import state as gui_state
from sr_backoffice.gui import tabs as gui_tabs
from sr_backoffice.gui import theme as gui_theme
from sr_backoffice.gui.components.config_dialogs import (
    guardar_override_entorno_local,
    restaurar_override_entorno_local,
)
from sr_backoffice.gui.components.window_win32 import (
    calcular_geometria_inicial,
    hex_a_colorref,
    obtener_ruta_icono_app,
)
from sr_backoffice.gui.tabs import TAB_BUILDERS
from sr_backoffice.services.registry import modulo_disponible


def _obtener_puerto_libre() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def test_gui_catalogo_modulos_canonicos() -> None:
    total = 0
    for entries in gui_main.MODULOS_DESTINO_GUI.values():
        for mod_name, simbolos in entries:
            assert mod_name.startswith("sr_backoffice."), f"Módulo sin prefijo canónico: {mod_name}"
            assert len(simbolos) >= 1
            total += 1
    assert total == 31


def test_gui_ejecutar_diagnostico_pass() -> None:
    rc = gui_main.ejecutar_diagnostico()
    assert rc == 0
    rutas = scanners.resolver_todas_las_rutas_gui()
    if "zpl_entrada" in rutas:
        assert rutas["zpl_entrada"].name == "1_Entrada"
        assert rutas["zpl_resultados"].name == "2_Resultados"
    if "prov_lote_actual" in rutas:
        assert rutas["prov_lote_actual"].parent.name == "2_Resultados"
        assert rutas["prov_pendientes_erp"].parent.name == "2_Resultados"
        assert rutas["prov_duplicados"].parent.name == "3_Revisar"


def test_gui_shim_retrocompatibilidad() -> None:
    assert gui_app.APP_TITLE == "SR BackOffice Suite"
    assert gui_app.APP_SUBTITLE == "Operaciones, Finanzas & E-Commerce"
    assert gui_app.MODULOS_DESTINO_GUI is gui_main.MODULOS_DESTINO_GUI
    assert gui_app.ejecutar_diagnostico is gui_main.ejecutar_diagnostico
    assert gui_app.construir_interfaz is gui_main.construir_interfaz
    assert gui_app.main is gui_main.main


def test_gui_pestanas_dinamicas_1a1_modulos_json() -> None:
    modulos = listar_modulos(orden="gui", solo_habilitados=True)
    slugs_json = [m["slug"] for m in modulos]
    assert len(slugs_json) == 7
    slugs_instalados = [s for s in slugs_json if modulo_disponible(f"sr_backoffice.{s}")]
    assert "etiquetas_zpl" in slugs_instalados
    assert set(slugs_instalados) == set(TAB_BUILDERS.keys())
    for slug in slugs_instalados:
        assert callable(TAB_BUILDERS[slug])


def test_gui_carga_dinamica_sin_modulos_opcionales(monkeypatch: pytest.MonkeyPatch) -> None:
    """Simula un clon limpio con solo Core + etiquetas_zpl sin lanzar ImportError."""
    permitidos = {
        "sr_backoffice.etiquetas_zpl",
        "sr_backoffice.gui.tabs.tab_etiquetas_zpl",
    }
    monkeypatch.setattr(gui_tabs, "modulo_disponible", lambda mod: mod in permitidos)
    monkeypatch.setattr(scanners, "modulo_disponible", lambda mod: mod in permitidos)

    builders = gui_tabs.construir_tab_builders()
    assert list(builders.keys()) == ["etiquetas_zpl"]
    assert callable(builders["etiquetas_zpl"])

    disponibles = scanners.modulos_destino_disponibles()
    assert list(disponibles.keys()) == ["etiquetas_zpl"]


def test_gui_higiene_estatica_sin_bat_ni_rutas_legacy() -> None:
    gui_dir = Path(gui_main.__file__).resolve().parent
    unidad_local = "Z" + r":\\"
    patron = re.compile(r"\(\.bat\)|Dashboard de Conciliaciones|" + unidad_local)
    hallazgos = []
    for py_file in sorted(gui_dir.rglob("*.py")):
        texto = py_file.read_text(encoding="utf-8")
        for idx, linea in enumerate(texto.splitlines(), start=1):
            if patron.search(linea):
                hallazgos.append(f"{py_file.name}:{idx}: {linea.strip()}")
    assert not hallazgos, f"Hallazgos prohibidos en GUI:\n" + "\n".join(hallazgos)


def test_gui_arranque_headless_http_200() -> None:
    port = _obtener_puerto_libre()
    url = f"http://127.0.0.1:{port}/"
    env_limpio = {k: v for k, v in os.environ.items() if not k.startswith("PYTEST_")}
    proc = subprocess.Popen(
        [
            sys.executable,
            "-m",
            "sr_backoffice.gui.app",
            "--port",
            str(port),
            "--no-browser",
            "--host",
            "127.0.0.1",
        ],
        env=env_limpio,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    try:
        deadline = time.monotonic() + 20.0
        status_code = None
        body = ""
        last_err: Exception | None = None
        while time.monotonic() < deadline:
            if proc.poll() is not None:
                out, err = proc.communicate(timeout=5)
                raise AssertionError(
                    f"El servidor GUI terminó prematuramente (rc={proc.returncode}).\nSTDOUT:\n{out}\nSTDERR:\n{err}"
                )
            try:
                with urllib.request.urlopen(url, timeout=2.0) as resp:
                    status_code = resp.status
                    body = resp.read().decode("utf-8", errors="replace")
                    break
            except (urllib.error.URLError, ConnectionError, OSError) as exc:
                last_err = exc
                time.sleep(0.3)

        assert status_code == 200, f"No se obtuvo HTTP 200 en {url} (último error: {last_err})"
        assert "SR BackOffice Suite" in body
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=8)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(timeout=5)


def test_gui_temas_cuatro_paletas_y_default(tmp_path: Path) -> None:
    esperados = {"carbon_emerald", "obsidian_indigo", "slate_violet", "daylight_slate"}
    assert set(gui_theme.THEMES.keys()) == esperados
    assert gui_theme.DEFAULT_THEME_KEY == "carbon_emerald"
    assert gui_theme.THEMES["carbon_emerald"]["is_dark"] is True
    assert gui_theme.THEMES["daylight_slate"]["is_dark"] is False

    tokens_requeridos = {
        "--sr-bg",
        "--sr-surface",
        "--sr-card",
        "--sr-border",
        "--sr-primary",
        "--sr-text",
        "--sr-heading",
        "--sr-muted",
        "--sr-log-bg",
        "--sr-log-text",
    }
    for key, spec in gui_theme.THEMES.items():
        assert tokens_requeridos.issubset(spec["tokens"].keys()), f"Faltan tokens en {key}"
        assert "primary" in spec["quasar"]

    st = gui_state.crear_estado_inicial(config_dir=tmp_path)
    assert st["tema_activo"] == "carbon_emerald"
    assert st["consola_colapsada"] is True
    assert st["sidebar_show_ids"] is False


def test_gui_estado_periodo_mes_anterior_y_desplazamiento() -> None:
    # Mes normal: octubre 2026 -> septiembre 2026
    st_oct = gui_state.crear_estado_inicial(ahora=datetime(2026, 10, 15))
    assert (st_oct["mes"], st_oct["anio"]) == ("09", "2026")

    # Caso borde: enero 2026 -> diciembre 2025
    st_ene = gui_state.crear_estado_inicial(ahora=datetime(2026, 1, 5))
    assert (st_ene["mes"], st_ene["anio"]) == ("12", "2025")

    # Desplazamiento hacia adelante y hacia atrás cruzando año
    assert gui_state.desplazar_periodo(st_ene, 1) == ("01", "2026")
    assert (st_ene["mes"], st_ene["anio"]) == ("01", "2026")

    assert gui_state.desplazar_periodo(st_ene, -2) == ("11", "2025")
    assert (st_ene["mes"], st_ene["anio"]) == ("11", "2025")


def test_gui_preferencias_locales_tema_y_sidebar_aislado(tmp_path: Path) -> None:
    import json

    # Sin archivo previo: fallback a carbon_emerald y sidebar_show_ids=False
    assert gui_theme.obtener_tema_inicial(config_dir=tmp_path) == "carbon_emerald"
    assert gui_theme.cargar_preferencia_local("GUI_SIDEBAR_SHOW_IDS", False, config_dir=tmp_path) is False

    # Pre-poblar una clave previa en entorno.local.json para validar separación de capas
    ent_local = tmp_path / "entorno.local.json"
    ent_local.write_text(json.dumps({"SR_DEMO_MODE": "1"}, indent=2), encoding="utf-8")

    assert gui_theme.guardar_preferencia_local("GUI_THEME", "obsidian_indigo", config_dir=tmp_path) is True
    assert gui_theme.guardar_preferencia_local("GUI_SIDEBAR_SHOW_IDS", True, config_dir=tmp_path) is True

    # Las claves GUI_* se guardan en user_prefs.json; entorno.local.json conserva SR_DEMO_MODE intacto
    user_prefs = tmp_path / "user_prefs.json"
    raw_prefs = json.loads(user_prefs.read_text(encoding="utf-8"))
    raw_ent = json.loads(ent_local.read_text(encoding="utf-8"))
    assert raw_ent["SR_DEMO_MODE"] == "1"
    assert "GUI_THEME" not in raw_ent
    assert raw_prefs["GUI_THEME"] == "obsidian_indigo"
    assert raw_prefs["GUI_SIDEBAR_SHOW_IDS"] is True

    st = gui_state.crear_estado_inicial(config_dir=tmp_path)
    assert st["tema_activo"] == "obsidian_indigo"
    assert st["sidebar_show_ids"] is True
    assert st["consola_colapsada"] is True

    # Tema desconocido hace fallback seguro a carbon_emerald
    gui_theme.guardar_preferencia_local("GUI_THEME", "tema_inexistente", config_dir=tmp_path)
    assert gui_theme.obtener_tema_inicial(config_dir=tmp_path) == "carbon_emerald"


def test_gui_override_entorno_local_guardar_y_restaurar(tmp_path: Path) -> None:
    import json

    ent_local = tmp_path / "entorno.local.json"
    ent_local.write_text(json.dumps({"GUI_THEME": "slate_violet"}, indent=2), encoding="utf-8")

    ruta_guardada = guardar_override_entorno_local(
        "SR_DATA_DIR", "datos_custom", config_dir=tmp_path
    )
    assert ruta_guardada == ent_local
    raw = json.loads(ent_local.read_text(encoding="utf-8"))
    assert raw["SR_DATA_DIR"] == "datos_custom"
    assert raw["GUI_THEME"] == "slate_violet"

    assert restaurar_override_entorno_local("SR_DATA_DIR", config_dir=tmp_path) is True
    raw_after = json.loads(ent_local.read_text(encoding="utf-8"))
    assert "SR_DATA_DIR" not in raw_after
    assert raw_after["GUI_THEME"] == "slate_violet"

    # Restaurar nuevamente cuando no existe devuelve False
    assert restaurar_override_entorno_local("SR_DATA_DIR", config_dir=tmp_path) is False

    # Clave no permitida lanza ValueError
    with pytest.raises(ValueError):
        guardar_override_entorno_local("CLAVE_PROHIBIDA", "x", config_dir=tmp_path)


def test_gui_sidebar_config_defaults_y_saneamiento(tmp_path: Path) -> None:
    import json

    cfg = gui_theme.cargar_config_sidebar(config_dir=tmp_path)
    assert cfg["mode"] == "categorias"
    assert cfg["show_ids"] is False
    assert cfg["orden"] == ["Finanzas & Fiscal", "E-Commerce", "Operaciones"]
    assert len(cfg["orden"]) == 3
    assert cfg["asignacion"]["conciliacion_bancaria"] == "Finanzas & Fiscal"
    assert cfg["asignacion"]["etiquetas_zpl"] == "Operaciones"

    st = gui_state.crear_estado_inicial(config_dir=tmp_path)
    assert st["sidebar_mode"] == "categorias"
    assert st["sidebar_show_ids"] is False
    assert st["sidebar_categorias"]["orden"] == [
        "Finanzas & Fiscal",
        "E-Commerce",
        "Operaciones",
    ]

    # Valores corruptos o inválidos hacen fallback seguro a defaults
    ent_local = tmp_path / "entorno.local.json"
    ent_local.write_text(
        json.dumps(
            {
                "GUI_SIDEBAR_MODE": "modo_desconocido",
                "GUI_SIDEBAR_SHOW_IDS": "no",
                "GUI_SIDEBAR_CATEGORIAS": {"orden": ["", "   "], "asignacion": "invalido"},
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    cfg_saneado = gui_theme.cargar_config_sidebar(config_dir=tmp_path)
    assert cfg_saneado["mode"] == "categorias"
    assert cfg_saneado["show_ids"] is False
    assert cfg_saneado["orden"] == ["Finanzas & Fiscal", "E-Commerce", "Operaciones"]
    assert isinstance(cfg_saneado["asignacion"], dict)
    assert len(cfg_saneado["asignacion"]) == 7


def test_gui_sidebar_config_guardar_renombrar_y_restaurar(tmp_path: Path) -> None:
    import json

    ent_local = tmp_path / "entorno.local.json"
    ent_local.write_text(
        json.dumps(
            {"GUI_THEME": "obsidian_indigo", "SR_DATA_DIR": "datos_custom"},
            indent=2,
        ),
        encoding="utf-8",
    )

    orden_custom = ["Contabilidad", "Ventas Online", "Logística"]
    asig_custom = {
        "conciliacion_bancaria": "Contabilidad",
        "subdiarios_iva": "Contabilidad",
        "facturas_proveedores": "Contabilidad",
        "analytics_ecommerce": "Ventas Online",
        "conciliaciones_mp": "Ventas Online",
        "nivelacion_precios": "Ventas Online",
        # etiquetas_zpl omitido a propósito para verificar fallback "Otros"
    }

    assert (
        gui_theme.guardar_config_sidebar(
            mode="personalizado",
            show_ids=True,
            orden=orden_custom,
            asignacion=asig_custom,
            config_dir=tmp_path,
        )
        is True
    )

    raw = json.loads((tmp_path / "user_prefs.json").read_text(encoding="utf-8"))
    raw_ent = json.loads(ent_local.read_text(encoding="utf-8"))
    assert raw["GUI_THEME"] == "obsidian_indigo"
    assert raw_ent["SR_DATA_DIR"] == "datos_custom"
    assert "GUI_THEME" not in raw_ent
    assert raw["GUI_SIDEBAR_MODE"] == "personalizado"
    assert raw["GUI_SIDEBAR_SHOW_IDS"] is True
    assert raw["GUI_SIDEBAR_CATEGORIAS"]["orden"] == orden_custom
    assert raw["GUI_SIDEBAR_CATEGORIAS"]["asignacion"] == asig_custom

    st = gui_state.crear_estado_inicial(config_dir=tmp_path)
    assert st["sidebar_mode"] == "personalizado"
    assert st["sidebar_show_ids"] is True
    assert st["sidebar_categorias"]["orden"] == orden_custom

    # Validar agrupación en modo personalizado y modo categorías (con fallback Otros)
    mods_gui = listar_modulos(orden="gui", solo_habilitados=True)
    grupos_pers = gui_main._agrupar_modulos_sidebar(
        mods_gui, sidebar_mode="personalizado", sidebar_categorias=st["sidebar_categorias"]
    )
    assert len(grupos_pers) == 1
    assert grupos_pers[0][0] == "Módulos"
    assert [m["slug"] for m in grupos_pers[0][1]] == [
        m["slug"] for m in mods_gui if m["slug"] in TAB_BUILDERS
    ]

    grupos_cats = gui_main._agrupar_modulos_sidebar(
        mods_gui, sidebar_mode="categorias", sidebar_categorias=st["sidebar_categorias"]
    )
    nombres_grupos = [g[0] for g in grupos_cats]
    assert nombres_grupos == ["Contabilidad", "Ventas Online", "Otros"]
    assert [m["slug"] for m in grupos_cats[-1][1]] == ["etiquetas_zpl"]

    # Restaurar categorías sin borrar GUI_THEME ni otras claves
    assert gui_theme.restaurar_categorias_sidebar(config_dir=tmp_path) is True
    raw_after = json.loads((tmp_path / "user_prefs.json").read_text(encoding="utf-8"))
    raw_ent_after = json.loads(ent_local.read_text(encoding="utf-8"))
    assert "GUI_SIDEBAR_CATEGORIAS" not in raw_after
    assert raw_after["GUI_THEME"] == "obsidian_indigo"
    assert raw_ent_after["SR_DATA_DIR"] == "datos_custom"

    cfg_restaurado = gui_theme.cargar_config_sidebar(config_dir=tmp_path)
    assert cfg_restaurado["orden"] == ["Finanzas & Fiscal", "E-Commerce", "Operaciones"]
    assert cfg_restaurado["mode"] == "personalizado"

    # Segunda restauración cuando ya no existe devuelve False
    assert gui_theme.restaurar_categorias_sidebar(config_dir=tmp_path) is False


def test_gui_user_prefs_path_precedencia_aislada(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verifica precedencia de `get_user_prefs_path()`: config_dir > SR_USER_PREFS_FILE > LOCALAPPDATA > fallback."""
    # 1. config_dir explícito gana siempre
    custom_env_file = tmp_path / "override" / "custom_prefs.json"
    monkeypatch.setenv("SR_USER_PREFS_FILE", str(custom_env_file))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "localappdata"))
    assert gui_theme.get_user_prefs_path(config_dir=tmp_path) == tmp_path / "user_prefs.json"

    # 2. SR_USER_PREFS_FILE cuando no se pasa config_dir
    assert gui_theme.get_user_prefs_path() == custom_env_file

    # 3. %LOCALAPPDATA%\sr-backoffice-suite\user_prefs.json cuando no hay SR_USER_PREFS_FILE
    monkeypatch.delenv("SR_USER_PREFS_FILE", raising=False)
    assert (
        gui_theme.get_user_prefs_path()
        == tmp_path / "localappdata" / "sr-backoffice-suite" / "user_prefs.json"
    )

    # 4. Fallback multiplataforma a DIR_CONFIG / user_prefs.local.json sin LOCALAPPDATA
    monkeypatch.delenv("LOCALAPPDATA", raising=False)
    monkeypatch.setattr(gui_theme, "DIR_CONFIG", tmp_path / "cfg_fallback")
    assert (
        gui_theme.get_user_prefs_path()
        == tmp_path / "cfg_fallback" / "user_prefs.local.json"
    )


def test_gui_migracion_automatica_entorno_local_a_user_prefs(tmp_path: Path) -> None:
    """Migra claves GUI_* de entorno.local.json -> user_prefs.json (one-shot) preservando claves de sistema."""
    import json

    ent_local = tmp_path / "entorno.local.json"
    user_prefs = tmp_path / "user_prefs.json"
    ent_local.write_text(
        json.dumps(
            {
                "SR_DATA_DIR": "datos_proyecto",
                "PROV_ARCHIVE_DIR": str(tmp_path / "externo_prov"),
                "SR_DEMO_MODE": "0",
                "GUI_THEME": "slate_violet",
                "GUI_SIDEBAR_MODE": "personalizado",
                "GUI_SIDEBAR_SHOW_IDS": True,
                "GUI_SIDEBAR_CATEGORIAS": {
                    "orden": ["Impuestos", "Ventas"],
                    "asignacion": {"subdiarios_iva": "Impuestos"},
                },
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    assert not user_prefs.exists()

    # Primera lectura dispara migración transparente
    tema = gui_theme.obtener_tema_inicial(config_dir=tmp_path)
    assert tema == "slate_violet"
    assert user_prefs.exists()

    prefs_data = json.loads(user_prefs.read_text(encoding="utf-8"))
    ent_data = json.loads(ent_local.read_text(encoding="utf-8"))

    # Todas las claves GUI_* migraron a user_prefs.json
    assert prefs_data["GUI_THEME"] == "slate_violet"
    assert prefs_data["GUI_SIDEBAR_MODE"] == "personalizado"
    assert prefs_data["GUI_SIDEBAR_SHOW_IDS"] is True
    assert prefs_data["GUI_SIDEBAR_CATEGORIAS"]["orden"] == ["Impuestos", "Ventas"]

    # entorno.local.json quedó limpio de GUI_* pero preservó todas las claves de proyecto
    assert ent_data == {
        "SR_DATA_DIR": "datos_proyecto",
        "PROV_ARCHIVE_DIR": str(tmp_path / "externo_prov"),
        "SR_DEMO_MODE": "0",
    }

    # One-shot: cambios posteriores en user_prefs.json no se pisan aunque reaparezca algo en entorno.local.json
    assert gui_theme.guardar_preferencia_local("GUI_THEME", "daylight_slate", config_dir=tmp_path) is True
    assert gui_theme.obtener_tema_inicial(config_dir=tmp_path) == "daylight_slate"


def test_gui_modulos_orden_personal_sin_tocar_modulos_json(tmp_path: Path) -> None:
    """GUI_MODULOS_ORDEN reordena la sidebar del usuario en user_prefs.json sin modificar modulos.json."""
    import json

    modulos_json_path = DIR_CONFIG / "modulos.json"
    bytes_antes = modulos_json_path.read_bytes()

    mods_gui = listar_modulos(orden="gui", solo_habilitados=True)
    assert len(mods_gui) >= 2
    ultimo_slug = mods_gui[-1]["slug"]

    # Guardar tema previo para verificar preservación al restaurar orden
    assert gui_theme.guardar_preferencia_local("GUI_THEME", "obsidian_indigo", config_dir=tmp_path) is True

    nuevo_mapa = gui_theme.calcular_nuevo_orden_modulos_usuario(
        modulos_base=mods_gui,
        slug_mover=ultimo_slug,
        nuevo_orden=1,
    )
    assert nuevo_mapa[ultimo_slug] == 1
    assert gui_theme.guardar_config_sidebar(modulos_orden=nuevo_mapa, config_dir=tmp_path) is True

    raw_prefs = json.loads((tmp_path / "user_prefs.json").read_text(encoding="utf-8"))
    assert raw_prefs["GUI_MODULOS_ORDEN"] == nuevo_mapa

    st = gui_state.crear_estado_inicial(config_dir=tmp_path)
    assert st["sidebar_modulos_orden"] == nuevo_mapa

    grupos_pers = gui_main._agrupar_modulos_sidebar(
        mods_gui,
        sidebar_mode="personalizado",
        sidebar_categorias=st["sidebar_categorias"],
        modulos_orden=st["sidebar_modulos_orden"],
    )
    assert grupos_pers[0][1][0]["slug"] == ultimo_slug

    # Restaurar orden visual elimina solo GUI_MODULOS_ORDEN
    assert gui_theme.restaurar_orden_modulos_usuario(config_dir=tmp_path) is True
    raw_after = json.loads((tmp_path / "user_prefs.json").read_text(encoding="utf-8"))
    assert "GUI_MODULOS_ORDEN" not in raw_after
    assert raw_after["GUI_THEME"] == "obsidian_indigo"
    assert gui_theme.restaurar_orden_modulos_usuario(config_dir=tmp_path) is False

    # modulos.json permaneció 100% intacto
    assert modulos_json_path.read_bytes() == bytes_antes


def test_gui_check_pass_con_prov_archive_dir_externo(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """`gui --check` devuelve 0 (PASS) aunque PROV_ARCHIVE_DIR apunte fuera de datos/."""
    datos_sandbox = tmp_path / "datos_sandbox"
    datos_sandbox.mkdir(parents=True, exist_ok=True)
    prov_externo = tmp_path / "carpeta_red_externa" / "Proveedores"
    prov_externo.mkdir(parents=True, exist_ok=True)
    golden_externo = tmp_path / "golden_externo"
    golden_externo.mkdir(parents=True, exist_ok=True)

    monkeypatch.setenv("SR_DATA_DIR", str(datos_sandbox))
    monkeypatch.setenv("PROV_ARCHIVE_DIR", str(prov_externo))
    monkeypatch.setenv("GOLDEN_MASTER_DIR", str(golden_externo))
    recargar_paths()
    try:
        rutas_internas = scanners.resolver_rutas_internas_gui()
        rutas_externas = scanners.resolver_rutas_externas_gui()

        assert "prov_archive_dir" not in rutas_internas
        assert "prov_indice" not in rutas_internas
        assert rutas_externas["prov_archive_dir"].resolve() == prov_externo.resolve()
        if "prov_indice" in rutas_externas:
            assert rutas_externas["prov_indice"].resolve().parent == prov_externo.resolve()

        # Todas las rutas internas siguen estrictamente dentro de datos_sandbox
        for clave, ruta in rutas_internas.items():
            ruta.resolve().relative_to(datos_sandbox.resolve())

        rc = scanners.ejecutar_diagnostico()
        assert rc == 0
    finally:
        monkeypatch.undo()
        recargar_paths()


def test_gui_geometria_inicial_responsiva_1366_vs_1920() -> None:
    """Notebooks <= 1440x900 (ej. 1366x768) arrancan maximizados; 1920x1080 arranca en 1440x900."""
    geom_1366 = calcular_geometria_inicial(1366, 768)
    assert geom_1366["maximized"] is True
    assert geom_1366["window_size"] == (1280, 708)

    geom_borde = calcular_geometria_inicial(1440, 900)
    assert geom_borde["maximized"] is True
    assert geom_borde["window_size"] == (1280, 720)

    geom_1920 = calcular_geometria_inicial(1920, 1080)
    assert geom_1920["maximized"] is False
    assert geom_1920["window_size"] == (1440, 900)


def test_gui_hex_a_colorref_win32() -> None:
    """Convierte colores hexadecimales a formato COLORREF Win32 (0x00BBGGRR)."""
    assert hex_a_colorref("#0e1618") == 0x0018160E
    assert hex_a_colorref("10b981") == 0x0081B910
    assert hex_a_colorref("#fff") == 0x00FFFFFF
    assert hex_a_colorref("#000000") == 0x00000000
    assert hex_a_colorref("invalido") is None
    assert hex_a_colorref("#12345") is None


def test_gui_densidad_usuario_persistencia_y_fallback(tmp_path: Path) -> None:
    """Persiste GUI_DENSITY (normal/compact) en user_prefs.json aislado en tmp_path con fallback seguro."""
    import json

    # Default inicial sin archivo previo
    assert gui_theme.cargar_densidad_usuario(config_dir=tmp_path) == "normal"
    st_default = gui_state.crear_estado_inicial(config_dir=tmp_path)
    assert st_default["densidad_ui"] == "normal"

    # Guardar modo compact y verificar user_prefs.json + estado inicial
    assert gui_theme.guardar_densidad_usuario("compact", config_dir=tmp_path) is True
    raw = json.loads((tmp_path / "user_prefs.json").read_text(encoding="utf-8"))
    assert raw["GUI_DENSITY"] == "compact"
    assert gui_theme.cargar_densidad_usuario(config_dir=tmp_path) == "compact"
    assert gui_state.crear_estado_inicial(config_dir=tmp_path)["densidad_ui"] == "compact"

    # Volver a normal
    assert gui_theme.guardar_densidad_usuario("normal", config_dir=tmp_path) is True
    assert gui_theme.cargar_densidad_usuario(config_dir=tmp_path) == "normal"

    # Valor inválido en user_prefs.json hace fallback seguro a normal
    gui_theme.guardar_preferencia_local("GUI_DENSITY", "ultra_gigante", config_dir=tmp_path)
    assert gui_theme.cargar_densidad_usuario(config_dir=tmp_path) == "normal"


def test_gui_icono_sr_existe_y_es_ico_valido() -> None:
    """Verifica la existencia y cabecera binaria ICO de `gui/assets/sr_icon.ico`."""
    icon_path = obtener_ruta_icono_app()
    assert icon_path.name == "sr_icon.ico"
    assert icon_path.exists(), f"Falta el ícono oficial en {icon_path}"
    data = icon_path.read_bytes()
    assert len(data) > 100
    # Cabecera estándar ICO: Reserved=0x0000, Type=0x0001 (ICO)
    assert data[:4] == b"\x00\x00\x01\x00"


def test_asegurar_cwd_seguro_para_pywebview_evita_colision_system(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Si el CWD contiene una subcarpeta `System` (caso C:\\Windows vía UNC), reubica el CWD."""
    dir_peligroso = tmp_path / "fake_windows"
    (dir_peligroso / "System").mkdir(parents=True)
    dir_seguro = tmp_path / "safe_dir"
    dir_seguro.mkdir()

    monkeypatch.chdir(dir_peligroso)
    cambio = gui_main.asegurar_cwd_seguro_para_pywebview(fallback_dir=dir_seguro)
    assert cambio is True
    assert Path.cwd().resolve() == dir_seguro.resolve()

    # En un directorio seguro sin subcarpeta `System`, es no-op
    assert gui_main.asegurar_cwd_seguro_para_pywebview(fallback_dir=tmp_path) is False





