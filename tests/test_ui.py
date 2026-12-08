"""Tests de l'interface Streamlit, uniquement sur données fictives."""
from __future__ import annotations

from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


def _app(monkeypatch, public_upload: bool):
    monkeypatch.setenv("SAE_ALLOW_UPLOAD", "1" if public_upload else "0")
    monkeypatch.setenv("SAE_PUBLIC_DEMO", "1" if public_upload else "0")
    monkeypatch.setenv("SAE_LOCAL_PERSIST", "0")
    monkeypatch.setenv("SAE_APPWRITE_SETTINGS", "0")
    from streamlit.testing.v1 import AppTest
    return AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=45).run()


def test_public_interface_and_fictitious_demo(monkeypatch):
    app = _app(monkeypatch, True)
    assert not app.exception
    assert len(app.get("file_uploader")) >= 1
    # Le bouton d'import n'est PLUS dans un st.form bloquant.
    assert app.button(key="import_submit") is not None
    assert 'with st.form("import_excel"' not in (ROOT / "streamlit_app.py").read_text(encoding="utf-8")
    # Le bouton des données fictives doit rester accessible.
    app.button(key="demo_load").click().run()
    assert not app.exception
    assert app.session_state["study"] is not None
    assert len(app.session_state["study"].data) >= 60
    assert app.session_state["config"]["version"] == 2


def test_private_default_no_public_upload(monkeypatch):
    app = _app(monkeypatch, False)
    assert not app.exception
    assert len(app.get("file_uploader")) == 0
    app.button(key="demo_load").click().run()
    assert not app.exception
    assert app.session_state["study"] is not None



def test_v1_navigation_is_kept_with_v2_features(monkeypatch):
    """Parcours V1 en cinq rubriques ; fonctionnalités V2 sans onglets techniques."""
    app = _app(monkeypatch, True)
    assert not app.exception
    nav = app.radio(key="v1_nav")
    assert list(nav.options) == [
        "01  Données & qualité",
        "02  Regroupements",
        "03  Cibles d’analyse",
        "04  Tableaux & tests",
        "05  Sauvegarde",
    ]
    app.button(key="demo_load").click().run()
    assert not app.exception
    assert app.session_state["study"] is not None

    for page in list(nav.options)[1:]:
        app.radio(key="v1_nav").set_value(page).run()
        assert not app.exception, f"Erreur dans la rubrique : {page}"
        assert app.session_state["study"] is not None
    # Retour à l'import : démo toujours chargée, navigation conservée.
    app.radio(key="v1_nav").set_value("01  Données & qualité").run()
    assert not app.exception
    assert app.session_state["study"] is not None
