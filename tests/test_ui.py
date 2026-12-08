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



def test_import_and_full_ui_workflow(monkeypatch, tmp_path):
    """Le vrai bouton d'import, puis création de groupe, cible, tableau et export."""
    from io import BytesIO
    import pandas as pd
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame({"id_repondant": range(120), "Q1": [1, 2, 3] * 40,
                      "Q2": ["Oui", "Non"] * 60}).to_excel(writer, sheet_name="DATA", index=False)
        pd.DataFrame({"code": ["[id_repondant]", "1", "[Q1]", "1", "2", "3"],
                      "label": ["", "Identifiant", "", "Alpha", "Beta", "Gamma"]}).to_excel(writer, sheet_name="PLAN", index=False)
    class Uploaded(BytesIO):
        name = "test.xlsx"
    payload = Uploaded(buffer.getvalue())
    original = st.file_uploader
    def upload(label, *args, **kwargs):
        if label.startswith("Fichier de réponses"):
            return payload
        if label.startswith("Structure du questionnaire"):
            return None
        return original(label, *args, **kwargs)
    monkeypatch.setattr(st, "file_uploader", upload)
    monkeypatch.setenv("SAE_ALLOW_UPLOAD", "1")
    monkeypatch.setenv("SAE_PUBLIC_DEMO", "0")
    monkeypatch.setenv("SAE_LOCAL_PERSIST", "1")
    monkeypatch.setenv("SAE_LOCAL_DIR", str(tmp_path))
    monkeypatch.setenv("SAE_APPWRITE_SETTINGS", "0")
    app = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=60).run()
    def button(label):
        return next(b for b in app.button if b.label == label)
    def nav(index):
        app.radio(key="v1_nav").set_value(app.radio(key="v1_nav").options[index]).run()
        assert not app.exception
    app.button(key="import_submit").click().run()
    assert not app.exception
    assert len(app.session_state["study"].data) == 120
    nav(1)
    app.selectbox(key="group_question").set_value("Q1").run()
    app.multiselect(key="group_values_Q1").set_value(["Alpha", "Beta"])
    next(w for w in app.text_input if w.label == "Nom du nouveau groupe").set_value("AB")
    button("Créer le groupe").click().run()
    assert not app.exception
    assert app.session_state["config"]["groups"]["Q1"]["AB"] == ["Alpha", "Beta"]
    nav(2)
    app.text_input(key="profile_name").set_value("Cible AB")
    app.selectbox(key="profile-question-0").set_value("Q1").run()
    app.multiselect(key="profile-values-0-Q1").set_value(["AB"])
    button("Enregistrer la cible").click().run()
    assert not app.exception
    assert len(app.session_state["config"]["profiles"]) == 1
    nav(3)
    app.multiselect(key="table_questions").set_value(["Q2"])
    app.multiselect(key="table_profiles").set_value(["Cible AB"])
    button("Générer le tableau").click().run()
    assert not app.exception
    result = app.session_state["result"]
    assert result.frame["Total · n"].sum() == 120
    assert result.frame["Cible AB · n"].sum() == 80
    assert len(app.get("download_button")) >= 1
    button("Enregistrer le résultat sur ce poste").click().run()
    assert not app.exception
    assert list((tmp_path / "results").glob("*.xlsx"))
    button("Enregistrer les paramètres de ce tableau").click().run()
    assert not app.exception
    assert app.session_state["config"]["tables"][0]["questions"] == ["Q2"]
    nav(4)
    assert len(app.get("download_button")) >= 2
