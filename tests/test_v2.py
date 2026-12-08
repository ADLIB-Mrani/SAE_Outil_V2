"""Tests de recette sur enquêtes synthétiques : aucune donnée Sodebo."""
from __future__ import annotations

from io import BytesIO
import json

import pandas as pd
import pytest
from openpyxl import load_workbook

from sae_v2.importer import load_study, make_demo_study, SurveyError
from sae_v2.analysis import (
    blank_config, add_group, add_profile, add_derived, add_exclusion, analysis_frame,
    build_table, export_excel, config_json, restore_json, auto_likert_options,
)
from sae_v2.persistence import save_config, load_config, save_result, list_results


def workbook(*sheets):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as wr:
        for name, data in sheets:
            data.to_excel(wr, sheet_name=name, index=False)
    return out.getvalue()


def source1(values=None):
    rows = 80
    vals = values or ["Oui", "Non"] * 40
    answers = pd.DataFrame({"Q1": vals, "Q2": ["Jeune", "Adulte"] * 40,
                            "id_repondant": range(1, rows + 1)})
    structure = pd.DataFrame({"variable": ["Q1", "Q2"],
                              "libelle": ["Question d'accord", "Tranche d'âge"]})
    plan = pd.DataFrame({"variable": ["Q1", "Q1"], "modalite": ["Oui", "Non"]})
    return workbook(("DATA", answers), ("STRUCTURE", structure), ("PLAN", plan))


def source2():
    n = 80
    coded = {f"Q{i}": [f"Quel est votre comportement {i} pour ce produit alimentaire ?"] +
             (["Oui", "Non"] * (n // 2)) for i in range(1, 13)}
    coded["WEIGHT"] = ["Coefficient de redressement"] + [1.5] * n
    return workbook(("Réponses", pd.DataFrame(coded)))


def test_import_source1_auto_structure():
    s = load_study(source1(), "source1.xlsx")
    assert len(s.data) == 80
    assert s.labels["Q1"] == "Question d'accord"
    assert s.labels["Q2"] == "Tranche d'âge"
    assert "id_repondant" not in s.question_ids
    assert set(s.options("Q1")) == {"Oui", "Non"}


def test_new_answers_reuse_questionnaire_fingerprint():
    s1 = load_study(source1(), "source1.xlsx")
    s2 = load_study(source1(["Non"] * 80), "nouvelle_vague.xlsx")
    assert s1.fingerprint == s2.fingerprint
    assert s1.data["Q1"].tolist() != s2.data["Q1"].tolist()


def test_import_source2_detect_label_row_and_weight():
    s = load_study(source2(), "source2.xlsx")
    assert len(s.data) == 80
    assert len(s.question_ids) == 12
    assert s.labels["Q1"].startswith("Quel est votre comportement")
    assert s.weight_col == "WEIGHT"
    assert all(v in {"Oui", "Non"} for v in s.options("Q1"))


def test_reject_invalid_workbook():
    with pytest.raises(SurveyError):
        load_study(b"not excel", "fichier.xlsx")


def test_demo_and_table():
    s = make_demo_study()
    cfg = blank_config(s)
    result = build_table(s, cfg, ["FORMAT"])
    assert not result.frame.empty
    assert list(result.frame["Modalité"]) == ["Pizza", "Salade", "Sandwich"]
    assert result.frame["Total · n"].sum() == 240
    assert abs(result.frame["Total · %"].sum() - 100.0) < .5


def test_group_and_target_and_derived():
    s = make_demo_study()
    cfg = blank_config(s)
    cfg = add_group(s, cfg, "AGE", "Jeunes", ["18-24", "25-34"])
    p = {"name": "Jeunes", "mode": "AND", "conditions": [
        {"question": "AGE", "values": ["Jeunes"], "negate": False}
    ]}
    cfg = add_profile(s, cfg, p)
    cfg = add_derived(s, cfg, {"name": "EST_JEUNE", "mode": "AND",
                              "conditions": [{"question": "AGE", "values": ["Jeunes"]}]})
    f, lab = analysis_frame(s, cfg)
    assert (f["AGE"] == "Jeunes").sum() == 120
    assert (f["EST_JEUNE"] == "Oui").sum() == 120
    result = build_table(s, cfg, ["FORMAT"], ["Jeunes"])
    assert "Jeunes · n" in result.frame.columns
    assert set(result.frame["Jeunes · base"]) == {120}


def test_likert_subtotals():
    s = make_demo_study()
    result = build_table(s, blank_config(s), ["SATISFACTION"])
    assert "Total d'accord" in result.frame["Modalité"].tolist()
    assert "Total pas d'accord" in result.frame["Modalité"].tolist()
    by_mode = result.frame.set_index("Modalité")
    assert by_mode.loc["Total d'accord", "Total · n"] == 120
    assert by_mode.loc["Total pas d'accord", "Total · n"] == 120


def test_privacy_blocks_whole_question():
    s = make_demo_study()
    s.data.loc[:1, "FORMAT"] = "Produit rare"
    result = build_table(s, blank_config(s), ["FORMAT"])
    assert result.frame.empty
    assert any("masqué" in line for line in result.notes)


def test_weighted_no_inferential_test():
    s = make_demo_study()
    s.data["WEIGHT"] = [1.5] * len(s.data)
    s.weight_col = "WEIGHT"
    cfg = blank_config(s)
    cfg = add_profile(s, cfg, {"name": "Jeunes", "mode": "AND",
                               "conditions": [{"question": "AGE", "values": ["18-24", "25-34"]}]})
    result = build_table(s, cfg, ["FORMAT"], ["Jeunes"], weighted=True)
    assert not result.frame.empty
    assert result.stats["weighted"]
    assert result.stats["comparisons"] == 0


def test_config_bound_to_questionnaire():
    s = make_demo_study()
    cfg = blank_config(s)
    raw = config_json(s, cfg)
    assert restore_json(s, raw) == cfg
    other = make_demo_study()
    other.fingerprint = "z" * 64
    with pytest.raises(SurveyError):
        restore_json(other, raw)


def test_local_persistence_and_excel(tmp_path, monkeypatch):
    monkeypatch.setenv("SAE_LOCAL_PERSIST", "1")
    monkeypatch.setenv("SAE_LOCAL_DIR", str(tmp_path))
    s = make_demo_study()
    cfg = blank_config(s)
    path = save_config(s, cfg)
    assert path is not None and path.exists()
    assert load_config(s) == cfg
    result = build_table(s, cfg, ["FORMAT"])
    file = save_result(s, cfg, result)
    assert file and file.exists()
    assert file in list_results(s)
    out = load_workbook(BytesIO(file.read_bytes()), read_only=True, data_only=True)
    assert "Analyse" in out.sheetnames
    assert "Méthode et avertissements" in out.sheetnames
    assert "Configuration" in out.sheetnames
    assert out["Analyse"]["A3"].value == "Question"
    # Aucune réponse individuelle ni identifiant de l'enquête dans la sortie.
    assert "id_repondant" not in str(file.read_bytes())


def test_no_store_when_disabled(tmp_path, monkeypatch):
    monkeypatch.setenv("SAE_LOCAL_PERSIST", "0")
    monkeypatch.setenv("SAE_LOCAL_DIR", str(tmp_path))
    assert save_config(make_demo_study(), blank_config(make_demo_study())) is None


def test_invalid_profile_conditions_rejected():
    s = make_demo_study()
    with pytest.raises(SurveyError):
        add_profile(s, blank_config(s), {"name": "Vide", "conditions": []})



def test_plan_codebook_and_reuse_without_plan():
    """Format inspiré d'un plan de codes courant, sans données client."""
    answers = pd.DataFrame({
        "Q1": [1, 2] * 40,
        "Q2": ["Jeune", "Adulte"] * 40,
        "id_repondant": range(80),
    })
    structure = pd.DataFrame({"Question": ["Q1", "Q2"],
                              "Titre": ["Sexe déclaré", "Groupe d'âge"],
                              "Nb. rép.": [1, 1]})
    plan = pd.DataFrame({
        "champ": ["[Q1]", "Question fictive", "1", "2"],
        "valeur": ["", "", "Option alpha", "Option beta"],
    })
    original = load_study(workbook(("DATA", answers),
                                   ("STRUCTURE", structure),
                                   ("PLAN", plan)), "etude.xlsx")
    assert original.labels["Q1"] == "Sexe déclaré"
    assert original.modalities["Q1"]["1"] == "Option alpha"
    assert set(original.options("Q1")) == {"Option alpha", "Option beta"}

    # Nouvelles réponses : fichier de données SEUL, sans PLAN ni STRUCTURE.
    new_responses = load_study(workbook(("DATA", answers)), "reponses_mai.xlsx")
    assert original.fingerprint == new_responses.fingerprint
    saved = blank_config(original)
    decoded, _ = analysis_frame(new_responses, saved)
    assert set(decoded["Q1"]) == {"Option alpha", "Option beta"}


def test_no_persistence_of_individual_rows(tmp_path, monkeypatch):
    monkeypatch.setenv("SAE_LOCAL_PERSIST", "1")
    monkeypatch.setenv("SAE_LOCAL_DIR", str(tmp_path))
    survey = make_demo_study()
    survey.data["ID_SECRET"] = [f"PRIVATE-{i}" for i in range(len(survey.data))]
    config = blank_config(survey)
    save_config(survey, config)
    result = build_table(survey, config, ["FORMAT"])
    location = save_result(survey, config, result)
    assert b"PRIVATE-" not in location.read_bytes()



def test_cleaning_exclusions_are_persisted_by_questionnaire():
    study = make_demo_study()
    cfg = add_exclusion(study, blank_config(study), "ACHAT", ["Rarement"])
    cleaned, _ = analysis_frame(study, cfg)
    assert len(cleaned) == 160
    assert len(study.data) == 240
    restored = restore_json(study, config_json(study, cfg))
    assert len(analysis_frame(study, restored)[0]) == 160
    result = build_table(study, restored, ["FORMAT"])
    assert set(result.frame["Total · base"]) == {160}


def test_response_versions_differ_without_changing_questionnaire():
    s1 = load_study(source1(), "etude.xlsx")
    s2 = load_study(source1(["Non"] * 80), "maj.xlsx")
    assert s1.fingerprint == s2.fingerprint
    assert s1.response_id != s2.response_id
