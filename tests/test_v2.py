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



def test_plan_with_excluded_columns_full_workflow(tmp_path, monkeypatch):
    """Régression du plantage réel : PLAN décrit aussi un identifiant écarté."""
    answers = pd.DataFrame({
        "id_repondant": range(1, 121),
        "Q1": [1, 2, 3] * 40,
        "Q2": ["Oui", "Non"] * 60,
        "Q3": ["A", "B", None] * 40,
    })
    plan = pd.DataFrame({"code": ["[id_repondant]", "1", "[Q1]", "1", "2", "3"],
                         "label": ["", "Identifiant technique", "", "Alpha", "Beta", "Gamma"]})
    study = load_study(workbook(("DATA", answers), ("PLAN", plan)), "fictif.xlsx")
    assert "id_repondant" in study.modalities
    assert "id_repondant" not in study.question_ids
    cfg = blank_config(study)
    assert "id_repondant" not in cfg["codebooks"]
    # Les anciens JSON peuvent contenir le dictionnaire du champ écarté.
    cfg["codebooks"]["id_repondant"] = study.modalities["id_repondant"]
    assert restore_json(study, config_json(study, cfg)) == cfg
    cfg = add_group(study, cfg, "Q1", "Groupe AB", ["Alpha", "Beta"])
    cfg = add_profile(study, cfg, {"name": "Cible", "mode": "AND", "conditions": [
        {"question": "Q1", "values": ["Groupe AB"]},
        {"question": "Q2", "values": ["Oui"]},
    ]})
    cfg = add_derived(study, cfg, {"name": "Dérivée", "mode": "OR", "conditions": [
        {"question": "Q2", "values": ["Oui"]}, {"question": "Q3", "values": ["A"]},
    ]})
    frame, _ = analysis_frame(study, cfg)
    assert len(frame) == 120
    assert (frame["Q1"] == "Groupe AB").sum() == 80
    result = build_table(study, cfg, ["Q2", "Q3"], ["Cible"])
    assert not result.frame.empty
    assert set(result.frame["Cible · base"]) <= {40, 20}
    monkeypatch.setenv("SAE_LOCAL_PERSIST", "1")
    monkeypatch.setenv("SAE_LOCAL_DIR", str(tmp_path))
    save_config(study, cfg)
    assert load_config(study) == cfg
    path = save_result(study, cfg, result)
    assert path in list_results(study)
    assert load_workbook(BytesIO(path.read_bytes()), read_only=True).sheetnames == [
        "Analyse", "Méthode et avertissements", "Configuration"]


def test_category_with_missing_and_exclusion():
    study = make_demo_study()
    study.data["FORMAT"] = ["Pizza", None] * (len(study.data)//2)
    cfg = blank_config(study)
    result = build_table(study, cfg, ["FORMAT"])
    assert result.frame["Total · base"].tolist() == [120]
    cfg = add_exclusion(study, cfg, "FORMAT", [], missing=True)
    assert len(analysis_frame(study, cfg)[0]) == 120



def test_weighted_table_after_cleaning():
    s = make_demo_study()
    s.data["WEIGHT"] = [1.0, 2.0] * (len(s.data)//2)
    s.weight_col = "WEIGHT"
    cfg = add_exclusion(s, blank_config(s), "ACHAT", ["Rarement"])
    result = build_table(s, cfg, ["FORMAT"], weighted=True)
    assert not result.frame.empty
    assert set(result.frame["Total · base"]) == {160}
    assert result.frame["Total · n"].sum() == 160
    assert abs(result.frame["Total · %"].sum() - 100) < .2
    assert result.stats["comparisons"] == 0
