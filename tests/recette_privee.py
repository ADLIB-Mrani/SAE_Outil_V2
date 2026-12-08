"""Recette privée : utiliser les fichiers originaux uniquement sur un poste autorisé.

Exemple :
  python tests/recette_privee.py "Source1_PauseDej.xlsx" "Source2_ObSoCo.xlsx" --structure "Structure fichier.xlsx"
Aucun fichier d'enquête, libellé, modalité ni résultat individuel n'est imprimé.
"""
from pathlib import Path
from io import BytesIO
import argparse
import gc
import os
import sys
import tempfile
import time

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import load_workbook
from sae_v2.importer import load_study, clean_value, normalize, MISSING, SurveyError
from sae_v2.analysis import (
    blank_config, validate_config, add_group, add_profile, add_derived,
    analysis_frame, build_table, config_json, restore_json, export_excel,
    auto_likert_options,
)
from sae_v2.persistence import save_config, load_config, save_result, list_results

def run(path, structure=None):
    start = time.monotonic()
    study = load_study(path.read_bytes(), path.name, structure.read_bytes() if structure else None)
    cfg = blank_config(study)
    validate_config(study, cfg)
    validate_config(study, dict(cfg, codebooks=study.modalities))
    assert len(study.catalog) == len(study.question_ids)
    candidates = []
    for q in study.question_ids:
        values = study.data[q].map(clean_value)
        valid = values.map(lambda v: normalize(v) not in MISSING)
        counts = values[valid].value_counts()
        if 3 <= len(counts) <= 6 and counts.min() >= max(10, len(study.data)*.035) and counts.sum() >= len(study.data)*.8:
            candidates.append((q, counts.index[:2].tolist()))
        if len(candidates) >= 2:
            break
    if len(candidates) < 2:
        raise SurveyError("Pas assez de questions adaptées au scénario de recette automatique.")
    (q, members), (q2, second) = candidates
    cfg = add_group(study, cfg, q, "Groupe recette", members)
    conditions = [{"question": q, "values": ["Groupe recette"]}, {"question": q2, "values": second}]
    cfg = add_profile(study, cfg, {"name": "Profil recette", "mode": "AND", "conditions": conditions})
    cfg = add_derived(study, cfg, {"name": "Variable recette", "mode": "OR", "conditions": conditions})
    frame, _ = analysis_frame(study, cfg)
    a = study.data[q].map(clean_value).isin(members)
    b = study.data[q2].map(clean_value).isin(second)
    mask = a & b
    assert (frame[q] == "Groupe recette").sum() == a.sum()
    assert (frame["Variable recette"] == "Oui").sum() == (a | b).sum()
    questions = [q, q2, "Variable recette"]
    profiles = ["Profil recette"]
    result = build_table(study, cfg, questions, profiles)
    assert not result.frame.empty
    for _, row in result.frame.iterrows():
        values = frame[row["Code"]].astype(object).map(clean_value)
        valid = values.map(lambda v: normalize(v) not in MISSING)
        subtotals = auto_likert_options(values[valid].unique().tolist())
        members = subtotals.get(row["Modalité"], [row["Modalité"]])
        hit = values.isin(members)
        assert row["Total · n"] == int((hit & valid).sum())
        assert row["Profil recette · n"] == int((mask & hit & valid).sum())
        assert row["Profil recette · base"] == int((mask & valid).sum())
        assert abs(row["Total · %"] - 100*row["Total · n"]/row["Total · base"]) <= .051
    cfg["tables"].append({"name": "Recette", "questions": questions, "profiles": profiles})
    assert restore_json(study, config_json(study, cfg)) == cfg
    blob = export_excel(result, cfg, study.fingerprint)
    with BytesIO(blob) as buffer:
        wb = load_workbook(buffer, read_only=True, data_only=True)
        assert wb.sheetnames == ["Analyse", "Méthode et avertissements", "Configuration"]
        assert wb["Analyse"].max_row == len(result.frame) + 3
        wb.close()
    if study.weight_col:
        weighted = build_table(study, cfg, [q, q2], profiles, weighted=True)
        assert not weighted.frame.empty and weighted.stats["weighted"] and weighted.stats["comparisons"] == 0
    with tempfile.TemporaryDirectory() as temp:
        previous = {k: os.environ.get(k) for k in ("SAE_LOCAL_PERSIST", "SAE_LOCAL_DIR")}
        try:
            os.environ["SAE_LOCAL_PERSIST"] = "1"
            os.environ["SAE_LOCAL_DIR"] = temp
            save_config(study, cfg)
            assert load_config(study) == cfg
            saved = save_result(study, cfg, result)
            assert saved in list_results(study)
        finally:
            for k, v in previous.items():
                if v is None:
                    os.environ.pop(k, None)
                else:
                    os.environ[k] = v
    print(f"OK : {len(study.data)} réponses, {len(study.question_ids)} questions ; "
          f"regroupement, cible, variable, tableau, JSON, XLSX et sauvegarde ; {time.monotonic()-start:.1f} s")
    del study, frame, result
    gc.collect()

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source1", type=Path)
    parser.add_argument("source2", type=Path)
    parser.add_argument("--structure", type=Path)
    args = parser.parse_args()
    run(args.source1)
    if args.structure:
        run(args.source1, args.structure)
    run(args.source2)
