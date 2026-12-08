"""Profils, regroupements, variables dérivées et tableaux d'enquêtes.

Pas de stockage serveur, pas d'inférence automatique des conclusions causales.
La significativité sur données pondérées n'est PAS calculée sans plan d'enquête.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from math import sqrt
from typing import Any
import json
import re

import numpy as np
import pandas as pd
from scipy.stats import chi2_contingency, fisher_exact
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .importer import Study, SurveyError, clean_value, normalize, MISSING

K_MIN = 10
VERSION = 2


def blank_config(study: Study) -> dict:
    return {"version": VERSION, "questionnaire": study.fingerprint,
            "groups": {}, "profiles": [], "derived": [], "tables": [],
            "exclusions": [], "codebooks": {
                key: dict(mapping) for key, mapping in study.modalities.items()
                if key in study.question_ids and mapping
            }}


def validate_config(study: Study, cfg: dict) -> dict:
    if not isinstance(cfg, dict) or cfg.get("version") != VERSION:
        raise SurveyError("Configuration V2 absente ou incompatible.")
    if cfg.get("questionnaire") != study.fingerprint:
        raise SurveyError("Cette configuration appartient à un autre questionnaire.")
    codebooks = cfg.get("codebooks", {})
    if not isinstance(codebooks, dict):
        raise SurveyError("Dictionnaire de modalités invalide.")
    for key, mapping in codebooks.items():
        # Un PLAN peut documenter aussi des champs exclus de l'analyse.
        # Ils restent des colonnes connues, mais ne sont jamais analysés.
        if key not in study.data.columns or not isinstance(mapping, dict) or len(mapping) > 500:
            raise SurveyError("Dictionnaire de modalités associé à une question inconnue.")
        if any(not isinstance(k, str) or not isinstance(v, str) or len(v) > 500 for k, v in mapping.items()):
            raise SurveyError("Code de modalité invalide.")
    exclusions = cfg.get("exclusions", [])
    if not isinstance(exclusions, list) or len(exclusions) > 100:
        raise SurveyError("Règles de nettoyage invalides.")
    for rule in exclusions:
        if not isinstance(rule, dict) or rule.get("question") not in study.question_ids:
            raise SurveyError("Règle de nettoyage sur une question inconnue.")
        if not isinstance(rule.get("values", []), list) or not all(isinstance(x, str) for x in rule["values"]):
            raise SurveyError("Modalités de nettoyage invalides.")
        if not rule.get("missing", False) and not rule["values"]:
            raise SurveyError("Règle de nettoyage sans valeur ni non-réponse.")
    groups = cfg.get("groups", {})
    if not isinstance(groups, dict) or len(groups) > 100:
        raise SurveyError("Groupes invalides.")
    for question, named in groups.items():
        if question not in study.question_ids or not isinstance(named, dict):
            raise SurveyError("Un regroupement référence une question inconnue.")
        consumed = set()
        for name, vals in named.items():
            if not isinstance(name, str) or not name.strip() or len(name) > 80:
                raise SurveyError("Nom de groupe invalide.")
            if not isinstance(vals, list) or not vals or not all(isinstance(v, str) for v in vals):
                raise SurveyError("Modalités de regroupement invalides.")
            if consumed.intersection(vals):
                raise SurveyError("Une modalité ne peut appartenir à deux regroupements.")
            consumed.update(vals)
    derived = cfg.get("derived", [])
    if not isinstance(derived, list) or len(derived) > 50:
        raise SurveyError("Variables calculées invalides.")
    seen_derived = set()
    for d in derived:
        if not isinstance(d, dict) or not isinstance(d.get("name"), str):
            raise SurveyError("Variable calculée invalide.")
        name = d["name"].strip()
        if not name or len(name) > 80 or name in seen_derived or name in study.question_ids:
            raise SurveyError("Nom de variable calculée déjà utilisé ou invalide.")
        seen_derived.add(name)
        _check_criteria(d, set(study.question_ids))
    profiles = cfg.get("profiles", [])
    if not isinstance(profiles, list) or len(profiles) > 30:
        raise SurveyError("Profils invalides.")
    names = set()
    for p in profiles:
        if not isinstance(p, dict) or not isinstance(p.get("name"), str):
            raise SurveyError("Profil invalide.")
        if not p["name"].strip() or len(p["name"]) > 80 or p["name"] in names or p["name"].strip().casefold() == "total":
            raise SurveyError("Nom de profil invalide ou dupliqué.")
        names.add(p["name"])
        _check_criteria(p, set(study.question_ids) | seen_derived)
    tables = cfg.get("tables", [])
    if not isinstance(tables, list) or len(tables) > 100:
        raise SurveyError("Tableaux sauvegardés invalides.")
    for t in tables:
        if not isinstance(t, dict) or not isinstance(t.get("name"), str):
            raise SurveyError("Tableau invalide.")
        qs = t.get("questions", [])
        ps = t.get("profiles", [])
        if not isinstance(qs, list) or not qs or len(qs) > 80 or any(q not in set(study.question_ids) | seen_derived for q in qs):
            raise SurveyError("Un tableau référence une question inconnue.")
        if not isinstance(ps, list) or any(p not in names for p in ps):
            raise SurveyError("Un tableau référence un profil inconnu.")
    return cfg


def _check_criteria(obj: dict, available: set) -> None:
    if obj.get("mode", "AND") not in {"AND", "OR"}:
        raise SurveyError("La combinaison doit être ET ou OU.")
    conditions = obj.get("conditions")
    if not isinstance(conditions, list) or not 1 <= len(conditions) <= 12:
        raise SurveyError("Choisissez entre 1 et 12 conditions.")
    for c in conditions:
        if not isinstance(c, dict) or c.get("question") not in available:
            raise SurveyError("Condition faisant référence à une question inconnue.")
        if not isinstance(c.get("values"), list) or not c["values"] or not all(isinstance(v, str) for v in c["values"]):
            raise SurveyError("Condition sans modalité valide.")
        if "negate" in c and not isinstance(c["negate"], bool):
            raise SurveyError("Exclusion de condition invalide.")


def _criterion_mask(frame: pd.DataFrame, item: dict) -> pd.Series:
    masks = []
    for c in item["conditions"]:
        m = frame[c["question"]].isin(c["values"])
        masks.append(~m if c.get("negate", False) else m)
    mask = masks[0].copy()
    for next_mask in masks[1:]:
        mask = mask & next_mask if item.get("mode", "AND") == "AND" else mask | next_mask
    return mask.fillna(False)


def analysis_frame(study: Study, cfg: dict) -> tuple[pd.DataFrame, dict[str, str]]:
    validate_config(study, cfg)
    # Construire une seule fois les séries catégorielles, sans copie complète
    # de la base ni fragmentation du DataFrame par affectations successives.
    df = pd.DataFrame({
        c: study.data[c].map(clean_value).astype("category")
        for c in study.question_ids
    }, index=study.data.index)
    for c in study.question_ids:
        if c not in study.modalities:
            codes = cfg.get("codebooks", {}).get(c, {})
            if codes:
                df[c] = df[c].map(lambda v, mapping=codes: mapping.get(v, v)).astype("category")
    # La suppression de répondants est explicite et reproductible.
    for rule in cfg.get("exclusions", []):
        series = df[rule["question"]].astype(object).map(clean_value)
        remove = series.isin(rule.get("values", []))
        if rule.get("missing", False):
            remove = remove | series.map(lambda v: normalize(v) in MISSING)
        df = df.loc[~remove]
    for question, named in cfg["groups"].items():
        reverse = {value: name for name, values in named.items() for value in values}
        df[question] = df[question].map(lambda v: reverse.get(v, v)).astype("category")
    labels = dict(study.labels)
    for derived in cfg["derived"]:
        df[derived["name"]] = np.where(_criterion_mask(df, derived), "Oui", "Non")
        labels[derived["name"]] = derived["name"]
    return df, labels


def add_exclusion(study: Study, cfg: dict, question: str,
                  values: list[str], missing: bool = False) -> dict:
    candidate = json.loads(json.dumps(cfg, ensure_ascii=False))
    candidate.setdefault("exclusions", []).append({
        "question": question, "values": values, "missing": bool(missing)
    })
    validate_config(study, candidate)
    return candidate


def add_group(study: Study, cfg: dict, question: str, name: str, values: list[str]) -> dict:
    candidate = json.loads(json.dumps(cfg, ensure_ascii=False))
    if question not in study.question_ids:
        raise SurveyError("Question inconnue.")
    if name in candidate["groups"].get(question, {}):
        raise SurveyError("Un groupe de ce nom existe déjà.")
    candidate["groups"].setdefault(question, {})[name] = values
    validate_config(study, candidate)
    return candidate


def add_profile(study: Study, cfg: dict, profile: dict) -> dict:
    candidate = json.loads(json.dumps(cfg, ensure_ascii=False))
    candidate["profiles"].append(profile)
    validate_config(study, candidate)
    return candidate


def add_derived(study: Study, cfg: dict, derived: dict) -> dict:
    candidate = json.loads(json.dumps(cfg, ensure_ascii=False))
    candidate["derived"].append(derived)
    validate_config(study, candidate)
    return candidate


def auto_likert_options(values: list[str]) -> dict[str, list[str]]:
    """Sous-totaux créés seulement si au moins 3 libellés sur l'échelle 4 points."""
    agree, disagree, recognized = [], [], 0
    for v in values:
        s = normalize(v).replace("’", "'")
        if s.startswith(("tout a fait d'accord", "plutot d'accord")):
            agree.append(v)
            recognized += 1
        elif s.startswith(("plutot pas d'accord", "pas du tout d'accord")):
            disagree.append(v)
            recognized += 1
    if recognized >= 3 and agree and disagree:
        return {"Total d'accord": agree, "Total pas d'accord": disagree}
    return {}


def _row_key(q: str, mod: str) -> str:
    return json.dumps([q, mod], ensure_ascii=False)


@dataclass
class TableResult:
    title: str
    frame: pd.DataFrame
    notes: list[str] = field(default_factory=list)
    legend: list[str] = field(default_factory=list)
    stats: dict[str, Any] = field(default_factory=dict)


def _holm(items: list[tuple[int, str, float, str]]) -> list[tuple[int, str, float, str]]:
    """Renvoie les p-valeurs corrigées de Holm pour toutes les comparaisons."""
    ordered = sorted(items, key=lambda it: it[2])
    n = len(ordered)
    last = 0.0
    corrected = []
    for position, (row_idx, label, p, direction) in enumerate(ordered):
        last = max(last, min(1.0, (n-position)*p))
        corrected.append((row_idx, label, last, direction))
    return corrected


def build_table(
    study: Study, cfg: dict, questions: list[str], profiles: list[str] | None = None,
    title: str = "Tableau d'analyse", weighted: bool = False, alpha: float = .05,
    min_cell: int = K_MIN,
) -> TableResult:
    if not 0 < alpha < 1:
        raise SurveyError("Le seuil alpha doit être entre 0 et 1.")
    if not isinstance(min_cell, int) or min_cell < K_MIN:
        raise SurveyError("Le seuil de confidentialité doit être au moins 10.")
    frame, labels = analysis_frame(study, cfg)
    if not questions or len(questions) > 80 or any(q not in frame.columns for q in questions):
        raise SurveyError("Sélectionnez 1 à 80 questions connues.")
    known = {p["name"]: p for p in cfg["profiles"]}
    profiles = profiles or []
    if any(p not in known for p in profiles):
        raise SurveyError("Profil inconnu.")
    if len(profiles) > 12:
        raise SurveyError("Maximum de 12 profils par tableau.")
    weighted = bool(weighted and study.weight_col)
    if weighted:
        weights = pd.to_numeric(study.data.loc[frame.index, study.weight_col], errors="coerce")
        if weights.isna().any() or (weights < 0).any() or weights.sum() <= 0:
            raise SurveyError("Pondérations invalides.")
    else:
        weights = pd.Series(1.0, index=frame.index)

    masks = {"Total": pd.Series(True, index=frame.index)}
    for name in profiles:
        masks[name] = _criterion_mask(frame, known[name])
    records: list[dict] = []
    warnings = []
    pending: list[tuple[int, str, float, str]] = []
    tested = 0
    for q in questions:
        series = frame[q].astype(object).map(clean_value)
        valid = series.map(lambda v: normalize(v) not in MISSING)
        values = sorted(series.loc[valid].unique().tolist())
        if not values:
            warnings.append(f"{labels[q]} : aucune réponse exploitable.")
            continue
        totals = auto_likert_options(values)
        bases = {name: int((mask & valid).sum()) for name, mask in masks.items()}
        if min(bases.values()) < min_cell:
            warnings.append(f"{labels[q]} : tableau masqué (un profil comporte moins de {min_cell} réponses valides).")
            continue
        if min(bases.values()) < 30:
            warnings.append(f"{labels[q]} : base inférieure à 30, interpréter avec prudence.")
        # Confidentialité : masquer la QUESTION ENTIÈRE, marges incluses, si une cellule a 1..k-1.
        hidden = False
        for mods in [[v] for v in values] + list(totals.values()):
            for name, mask in masks.items():
                number = int((mask & valid & series.isin(mods)).sum())
                if 0 < number < min_cell:
                    hidden = True
                    break
            if hidden:
                break
        if hidden:
            warnings.append(f"{labels[q]} : tableau masqué (cellule de moins de {min_cell} répondants).")
            continue
        group_rows = [(v, [v]) for v in values] + list(totals.items())
        for mod, members in group_rows:
            row = {"Question": labels[q], "Code": q, "Modalité": mod}
            for name, mask in masks.items():
                base_mask = mask & valid
                true_mask = base_mask & series.isin(members)
                n = int(true_mask.sum())
                denom = float(weights.loc[base_mask].sum())
                percentage = float(weights.loc[true_mask].sum()) / denom * 100 if denom else 0
                row[f"{name} · n"] = n
                row[f"{name} · %"] = round(percentage, 1)
                row[f"{name} · base"] = bases[name]
                if name != "Total":
                    row[f"{name} · sig"] = ""
                    if not weighted and mod in values:
                        complement = ~mask & valid
                        n_other = int(complement.sum())
                        hit_other = int((complement & series.eq(mod)).sum())
                        if bases[name] >= min_cell and n_other >= min_cell:
                            table = np.array([[n, bases[name]-n], [hit_other, n_other-hit_other]])
                            if table.min() >= 0 and table.sum() and table.shape == (2,2):
                                try:
                                    _, _, _, expected = chi2_contingency(table, correction=False)
                                    if (expected < 5).any():
                                        _, p = fisher_exact(table)
                                    else:
                                        _, p, _, _ = chi2_contingency(table, correction=False)
                                    pending.append((len(records), name, float(p),
                                                    "▲" if n/bases[name] > hit_other/n_other else "▼"))
                                except ValueError:
                                    pass
            records.append(row)
        if totals:
            warnings.append(f"{labels[q]} : sous-totaux Likert créés automatiquement.")
    if not records:
        return TableResult(title, pd.DataFrame(columns=["Question", "Code", "Modalité"]),
                           warnings + ["Aucun tableau diffusible avec les effectifs actuels."],
                           ["Seuil de confidentialité : les questions à petits effectifs sont entièrement masquées."])
    for rowid, name, adj_p, symbol in _holm(pending):
        tested += 1
        if adj_p < alpha:
            records[rowid][f"{name} · sig"] = symbol
    table = pd.DataFrame(records)
    return TableResult(
        title, table,
        warnings,
        [
            f"Effectif brut : n ; pourcentage {'pondéré' if weighted else 'non pondéré'} parmi les réponses valides de chaque profil.",
            "Total d'accord / Total pas d'accord calculés uniquement sur les échelles Likert reconnues.",
            f"Sig. ▲/▼ : profil supérieur/inférieur à son complément, p ajustée de Holm sur {tested} comparaisons, α={alpha:g}."
            if not weighted and tested else "Significativité non calculée : données pondérées ou comparaisons insuffisantes.",
            f"Protection : bloc entier masqué si une cellule brute non nulle contient moins de {min_cell} personnes.",
            "Aucune conclusion causale. En cas de redressement ou plan complexe, définir les tests inférentiels avec un statisticien.",
        ],
        {"comparisons": tested, "weighted": weighted, "questions_requested": len(questions),
         "questions_displayed": len(set(table["Code"].tolist())), "response_id": study.response_id},
    )


def config_json(study: Study, cfg: dict) -> bytes:
    validate_config(study, cfg)
    return json.dumps(cfg, ensure_ascii=False, indent=2).encode("utf-8")


def restore_json(study: Study, blob: bytes) -> dict:
    if len(blob) > 2_000_000:
        raise SurveyError("Configuration trop volumineuse.")
    try:
        cfg = json.loads(blob.decode("utf-8"))
    except (ValueError, UnicodeDecodeError) as exc:
        raise SurveyError("Fichier de configuration JSON invalide.") from exc
    return validate_config(study, cfg)


def _safe_excel(value: Any):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@", "\t", "\r")):
        return "'" + value
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating,)):
        return float(value)
    if pd.isna(value):
        return None
    return value


def export_excel(result: TableResult, cfg: dict, questionnaire_id: str) -> bytes:
    """Export agrégé exclusivement : aucune réponse individuelle dans ce classeur."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Analyse"
    ws.append([_safe_excel(result.title)])
    ws.append([])
    columns = list(result.frame.columns)
    ws.append([_safe_excel(c) for c in columns])
    for row in result.frame.itertuples(index=False, name=None):
        ws.append([_safe_excel(v) for v in row])
    header_fill = PatternFill("solid", fgColor="0B3760")
    for cell in ws[3]:
        cell.fill = header_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(wrap_text=True)
    for i, col in enumerate(columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(43, max(14, len(col)+3))
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(columns))}{max(3,ws.max_row)}"
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            if isinstance(cell.value, (float, np.floating)) and columns[cell.column-1].endswith("· %"):
                cell.number_format = '0.0"%"'
            if isinstance(cell.value, str) and cell.value in ("▲", "▼"):
                cell.font = Font(bold=True, color="15803D" if cell.value == "▲" else "C2410C")
    notes = wb.create_sheet("Méthode et avertissements")
    for line in ["Outil d'étude V2", "Document agrégé, sans réponses individuelles.", "Questionnaire (empreinte) : " + questionnaire_id,
                 "Vague de réponses (empreinte) : " + result.stats.get("response_id", ""),
                 *result.legend, *result.notes]:
        notes.append([_safe_excel(line)])
    notes.column_dimensions["A"].width = 125
    for row in notes:
        row[0].alignment = Alignment(wrap_text=True)
    settings = wb.create_sheet("Configuration")
    settings.append(["Type", "Détails JSON"])
    for key in ["exclusions", "groups", "profiles", "derived"]:
        settings.append([key, json.dumps(cfg.get(key, [] if key != "groups" else {}), ensure_ascii=False)])
    settings.column_dimensions["A"].width = 22
    settings.column_dimensions["B"].width = 120
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
