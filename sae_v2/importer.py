"""Importer et reconnaître des questionnaires Excel aux structures variables."""
from __future__ import annotations

from dataclasses import dataclass, field
from hashlib import sha256
from functools import cached_property
from io import BytesIO
import json
import re
import unicodedata
import zipfile

import pandas as pd

from .fast_excel import read_fast_xlsx

MAX_BYTES = 55 * 1024 * 1024
MAX_UNCOMPRESSED = 400 * 1024 * 1024
MAX_ROWS = 120_000
MAX_COLUMNS = 2_500
MISSING = {"", "nan", "none", "null", "na", "n/a", "non réponse", "non reponse", "sans réponse", "sans reponse"}
CANDIDATE_DATA = {"data", "donnees", "données", "reponses", "réponses", "base"}
STRUCTURE_SHEETS = {"structure", "questionnaire", "questions", "plan", "dictionnaire"}
DIRECT_ID = {"id", "id_repondant", "identifiant", "email", "e_mail", "mail", "nom", "prenom", "prénom", "telephone", "téléphone", "mobile", "adresse", "ip", "code_postal", "postal_code"}
WEIGHT_NAMES = {"weight", "poids", "pond", "ponderation", "pondération", "coefficient_de_redressement"}


class SurveyError(ValueError):
    """Erreur descriptive affichable à l'utilisateur."""


def normalize(value: object) -> str:
    s = unicodedata.normalize("NFKD", str(value))
    return "".join(c for c in s if not unicodedata.combining(c)).casefold().strip()


def clean_value(value: object) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


@dataclass
class Study:
    data: pd.DataFrame
    labels: dict[str, str]
    fingerprint: str
    question_ids: list[str]
    excluded: list[str]
    weight_col: str | None = None
    detected_format: str = ""
    warnings: list[str] = field(default_factory=list)
    removed_empty: int = 0
    modalities: dict[str, dict[str, str]] = field(default_factory=dict)
    response_id: str = ""

    @cached_property
    def catalog(self) -> pd.DataFrame:
        items = []
        for column in self.question_ids:
            values = self.data[column].map(clean_value)
            counts = values.value_counts()
            choices = [x for x in counts.index.tolist() if normalize(x) not in MISSING]
            items.append({
                "code": column,
                "question": self.labels.get(column, column),
                "modalités": len(choices),
                "réponses valides": int(counts.loc[choices].sum()),
                "exemples de modalités": " · ".join(sorted(choices)[:5]),
            })
        return pd.DataFrame(items)

    def options(self, column: str, max_options: int = 100) -> list[str]:
        if column not in self.question_ids:
            raise SurveyError("Question inconnue.")
        vals = self.data[column].map(clean_value)
        return sorted([v for v in vals.unique().tolist() if normalize(v) not in MISSING])[:max_options]


def _check_archive(blob: bytes) -> None:
    if not isinstance(blob, bytes) or len(blob) > MAX_BYTES or len(blob) < 100:
        raise SurveyError("Fichier absent ou supérieur à 55 Mo.")
    if not zipfile.is_zipfile(BytesIO(blob)):
        raise SurveyError("Seuls les fichiers Excel .xlsx valides sont pris en charge.")
    with zipfile.ZipFile(BytesIO(blob)) as archive:
        info = archive.infolist()
        if len(info) > 30_000 or sum(i.file_size for i in info) > MAX_UNCOMPRESSED:
            raise SurveyError("Fichier décompressé trop volumineux.")


def _looks_like_label_row(frame: pd.DataFrame) -> bool:
    """Format Source 2 : première ligne après les codes = libellés des questions."""
    if len(frame) < 2:
        return False
    headers = [str(c) for c in frame.columns[:150]]
    coded = sum(bool(re.match(r"^(q\d|[a-z]{1,6}\d+[_\.])", h.casefold())) for h in headers)
    if coded < max(4, int(len(headers) * .22)):
        return False
    values = frame.iloc[0, :min(150, len(headers))]
    text = [str(v) for v in values if isinstance(v, str) and v.strip()]
    return len(text) >= 5 and sum(len(s) >= 24 or "?" in s for s in text) >= max(4, int(len(text) * .28))


def _labels_from_structure(xls: pd.ExcelFile, labels: dict[str, str]) -> int:
    matched = 0
    lookup = {normalize(c): c for c in labels}
    for sheet_name in xls.sheet_names:
        if normalize(sheet_name) not in STRUCTURE_SHEETS:
            continue
        try:
            structure = pd.read_excel(xls, sheet_name=sheet_name, dtype=object, nrows=MAX_ROWS)
        except Exception:
            continue
        if structure.shape[1] < 2:
            continue
        column_names = {normalize(c): c for c in structure.columns}
        code_names = ["variable", "code", "question", "nom variable", "nom de variable", "id", "id question"]
        label_names = ["libelle", "libellé", "intitule", "intitulé", "titre", "texte question", "question", "formulation"]
        code_col = next((column_names[k] for k in code_names if k in column_names), None)
        lab_col = next((column_names[k] for k in label_names if k in column_names and column_names[k] != code_col), None)
        if code_col and lab_col:
            for _, row in structure[[code_col, lab_col]].iterrows():
                code = lookup.get(normalize(clean_value(row[code_col])))
                label = clean_value(row[lab_col])
                if code and label and label != code:
                    labels[code] = label[:500]
                    matched += 1
        else:
            # Fichiers dont une colonne porte le code de question, sans titre de colonne standard.
            for code_col in structure.columns[:min(3, len(structure.columns))]:
                test = structure[code_col].map(clean_value)
                matches = test.map(lambda v: normalize(v) in lookup)
                if not matches.any():
                    continue
                other = [c for c in structure.columns if c != code_col]
                for _, row in structure.loc[matches].iterrows():
                    code = lookup[normalize(clean_value(row[code_col]))]
                    value = next((clean_value(row[c]) for c in other if len(clean_value(row[c])) >= 12), "")
                    if value:
                        labels[code] = value[:500]
                        matched += 1
                break
    return matched


def _parse_plan(xls: pd.ExcelFile, labels: dict[str, str]) -> dict[str, dict[str, str]]:
    """PLAN de code : [Q1] puis libellé, puis 1 / Modalité, 2 / Modalité, etc."""
    plans: dict[str, dict[str, str]] = {}
    for sheet_name in xls.sheet_names:
        if normalize(sheet_name) != "plan":
            continue
        try:
            rows = pd.read_excel(xls, sheet_name=sheet_name, header=None, dtype=object, nrows=30_000)
        except Exception:
            continue
        if rows.shape[1] < 2:
            continue
        current = None
        for first, second in rows.iloc[:, :2].itertuples(index=False, name=None):
            code = clean_value(first)
            label = clean_value(second)
            marker = re.fullmatch(r"\[([^\]]+)\]", code)
            if marker:
                current = marker.group(1).strip()
                if current not in labels:
                    current = None
                else:
                    plans.setdefault(current, {})
                continue
            if current is None:
                continue
            if code and label and not code.startswith("[") and normalize(code) != "variable numerique":
                if len(code) <= 25 and len(label) <= 500:
                    plans[current][code] = label
    return plans


def load_study(blob: bytes, filename: str = "etude.xlsx", structure_blob: bytes | None = None) -> Study:
    """Détecte DATA/STRUCTURE/PLAN ou un onglet unique avec ligne de libellés.

    La reconnaissance ne nécessite aucun paramétrage utilisateur. Les questions
    ambigües restent visibles dans l'aperçu ; la structure est stable entre vagues.
    """
    if not filename.lower().endswith((".xlsx", ".xlsm")):
        raise SurveyError("Importez un fichier Excel .xlsx ou .xlsm.")
    _check_archive(blob)
    try:
        xls = pd.ExcelFile(BytesIO(blob), engine="openpyxl")
        chosen = next((s for s in xls.sheet_names if normalize(s) in CANDIDATE_DATA), xls.sheet_names[0])
        frame = read_fast_xlsx(blob, chosen)
    except Exception as exc:
        raise SurveyError("Lecture Excel impossible : contrôlez le format du fichier.") from exc
    if not 1 <= len(frame) <= MAX_ROWS or not 1 <= len(frame.columns) <= MAX_COLUMNS:
        raise SurveyError("Le fichier dépasse les limites de lignes/colonnes, ou est vide.")
    columns = [str(c).strip() for c in frame.columns]
    if len(columns) != len(set(columns)):
        raise SurveyError("Plusieurs colonnes ont le même nom. Renommez-les dans la source.")
    if any(not c or c.lower().startswith("unnamed:") for c in columns):
        # Les colonnes vides de l'Excel sont ignorées si elles ne contiennent rien.
        keep = [c for c in frame.columns if not str(c).lower().startswith("unnamed:") or frame[c].notna().any()]
        frame = frame[keep]
        columns = [str(c).strip() for c in frame.columns]
    frame.columns = columns
    labels = {c: c for c in columns}
    warnings = []
    format_name = f"Classeur {len(xls.sheet_names)} onglet(s), données dans « {chosen} »"
    if _looks_like_label_row(frame):
        label_row = frame.iloc[0]
        labels.update({c: clean_value(label_row[c])[:500] or c for c in columns})
        frame = frame.iloc[1:].reset_index(drop=True)
        format_name += " ; ligne descriptive reconnue"
    count = _labels_from_structure(xls, labels)
    codebooks = _parse_plan(xls, labels)
    if structure_blob:
        _check_archive(structure_blob)
        try:
            other = pd.ExcelFile(BytesIO(structure_blob), engine="openpyxl")
            count += _labels_from_structure(other, labels)
            codebooks.update(_parse_plan(other, labels))
        except Exception as exc:
            warnings.append("Fichier de structure séparé non exploitable.")
    if count:
        format_name += f" ; {count} libellés complémentaires trouvés"
    if codebooks:
        for col, mapping in codebooks.items():
            if col in frame.columns and mapping:
                frame[col] = frame[col].map(lambda value, mp=mapping: mp.get(clean_value(value), value))
        format_name += f" ; {len(codebooks)} dictionnaire(s) de modalités reconnus"
    # Supprimer les seules lignes complètement vides ; pas de suppression complète pour une valeur manquante.
    empty = frame.isna().all(axis=1)
    removed = int(empty.sum())
    frame = frame.loc[~empty].reset_index(drop=True)
    if frame.empty:
        raise SurveyError("Aucune réponse exploitable.")
    normalized = {c: normalize(c).replace(" ", "_") for c in columns}
    weight_col = next((c for c in columns if normalized[c] in WEIGHT_NAMES), None)
    excluded = [c for c in columns if normalized[c] in DIRECT_ID or any(t in normalized[c] for t in ["email_", "_email", "telephone_", "adresse_"])]
    if weight_col and weight_col in excluded:
        excluded.remove(weight_col)
    # Les colonnes texte libre uniques ne sont pas proposées comme questions d'analyse.
    questions = []
    for c in columns:
        if c in excluded or c == weight_col:
            continue
        values = frame[c].dropna().map(clean_value)
        if values.empty:
            continue
        unique = values.nunique()
        if unique > 100 or (unique > 40 and unique > len(frame) * .3):
            excluded.append(c)
            continue
        questions.append(c)
    if not questions:
        raise SurveyError("Aucune question catégorielle exploitable n'a été détectée.")
    if weight_col:
        weights = pd.to_numeric(frame[weight_col], errors="coerce")
        if weights.isna().any() or (weights < 0).any() or (weights.sum() <= 0):
            warnings.append("Colonne de pondération détectée mais valeurs manquantes ou invalides : pondération désactivée.")
            weight_col = None
    # Fiche structurelle : pas de modalités observées, afin d'identifier les nouvelles vagues.
    # Identité basée sur les en-têtes : stable si de nouvelles réponses arrivent
    # sans structure. Valider une collision improbable de codes entre études.
    schema = list(columns)  # Stable même si une variable change de cardinalité entre deux vagues.
    fingerprint = sha256(json.dumps(schema, ensure_ascii=False, separators=(",", ":")).encode()).hexdigest()
    if removed:
        warnings.append(f"{removed} lignes entièrement vides ignorées.")
    return Study(frame, labels, fingerprint, questions, excluded, weight_col, format_name, warnings, removed, codebooks, sha256(blob).hexdigest())


def make_demo_study(size: int = 240) -> Study:
    """Données entièrement synthétiques, sans référence aux sources du client."""
    n = max(60, min(size, 1000))
    frame = pd.DataFrame({
        "AGE": (["18-24", "25-34", "35-49", "50+"] * (n // 4 + 1))[:n],
        "ACHAT": (["Hebdomadaire", "Mensuelle", "Rarement"] * (n // 3 + 1))[:n],
        "SATISFACTION": (["Tout à fait d'accord", "Plutôt d'accord", "Plutôt pas d'accord", "Pas du tout d'accord"] * (n // 4 + 1))[:n],
        "FORMAT": (["Salade", "Sandwich", "Pizza"] * (n // 3 + 1))[:n],
    })
    labels = {"AGE": "Tranche d'âge", "ACHAT": "Fréquence d'achat", "SATISFACTION": "Avis sur le produit", "FORMAT": "Format préféré"}
    fp = sha256(json.dumps([(c, labels[c]) for c in frame.columns], ensure_ascii=False, separators=(",", ":")).encode()).hexdigest()
    return Study(frame, labels, fp, list(frame.columns), [], None, "Démo synthétique", response_id=sha256(f"demo-{n}".encode()).hexdigest())
