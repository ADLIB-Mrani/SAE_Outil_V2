"""Sauvegarde LOCALE des configurations par structure de questionnaire.

Jamais de réponses individuelles dans cette couche. Aucune synchronisation cloud.
La racine est privée par défaut (permissions POSIX) et configurable.
"""
from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
import os
import re
import tempfile

from .importer import Study, SurveyError
from .analysis import TableResult, config_json, restore_json, export_excel


def storage_root() -> Path:
    base = os.environ.get("SAE_LOCAL_DIR", "").strip()
    if base:
        root = Path(base).expanduser().resolve()
    else:
        root = (Path.home() / ".sae_outil_v2").resolve()
    root.mkdir(mode=0o700, parents=True, exist_ok=True)
    if os.name == "posix":
        root.chmod(0o700)
    return root


def enabled() -> bool:
    return os.environ.get("SAE_LOCAL_PERSIST", "1") == "1"


def _folder(folder: str) -> Path:
    if folder not in {"configs", "results"}:
        raise SurveyError("Dossier de stockage invalide.")
    target = storage_root() / folder
    target.mkdir(mode=0o700, exist_ok=True)
    if os.name == "posix":
        target.chmod(0o700)
    return target


def _write_private(destination: Path, payload: bytes) -> None:
    fd, temp = tempfile.mkstemp(prefix=".temp-", dir=destination.parent)
    try:
        if os.name == "posix":
            os.fchmod(fd, 0o600)
        with os.fdopen(fd, "wb") as stream:
            stream.write(payload)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp, destination)
    finally:
        if os.path.exists(temp):
            os.unlink(temp)


def save_config(study: Study, cfg: dict) -> Path | None:
    if not enabled():
        return None
    data = config_json(study, cfg)
    path = _folder("configs") / f"{study.fingerprint}.json"
    _write_private(path, data)
    return path


def load_config(study: Study) -> dict | None:
    if not enabled():
        return None
    file = _folder("configs") / f"{study.fingerprint}.json"
    if not file.exists():
        return None
    if file.stat().st_size > 2_000_000:
        raise SurveyError("La configuration enregistrée est trop volumineuse.")
    return restore_json(study, file.read_bytes())


def save_result(study: Study, cfg: dict, result: TableResult) -> Path | None:
    if not enabled():
        return None
    blob = export_excel(result, cfg, study.fingerprint)
    directory = _folder("results")
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    prefix = re.sub(r"[^a-zA-Z0-9_-]+", "-", result.title)[:40].strip("-") or "analyse"
    destination = directory / f"{study.fingerprint[:12]}-{study.response_id[:8]}-{stamp}-{prefix}.xlsx"
    # Évite d'écraser deux analyses sauvegardées la même seconde.
    attempt = 1
    while destination.exists():
        attempt += 1
        destination = directory / f"{study.fingerprint[:12]}-{study.response_id[:8]}-{stamp}-{prefix}-{attempt}.xlsx"
    _write_private(destination, blob)
    return destination


def list_results(study: Study) -> list[Path]:
    if not enabled():
        return []
    prefix = study.fingerprint[:12] + "-"
    return sorted((p for p in _folder("results").glob(prefix + "*.xlsx") if p.is_file()),
                  key=lambda p: p.stat().st_mtime, reverse=True)[:100]
