"""Connecteur Appwrite OPTIONNEL pour configurations, jamais pour réponses brutes.

Activé uniquement avec session authentifiée dans un environnement privé.
Le projet Appwrite et la table doivent déjà être configurés manuellement
avec sécurité par ligne (rowSecurity=true).
"""
from __future__ import annotations

from hashlib import sha256
import os

from .importer import Study, SurveyError
from .analysis import config_json, restore_json


_REQUIRED = (
    "APPWRITE_ENDPOINT",
    "APPWRITE_PROJECT_ID",
    "APPWRITE_DATABASE_ID",
    "APPWRITE_TABLE_ID",
    "APPWRITE_USER_SESSION",
)


def _session():
    if os.getenv("SAE_APPWRITE_SETTINGS", "0") != "1":
        raise SurveyError("Synchronisation Appwrite désactivée.")
    missing = [k for k in _REQUIRED if not os.getenv(k)]
    if missing:
        raise SurveyError("Paramètres Appwrite manquants : " + ", ".join(missing))
    try:
        from appwrite.client import Client
        from appwrite.services.account import Account
        from appwrite.services.tables_db import TablesDB
    except ImportError as exc:
        raise SurveyError("Installer les dépendances facultatives : requirements-appwrite.txt.") from exc
    client = (Client()
              .set_endpoint(os.environ["APPWRITE_ENDPOINT"])
              .set_project(os.environ["APPWRITE_PROJECT_ID"])
              .set_session(os.environ["APPWRITE_USER_SESSION"]))
    user = Account(client).get()
    return TablesDB(client), user["$id"]


def _row_id(user_id: str, questionnaire: str) -> str:
    return sha256((user_id + ":" + questionnaire).encode()).hexdigest()[:36]


def upload_settings(study: Study, cfg: dict) -> str:
    """Ne transfère que la configuration du questionnaire (sans microdonnées)."""
    payload = config_json(study, cfg).decode("utf-8")
    try:
        from appwrite.permission import Permission
        from appwrite.role import Role
        from appwrite.exception import AppwriteException
    except ImportError as exc:
        raise SurveyError("Le SDK Appwrite n'est pas installé.") from exc
    db, user_id = _session()
    key = _row_id(user_id, study.fingerprint)
    attributes = {"fingerprint": study.fingerprint, "owner": user_id, "settings": payload}
    args = {"database_id": os.environ["APPWRITE_DATABASE_ID"],
            "table_id": os.environ["APPWRITE_TABLE_ID"],
            "row_id": key}
    perms = [
        Permission.read(Role.user(user_id)),
        Permission.update(Role.user(user_id)),
        Permission.delete(Role.user(user_id)),
    ]
    try:
        db.get_row(**args)
    except AppwriteException as exc:
        if exc.code != 404:
            raise SurveyError("Impossible de lire la configuration Appwrite.") from exc
        try:
            db.create_row(**args, data=attributes, permissions=perms)
        except AppwriteException as err:
            raise SurveyError("Impossible d'enregistrer la configuration Appwrite.") from err
    else:
        try:
            db.update_row(**args, data=attributes)
        except AppwriteException as exc:
            raise SurveyError("Impossible de mettre à jour la configuration Appwrite.") from exc
    return key


def download_settings(study: Study) -> dict | None:
    try:
        from appwrite.exception import AppwriteException
    except ImportError as exc:
        raise SurveyError("Le SDK Appwrite n'est pas installé.") from exc
    db, user_id = _session()
    try:
        row = db.get_row(database_id=os.environ["APPWRITE_DATABASE_ID"],
                         table_id=os.environ["APPWRITE_TABLE_ID"],
                         row_id=_row_id(user_id, study.fingerprint))
    except AppwriteException as exc:
        if exc.code == 404:
            return None
        raise SurveyError("Impossible de charger la configuration Appwrite.") from exc
    if row.get("owner") != user_id or row.get("fingerprint") != study.fingerprint:
        raise SurveyError("Identité du questionnaire ou du propriétaire invalide.")
    return restore_json(study, row["settings"].encode("utf-8"))
