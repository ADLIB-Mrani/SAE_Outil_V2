"""Interface d’analyse : import Excel en local ou en démonstration publique contrôlée."""
from __future__ import annotations

from hashlib import sha256
import json
import os

import pandas as pd
import streamlit as st

from sae_v2.importer import Study, SurveyError, load_study, make_demo_study, clean_value
from sae_v2.legacy_theme import NAV_PAGES, render_topbar, section_heading, sidebar_footer, page_footer
from sae_v2.analysis import (
    blank_config, validate_config, analysis_frame, add_group, add_profile, add_derived, add_exclusion,
    build_table, config_json, restore_json, export_excel, auto_likert_options,
)
from sae_v2.persistence import (
    enabled as local_persist_enabled, load_config, save_config, save_result, list_results,
)

st.set_page_config(page_title="SAÉ Outil V2 — Enquêtes", page_icon="📊", layout="wide")
ALLOW_UPLOAD = os.environ.get("SAE_ALLOW_UPLOAD", "0") == "1"
PUBLIC_DEMO = os.environ.get("SAE_PUBLIC_DEMO", "0") == "1"
UPLOAD_LIMIT_MB = 35 if PUBLIC_DEMO else 55
render_topbar()

for key, value in (("study", None), ("config", None), ("result", None), ("upload_id", None), ("upload_epoch", 0), ("prepared", None), ("result_spec", None)):
    if key not in st.session_state:
        st.session_state[key] = value


def new_study(study: Study) -> None:
    try:
        config = load_config(study) or blank_config(study)
    except SurveyError:
        st.warning("Configuration locale incompatible : une configuration vierge est utilisée. Le fichier sauvegardé n'a pas été supprimé.")
        config = blank_config(study)
    validate_config(study, config)
    # Si seule une nouvelle vague DATA est fournie, appliquer les modalités
    # déjà documentées lors du premier import de ce même questionnaire.
    for column, mapping in config.get("codebooks", {}).items():
        if column in study.question_ids and column not in study.modalities:
            study.data[column] = study.data[column].map(
                lambda value, codes=mapping: codes.get(clean_value(value), value)
            )
            study.modalities[column] = mapping
    st.session_state.study = study
    st.session_state.config = config
    st.session_state.result = None
    st.session_state.result_spec = None
    st.session_state.prepared = None
    # Ne pas réutiliser les sélections d'un questionnaire différent.
    for key in list(st.session_state):
        if key.startswith(("group_", "clean_", "profile-", "derived-", "table_")) or key in ("profile_name", "derived_name", "existing_table", "catalog_search"):
            del st.session_state[key]


def update_configuration(cfg: dict) -> None:
    validate_config(st.session_state.study, cfg)
    st.session_state.config = cfg
    st.session_state.result = None
    st.session_state.result_spec = None
    st.session_state.prepared = None
    if local_persist_enabled():
        save_config(st.session_state.study, cfg)
    st.rerun()


def user_options(study: Study, cfg: dict, original_only: bool = False):
    if st.session_state.prepared is None:
        st.session_state.prepared = analysis_frame(study, cfg)
    df, labels = st.session_state.prepared
    available = study.question_ids if original_only else df.columns.tolist()
    return df, labels, list(available)


def pretty(label_map: dict):
    return lambda c: f"{label_map.get(c,c)}   [{c}]"


def criteria_editor(key: str, available: list[str], df: pd.DataFrame, labels: dict):
    join = st.radio("Combiner les conditions", ["AND", "OR"], horizontal=True,
                    format_func=lambda v: "ET : toutes les conditions" if v == "AND" else "OU : une condition suffit",
                    key=f"{key}-join")
    n = st.number_input("Nombre de conditions", min_value=1, max_value=12,
                        step=1, value=1, key=f"{key}-number")
    conditions = []
    for i in range(int(n)):
        one, two, three = st.columns([3, 4, 1])
        q = one.selectbox(f"Question {i+1}", available, key=f"{key}-question-{i}",
                          format_func=pretty(labels))
        values = sorted([str(v) for v in df[q].map(str).unique().tolist() if str(v).strip() and str(v) not in {"nan", "None"}])
        selected = two.multiselect(f"Modalités {i+1}", values, key=f"{key}-values-{i}-{q}")
        exclude = three.checkbox("SAUF", key=f"{key}-except-{i}", help="Exclure les modalités sélectionnées.")
        conditions.append({"question": q, "values": selected, "negate": exclude})
    return {"mode": join, "conditions": conditions}


def display_errors(fn):
    try:
        return fn()
    except (SurveyError, ValueError, TypeError, KeyError, OSError) as exc:
        st.error(f"Action impossible : {exc}")
        return None


with st.sidebar:
    st.markdown('<div class="v1-eyebrow">ESPACE DE TRAVAIL</div>', unsafe_allow_html=True)
    page = st.radio("Navigation principale", NAV_PAGES, key="v1_nav", label_visibility="collapsed")
    st.divider()
    if st.session_state.study is None:
        st.caption("Aucune enquête chargée pour le moment.")
    else:
        s = st.session_state.study
        st.caption(f"{len(s.data):,} réponses · {len(s.question_ids)} questions")
        st.caption("Questionnaire : " + s.fingerprint[:12] + "…")
    sidebar_footer()

if page == NAV_PAGES[0]:
    section_heading(
        "ÉTAPE 01 — IMPORTER",
        "Vos enquêtes, prêtes à être analysées.",
        "Importez une enquête Excel. Les questions et modalités sont reconnues automatiquement.",
        "XLSX · XLSM",
    )
    left, right = st.columns(2, gap="large")
    with left:
        with st.container(border=True):
            st.subheader("Importer une enquête")
            st.caption("Une ligne = un répondant ; une colonne = une question.")
            if ALLOW_UPLOAD:
                if PUBLIC_DEMO:
                    st.caption("⚠️ Sur ce site public, utilisez uniquement des fichiers fictifs ou expressément autorisés.")
                # Important : les file_uploaders et la confirmation DOIVENT être hors
                # d'un st.form. Sinon leur sélection ne déclenche aucun rerun et
                # le bouton initialement désactivé reste impossible à cliquer.
                file = st.file_uploader(
                    "Fichier de réponses (.xlsx / .xlsm)",
                    type=["xlsx", "xlsm"],
                    key=f"upload_data_{st.session_state.upload_epoch}",
                    help=f"Taille maximale : {UPLOAD_LIMIT_MB} Mo.",
                )
                schema = st.file_uploader(
                    "Structure du questionnaire (facultatif)",
                    type=["xlsx", "xlsm"],
                    key=f"upload_structure_{st.session_state.upload_epoch}",
                    help="L'import fonctionne sans fichier de structure.",
                )
                if PUBLIC_DEMO:
                    authorized = st.checkbox(
                        "Je confirme utiliser des données fictives ou explicitement autorisées pour cette démo publique.",
                        key=f"upload_agreement_{st.session_state.upload_epoch}",
                    )
                else:
                    authorized = True
                submitted = st.button(
                    "Importer & contrôler",
                    type="primary",
                    disabled=file is None or not authorized,
                    key="import_submit",
                    use_container_width=True,
                    help="Sélectionnez un fichier Excel et confirmez son autorisation avant de cliquer.",
                )
                if submitted and file is not None:
                    def do_import():
                        data = file.getvalue()
                        extra = schema.getvalue() if schema else None
                        if len(data) > UPLOAD_LIMIT_MB * 1024 * 1024:
                            raise SurveyError(f"Le fichier dépasse {UPLOAD_LIMIT_MB} Mo.")
                        if extra is not None and len(extra) > UPLOAD_LIMIT_MB * 1024 * 1024:
                            raise SurveyError(f"La structure dépasse {UPLOAD_LIMIT_MB} Mo.")
                        survey = load_study(data, file.name, extra)
                        new_study(survey)
                        st.session_state.upload_id = sha256(data + (extra or b"")).hexdigest()
                        st.success(
                            f"Import terminé : {len(survey.data):,} réponses et "
                            f"{len(survey.question_ids)} questions reconnues."
                        )
                    with st.spinner("Reconnaissance des questions en cours…"):
                        display_errors(do_import)
            else:
                st.info("L'import est désactivé sur cette instance ; la démonstration reste accessible.")
            st.caption("Les fichiers de structure sont facultatifs : leur absence n'empêche pas la détection des colonnes.")

    with right:
        with st.container(border=True):
            st.markdown('<div class="v1-lozenge">JEU DE TEST</div>', unsafe_allow_html=True)
            st.subheader("Essayer immédiatement")
            st.write(
                "Une enquête entièrement **synthétique** de 240 réponses : "
                "âge, fréquence d'achat, satisfaction et préférences."
            )
            if st.button(
                "Charger les données de démonstration",
                key="demo_load", type="secondary",
                use_container_width=True,
            ):
                new_study(make_demo_study())
                st.session_state.upload_id = "demo"
                st.success("Enquête fictive chargée.")
            st.caption("Aucune donnée réelle du commanditaire n'est fournie.")

    if PUBLIC_DEMO and ALLOW_UPLOAD:
        st.warning(
            "Site public sans authentification : vos fichiers sont transmis au serveur Render "
            "pendant la session. N'importez **aucune donnée personnelle ou confidentielle Sodebo** "
            "sans autorisation explicite et sécurité adaptée."
        )
    with st.container(border=True):
        st.subheader("État des données")
        study = st.session_state.study
        if study is None:
            st.caption("Aucune enquête chargée pour le moment.")
        else:
            c1, c2, c3 = st.columns(3)
            c1.metric("Réponses exploitables", len(study.data))
            c2.metric("Questions détectées", len(study.question_ids))
            c3.metric("Champs écartés", len(study.excluded))
            st.caption("Format : " + study.detected_format)
            for msg in study.warnings:
                st.warning(msg)
            st.markdown("**Questions et modalités détectées**")
            search = st.text_input("Rechercher une question", key="catalog_search")
            catalog = study.catalog
            if search:
                catalog = catalog[
                    catalog.apply(
                        lambda col: col.astype(str).str.contains(search, case=False, regex=False)
                    ).any(axis=1)
                ]
            st.dataframe(catalog.head(100), hide_index=True, use_container_width=True)
            if len(catalog) > 100:
                st.caption("Affichage limité aux 100 premiers résultats. Utilisez la recherche.")
            if st.session_state.upload_id not in (None, "demo"):
                st.caption("Les fichiers sont analysés temporairement pendant cette session.")
                if st.button("Effacer les données de cette session", type="secondary"):
                    st.session_state.study = None
                    st.session_state.config = None
                    st.session_state.result = None
                    st.session_state.upload_id = None
                    st.session_state.prepared = None
                    st.session_state.result_spec = None
                    st.session_state.upload_epoch += 1
                    st.rerun()

study = st.session_state.study
cfg = st.session_state.config

if page == NAV_PAGES[0]:
    st.divider()
    st.markdown('<div class="v1-subtitle">Contrôle qualité & nettoyage</div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.caption("Par défaut seules les lignes totalement vides sont retirées. Ajoutez des règles métier explicites pour exclure d'autres réponses.")
        if study is None:
            st.info("Chargez une étude à l'étape 1.")
        else:
            df, labels, options = user_options(study, cfg, original_only=True)
            a, b = st.columns(2)
            a.metric("Réponses importées", len(study.data))
            b.metric("Réponses conservées pour les analyses", len(df))
            code = st.selectbox("Question permettant d'identifier les réponses à exclure",
                                study.question_ids, format_func=pretty(labels), key="clean_question")
            values = st.multiselect("Valeurs à exclure", study.options(code), key=f"clean_values_{code}")
            missing = st.checkbox("Exclure aussi les réponses manquantes à cette question",
                                  key="clean_missing")
            if st.button("Enregistrer cette règle de nettoyage"):
                def action():
                    update_configuration(add_exclusion(study, cfg, code, values, missing))
                    st.success("Règle enregistrée pour ce questionnaire et appliquée aux tableaux.")
                display_errors(action)
            with st.expander("Règles de nettoyage actives", expanded=True):
                st.json(cfg.get("exclusions", []))
            if st.button("Réinitialiser les règles de nettoyage"):
                clean_cfg = json.loads(json.dumps(cfg))
                clean_cfg["exclusions"] = []
                update_configuration(clean_cfg)
                st.success("Nettoyage personnalisé réinitialisé.")

if page == NAV_PAGES[1]:
    section_heading(
        "ÉTAPE 02 — PRÉPARER", "Regrouper les modalités.",
        "Créez des catégories d’analyse sans modifier le fichier d’origine.",
    )
    if study is None:
        st.info("Chargez une enquête à l'étape 01 pour préparer les modalités.")
    else:
        left, right = st.columns(2, gap="large")
        with left:
            with st.container(border=True):
                st.subheader("Nouveau regroupement")
                _, labels, options = user_options(study, cfg, original_only=True)
                code = st.selectbox("Variable", options, format_func=pretty(labels), key="group_question")
                st.caption("Modalités initiales : " + " · ".join(study.options(code)[:20]))
                choices = st.multiselect("Modalités à regrouper", study.options(code), key=f"group_values_{code}")
                name = st.text_input("Nom du nouveau groupe", placeholder="Ex. 18–34 ans")
                if st.button("Créer le groupe", type="primary"):
                    def action():
                        update_configuration(add_group(study, cfg, code, name, choices))
                        st.success("Regroupement ajouté à ce questionnaire.")
                    display_errors(action)
        with right:
            with st.container(border=True):
                st.subheader("Regroupements enregistrés")
                if not cfg["groups"]:
                    st.caption("Aucun regroupement.")
                else:
                    for variable, groups in cfg["groups"].items():
                        st.markdown("**" + labels.get(variable, variable) + "**")
                        for group_name, vals in groups.items():
                            st.write(f"{group_name} : {', '.join(vals)}")
                    with st.expander("Détail de la configuration"):
                        st.json(cfg["groups"])
                if st.button("Réinitialiser les regroupements"):
                    if cfg["profiles"] or cfg["derived"]:
                        st.warning("Supprimez d'abord les profils ou variables qui dépendent de ces regroupements.")
                    else:
                        changed = json.loads(json.dumps(cfg))
                        changed["groups"] = {}
                        update_configuration(changed)
                        st.success("Regroupements réinitialisés.")

if page == NAV_PAGES[2]:
    section_heading(
        "ÉTAPE 03 — SEGMENTER", "Définir vos cibles.",
        "Combinez des critères pour constituer les populations que vous souhaitez étudier.",
    )
    if study is None:
        st.info("Chargez une enquête avant de définir des cibles.")
    else:
        left, right = st.columns([1.2, 1], gap="large")
        with left:
            with st.container(border=True):
                st.subheader("Construire une cible")
                df, labels, options = user_options(study, cfg)
                name = st.text_input("Nom de la cible", placeholder="Ex. Jeunes consommateurs", key="profile_name")
                new = criteria_editor("profile", options, df, labels)
                if st.button("Enregistrer la cible", type="primary"):
                    def action():
                        profile = {"name": name, **new}
                        update_configuration(add_profile(study, cfg, profile))
                        st.success("Profil disponible pour les tableaux.")
                    display_errors(action)
        with right:
            with st.container(border=True):
                st.subheader("Cibles disponibles")
                if not cfg["profiles"]:
                    st.caption("Aucune cible. Le total de l'étude reste analysable.")
                else:
                    for target in cfg["profiles"]:
                        st.markdown("**" + target["name"] + "**")
                        st.caption(
                            f"{'ET' if target.get('mode', 'AND') == 'AND' else 'OU'} · "
                            f"{len(target['conditions'])} condition(s)"
                        )

if page == NAV_PAGES[1]:
    st.divider()
    st.markdown('<div class="v1-subtitle">Variables calculées</div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.caption("Une variable Oui/Non issue de plusieurs conditions. Exemple : combinez âge et habitude d'achat.")
        if study is None:
            st.info("Chargez une étude à l'étape 1.")
        else:
            df, labels, options = user_options(study, cfg, original_only=True)
            name = st.text_input("Nom de la nouvelle variable", placeholder="Ex. CONSOMMATEUR_CIBLE", key="derived_name")
            new = criteria_editor("derived", options, df, labels)
            if st.button("Créer la variable calculée"):
                def action():
                    item = {"name": name, **new}
                    update_configuration(add_derived(study, cfg, item))
                    st.success("Variable Oui/Non créée et disponible dans les tableaux.")
                display_errors(action)
            if cfg["derived"]:
                st.json([x["name"] for x in cfg["derived"]])

if page == NAV_PAGES[3]:
    section_heading("ÉTAPE 04 — INTERPRÉTER", "Visualiser, comparer, tester.", "Choisissez plusieurs questions et profils, puis exportez des tableaux accompagnés de résultats statistiques.")
    with st.container(border=True):
        if study is None:
            st.info("Chargez une étude à l'étape 1.")
        else:
            df, labels, options = user_options(study, cfg)
            title = st.text_input("Nom du tableau", value="Analyse consommateurs", key="table_title")
            questions = st.multiselect("Questions affichées en lignes", options, format_func=pretty(labels),
                                       key="table_questions")
            profile_names = [p["name"] for p in cfg["profiles"]]
            profiles = st.multiselect("Profils affichés en colonnes", profile_names, key="table_profiles")
            weighted = False
            if study.weight_col:
                weighted = st.checkbox(f"Utiliser la pondération « {study.weight_col} » pour les pourcentages",
                                       value=False, help="En mode pondéré, les tests inférentiels sont désactivés.")
            alpha = st.selectbox("Seuil de significativité", [.05, .01, .10], format_func=lambda x: f"{x*100:g} %")
            if st.button("Générer le tableau", type="primary"):
                def action():
                    st.session_state.result = build_table(study, cfg, questions, profiles, title, weighted, alpha)
                    st.session_state.result_spec = {"name": title, "questions": list(questions), "profiles": list(profiles), "weighted": weighted, "alpha": alpha}
                    st.rerun()
                display_errors(action)
            if st.session_state.result:
                result = st.session_state.result
                st.subheader(result.title)
                st.dataframe(result.frame, hide_index=True, use_container_width=True)
                for msg in result.notes:
                    st.warning(msg)
                with st.expander("Méthodes et règles de lecture", expanded=True):
                    for msg in result.legend:
                        st.write("•", msg)
                blob = export_excel(result, cfg, study.fingerprint)
                st.download_button("⬇ Télécharger le tableau Excel", data=blob,
                                   file_name="analyse_sae_v2.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                if st.button("Enregistrer le résultat sur ce poste", disabled=not local_persist_enabled()):
                    def save():
                        path = save_result(study, cfg, result)
                        st.success(f"Résultat enregistré localement : {path.name}")
                    display_errors(save)
                if st.button("Enregistrer les paramètres de ce tableau"):
                    def save_def():
                        record = st.session_state.result_spec
                        if record is None:
                            raise SurveyError("Générez d'abord le tableau.")
                        changed = json.loads(json.dumps(cfg))
                        changed["tables"] = [t for t in changed["tables"] if t["name"] != record["name"]]
                        changed["tables"].append(record)
                        validate_config(study, changed)
                        if local_persist_enabled():
                            save_config(study, changed)
                        st.session_state.config = changed
                        st.rerun()
                    display_errors(save_def)
            if cfg["tables"]:
                st.divider()
                selected = st.selectbox("Relancer un tableau enregistré", [t["name"] for t in cfg["tables"]],
                                        key="existing_table")
                if st.button("Recalculer avec les réponses actuellement chargées"):
                    def rerun_table():
                        spec = next(t for t in cfg["tables"] if t["name"] == selected)
                        st.session_state.result = build_table(
                            study, cfg, spec["questions"], spec["profiles"], spec["name"],
                            spec.get("weighted", False), spec.get("alpha", .05)
                        )
                        st.session_state.result_spec = dict(spec)
                        st.rerun()
                    display_errors(rerun_table)

if page == NAV_PAGES[4]:
    section_heading(
        "ÉTAPE 05 — REPRENDRE", "Enregistrer votre travail.",
        "Sauvegardez vos règles par questionnaire, puis restaurez-les avec de nouvelles réponses.",
    )
    if study is None:
        st.info("Chargez une enquête avant de sauvegarder ou restaurer une configuration.")
    else:
        left, right = st.columns(2, gap="large")
        with left:
            with st.container(border=True):
                st.subheader("Sauvegarder les paramètres")
                st.write(
                    "Conserve les regroupements, règles de nettoyage, profils, variables calculées "
                    "et définitions de tableaux. Aucune réponse individuelle n'est incluse."
                )
                st.download_button(
                    "Télécharger la configuration (.json)", type="primary",
                    data=config_json(study, cfg),
                    file_name=f"questionnaire_{study.fingerprint[:12]}.json",
                    mime="application/json",
                )
        with right:
            with st.container(border=True):
                st.subheader("Retrouver une configuration")
                st.write(
                    "Importez d'abord les nouvelles réponses du même questionnaire, "
                    "puis restaurez ses paramètres."
                )
                imported = st.file_uploader(
                    "Configuration sauvegardée (.json)", type=["json"], key="config_import"
                )
                if st.button("Restaurer", disabled=imported is None):
                    def action():
                        update_configuration(restore_json(study, imported.getvalue()))
                        st.success("Configuration restaurée.")
                    display_errors(action)
        with st.container(border=True):
            st.markdown(
                '<div class="v1-lozenge">RÉSULTATS ET CONFIGURATIONS</div>',
                unsafe_allow_html=True,
            )
            st.subheader("Reprendre une analyse")
            st.write(
                "Les configurations sont associées à la structure du questionnaire, "
                "indépendamment des réponses importées. "
                "Les résultats doivent être recalculés pour chaque nouvelle vague."
            )
            if local_persist_enabled():
                history = list_results(study)
                if history:
                    for i, path in enumerate(history[:30]):
                        st.download_button(
                            f"Télécharger {path.name}", data=path.read_bytes(),
                            file_name=path.name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"history-{i}",
                        )
                else:
                    st.caption("Aucun résultat n'a été enregistré pour ce questionnaire.")
            else:
                st.info(
                    "Sur ce site public, les paramètres sont téléchargeables en JSON "
                    "et les tableaux en Excel ; aucun résultat n'est conservé sur le serveur."
                )
            st.caption("Partage entre utilisateurs : authentification et contrôle d'accès nécessaires.")
        if os.getenv("SAE_APPWRITE_SETTINGS", "0") == "1":
            with st.container(border=True):
                st.subheader("Appwrite · sauvegardes privées")
                st.caption(
                    "Nécessite une session authentifiée et une table privée. "
                    "Aucune réponse individuelle n'est synchronisée."
                )
                c1, c2 = st.columns(2)
                with c1:
                    if st.button("Envoyer la configuration à Appwrite"):
                        def push_cloud():
                            from sae_v2.appwrite_store import upload_settings
                            upload_settings(study, cfg)
                            st.success("Configuration synchronisée.")
                        display_errors(push_cloud)
                with c2:
                    if st.button("Charger ma configuration Appwrite"):
                        def pull_cloud():
                            from sae_v2.appwrite_store import download_settings
                            remote = download_settings(study)
                            if remote is None:
                                st.info("Aucune configuration disponible.")
                            else:
                                update_configuration(remote)
                                st.success("Configuration restaurée.")
                        display_errors(pull_cloud)

page_footer()
