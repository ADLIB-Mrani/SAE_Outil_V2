# Appwrite (facultatif, désactivé par défaut)

Le projet V2 fonctionne sans Appwrite, entièrement en local. L'espace Appwrite de l'utilisateur contient un projet existant, qui n'a PAS été modifié lors de la publication de ce dépôt.

## Objectif du connecteur

Synchroniser uniquement les configurations de questionnaires, jamais les fichiers de réponses individuelles, en utilisant une session utilisateur Appwrite déjà authentifiée. La version V2 n'intègre pas encore de parcours de connexion multi-utilisateur ; elle ne doit pas être présentée comme une application collaborative prête pour Sodebo.

## Projet dédié (après validation)

1. Créer un projet Appwrite dédié à la SAÉ, sur une région approuvée par la DSI.
2. Activer Auth seulement pour des comptes autorisés.
3. Dans TablesDB, créer une base identifiée sae_v2 et une table questionnaire_settings ; activer la sécurité par ligne (rowSecurity=true).
4. Créer les colonnes : fingerprint (varchar, 64 caractères, obligatoire), owner (varchar, 36 caractères, obligatoire), settings (mediumtext, obligatoire).
5. Permission de création sur la table limitée aux utilisateurs authentifiés ; aucune permission publique read/update/delete. Les permissions de chaque ligne sont définies pour le propriétaire uniquement lors de la création.
6. Installer : pip install -r requirements-appwrite.txt.
7. Sur un serveur privé uniquement, configurer ces variables dans un gestionnaire de secrets :

    SAE_APPWRITE_SETTINGS=1
    APPWRITE_ENDPOINT=https://REGION.cloud.appwrite.io/v1
    APPWRITE_PROJECT_ID=ID_PROJET_SAE
    APPWRITE_DATABASE_ID=sae_v2
    APPWRITE_TABLE_ID=questionnaire_settings
    APPWRITE_USER_SESSION=SESSION_SECRETE_UTILISATEUR

Le module sae_v2/appwrite_store.py expose upload_settings(study, cfg) et download_settings(study). Il identifie l'utilisateur via Account.get() : il n'accepte pas un identifiant utilisateur arbitraire.

Important : le jeton de session Appwrite doit être transmis via une méthode de gestion de secrets sécurisée, jamais dans du JavaScript public, GitHub ou une URL. Les configurations elles-mêmes peuvent révéler des catégories métier ; elles exigent également une autorisation de transfert. L'authentification, les tests de sécurité et le partage par équipes ne sont pas inclus dans le MVP actuel.
