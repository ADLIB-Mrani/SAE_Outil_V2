# SAÉ Outil V2 — analyses d'enquêtes consommateurs

Prototype pédagogique Python + Streamlit conçu avec les besoins exprimés par un commanditaire du secteur agroalimentaire. Ce dépôt est PUBLIC et ne contient AUCUNE donnée d'enquête du commanditaire. La démonstration est entièrement synthétique.

## Fonctionnalités V2

- Import Excel XLSX / XLSM : détection automatique des questions, codes et libellés, sur un ou plusieurs onglets ; une éventuelle ligne de descriptions est reconnue.
- Reconnaissance d'onglets DATA, STRUCTURE, PLAN (selon la forme des colonnes reconnues), décodage des modalités numériques décrites par des blocs [CODE] dans PLAN, avec fichier de structure additionnel facultatif. Le dictionnaire des modalités reconnues est conservé dans la configuration pour les futures vagues sans PLAN.
- Aperçu compréhensible par un non-technicien (nombre de réponses, questions, catalogue de modalités) ; pas d'affichage de lignes individuelles.
- Nettoyage explicite : exclure des réponses selon des questions/modalités, ou exclure des non-réponses sur une question choisie ; les règles sont sauvegardées par questionnaire.
- Regroupements de modalités, sous-totaux Likert Total d'accord / Total pas d'accord.
- Profils multicritères ET/OU/SAUF, variables Oui/Non calculées.
- Tableaux multiquestions en lignes et profils en colonnes, avec bases, effectifs bruts, pourcentages, significativité conditionnelle.
- Export Excel avec onglets Analyse, Méthode et avertissements, Configuration.
- Sauvegarde locale de configuration par STRUCTURE du questionnaire (pas par fichier de réponses), et téléchargement JSON. De nouvelles réponses du même questionnaire réutilisent les configurations ; les résultats sont recalculés.
- Sauvegarde locale des résultats Excel agrégés, historisés par questionnaire.

## Démarrer en local

Python 3.11 ou 3.12 recommandé. Dans un terminal :

    python -m venv .venv
    # macOS/Linux : source .venv/bin/activate
    # Windows : .venv\Scripts\activate
    pip install -r requirements.txt

Pour activer l'import en LOCAL PRIVÉ :

    # Linux/macOS :
    SAE_ALLOW_UPLOAD=1 SAE_LOCAL_PERSIST=1 streamlit run streamlit_app.py

    # PowerShell :
    $env:SAE_ALLOW_UPLOAD="1"; $env:SAE_LOCAL_PERSIST="1"; streamlit run streamlit_app.py

Par défaut, si SAE_ALLOW_UPLOAD n'est pas défini, seule la démo synthétique est accessible. Les projets sont sauvegardés dans le dossier utilisateur ~/.sae_outil_v2 avec permissions restrictives quand le système le permet. Définir SAE_LOCAL_DIR pour choisir un autre chemin de sauvegarde. Ces permissions ne remplacent pas une politique d'accès multi-utilisateur.

## Configurations et nouvelles vagues

- Identité du questionnaire = signature de tous les en-têtes de colonnes, indépendante des réponses, des libellés externes et de leur cardinalité. Deux questionnaires ayant exactement les mêmes codes de colonnes doivent être distingués via une évolution future du versionnement métier.
- Même structure de questionnaire, nouvelles réponses : la configuration est retrouvée automatiquement, le résultat est recalculé.
- Structure modifiée : nouvelle signature. Une migration manuelle des configurations sera nécessaire si des questions sont renommées.
- Les règles concernent nettoyage, regroupements, profils, variables calculées et définitions de tableaux.
- Les résultats sauvegardés ne contiennent PAS de réponses individuelles ; uniquement des tableaux agrégés et leurs métadonnées. Chaque export identifie séparément le questionnaire et l'empreinte de sa vague de réponses.

## Statistiques et confidentialité

- Les comparaisons portent sur le profil et son COMPLEMENT. Khi-deux de Pearson en 2x2 quand possible ; test de Fisher lorsque les effectifs théoriques sont faibles. Ajustement des p-valeurs de Holm sur toutes les comparaisons de la sortie.
- Les signes ▲/▼ indiquent une différence significative supérieure/inférieure entre le profil et son complément, au seuil choisi.
- Les coefficients de pondération peuvent servir aux pourcentages. Les tests inférentiels sont DÉSACTIVÉS avec pondération, faute de plan de sondage validé.
- Une question avec une cellule non nulle de moins de 10 individus (y compris sous-totaux) est masquée ENTIEREMENT pour éviter une reconstitution immédiate par les marges. Seuil conservateur à valider avec Sodebo.
- Aucune conclusion causale automatique et aucune garantie de conformité RGPD ou de confidentialité absolue. Des recoupements entre exports pourraient encore être sensibles.

## Limites importantes du prototype

- Reconnaissance de structure par heuristiques ; sans dictionnaire, les modalités non observées ne sont pas reconstituées. Les questions multiréponses complexes et les champs numériques à forte cardinalité nécessitent un futur traitement spécialisé.
- Les codes de significativité A/B/C de l'exemple client ne sont PAS encore reproduits : la V2 utilise ▲/▼ profil vs complément.
- Les règles complètes de nettoyage et les tests pour les plans d'échantillonnage pondérés restent à spécifier.
- Une application multi-utilisateur, les droits d'accès, l'audit et la persistance centralisée ne sont pas implémentés.
- Les tests actuels utilisent des données SYNTHÉTIQUES. Les fichiers confidentiels fournis par Sodebo ne sont ni publiés ni exécutés sur des services publics.
- Volumétrie importante : exécuter des essais de performance sur un poste privé avec les données autorisées, et vérifier la mémoire disponible.

## Tests

    pip install -r requirements.txt
    python -m pytest -q

Un workflow GitHub Actions teste automatiquement les formats synthétiques et la sauvegarde.

## Appwrite (optionnel)

L'adaptateur sae_v2/appwrite_store.py permet, une fois un projet dédié, une table sécurisée et une session authentifiée configurés, de synchroniser uniquement les configurations par utilisateur. Il est DESACTIVE par défaut et n'a PAS été connecté au projet Appwrite existant. Voir appwrite/README.md.

## Démonstration web : import Excel activé, données fictives ou autorisées uniquement

Site : https://sae-outil-v2-demo.onrender.com

1. Ouvrir l'onglet « 1 · Importer ».
2. Choisir un fichier de réponses .xlsx / .xlsm et, si nécessaire, un fichier de structure supplémentaire.
3. Cocher la confirmation indiquant que les données sont fictives ou explicitement autorisées.
4. Cliquer sur « Importer et détecter automatiquement » : un catalogue des questions et modalités apparaît.
5. Nettoyer, regrouper, créer des profils ; sélectionner des questions et générer un tableau.
6. Télécharger le résultat Excel et la configuration JSON. Le bouton « Effacer les données de cette session » supprime le questionnaire, le résultat et la configuration de la session Streamlit, ainsi que les fichiers sélectionnés dans les contrôles d'import.

Sur Render, les paramètres sont :

    SAE_ALLOW_UPLOAD=1
    SAE_PUBLIC_DEMO=1
    SAE_LOCAL_PERSIST=0
    SAE_APPWRITE_SETTINGS=0

L'import est limité à 35 Mo par fichier dans la démo ; les fichiers de grande taille peuvent dépasser la mémoire de l'offre gratuite. Le serveur reçoit le contenu pendant la session et ne le sauvegarde pas volontairement sur disque ni dans Appwrite, mais il s'agit d'une application publique **sans authentification**, non homologuée pour des données sensibles. N'y importer aucun fichier Sodebo confidentiel ou personnel sans autorisation explicite, mesures de protection et validation DSI. Pour utiliser des données réelles autorisées, préférer une instance locale ou privée correctement protégée.

Les configurations de questionnaire peuvent être téléchargées en JSON, mais elles ne sont pas conservées entre sessions sur ce service public. La persistance des configurations par questionnaire nécessite un environnement privé contrôlé.

Dépôt historique V1 conservé : https://github.com/ADLIB-Mrani/application-analyses-SAE

Dépôt historique V1 conservé : https://github.com/ADLIB-Mrani/application-analyses-SAE
