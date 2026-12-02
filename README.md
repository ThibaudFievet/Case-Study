# Case Study - Outil de contrôle de portefeuilles CLO / ABS

Prototype Streamlit de chargement, contrôle qualité et reporting automatisé pour des portefeuilles de titres structurés.

## Architecture des fichiers

Code Python :
- `generate_inputs.py` : génère les 3 fichiers Excel synthétiques dans `data/inputs/` avec 6 anomalies volontaires.
- `processor.py` : moteur de chargement, validation des colonnes, contrôles et calcul des synthèses.
- `excel_io.py` : génère en mémoire (`BytesIO`) le classeur Excel de reporting à 5 onglets.
- `main.py` : interface Streamlit (chargement des fichiers, paramétrage des règles, visualisation et export Excel).
- `test_processor.py` : script de test rapide de `processor.py` sur les données synthétiques de `data/inputs/`.

Données et livrables :
- `data/inputs/` : contient les 3 fichiers Excel synthétiques d'entrée (`positions.xlsx`, `previous_prices.xlsx`, `cashflows.xlsx`).
- `data/output/` : contient un exemple du reporting généré (`reporting_2026-11-27.xlsx`).
- `anomalies.xlsx` : tableau recensant les anomalies volontaires et les résultats attendus.
- `note_ia.txt` : note sur l'utilisation de l'IA.
- `project_guidelines.md` : énoncé et consignes de l'étude de cas.

Configuration :
- `requirements.txt` : dépendances Python pour exécuter et déployer l'application (`streamlit`, `pandas`, `numpy`, `openpyxl`).
- `.agents/rules/project_rules.md` : consignes de code utilisées par l'IA pour ce projet.

## Fonctionnement

Trame principale :
1. Entrées : `data/inputs/*.xlsx` ou 3 fichiers `.xlsx` importés dans Streamlit.
2. Paramétrage (`main.py`) : `main()` et `build_rules_from_sidebar()` récupèrent les fichiers et les règles (`create_default_rules()`).
3. Traitement (`processor.py`) : au clic sur "Lancer les traitements", appel de `load_inputs()` -> `validate_inputs()` -> `process_portfolio_controls()`.
4. Affichage (`main.py`) : le résultat est gardé dans `st.session_state["result"]` pour afficher `show_executive_summary()` et les 4 onglets (avec filtres sans recalculer).
5. Export (`excel_io.py`) : `build_excel_report()` génère le `.xlsx` en RAM pour `st.download_button()`.

Actions utilisateur et fonctions appelées (`main.py`) :
- Cocher "Utiliser les fichiers synthétiques" (ou décocher) : `main()` utilise les 3 fichiers de `data/inputs/`, ou affiche 3 `st.file_uploader` pour importer vos propres `.xlsx`.
- Modifier un seuil, l'horizon, une option ou une sévérité : `build_rules_from_sidebar()` appelle `create_default_rules()` puis met à jour le dictionnaire `rules` avec les paramètres saisis.
- Cliquer sur "Lancer les traitements" : `load_inputs()` (via `_read_excel()`) charge les 3 Excel en `DataFrame`, `validate_inputs()` vérifie les colonnes obligatoires (`st.error()` si un fichier ou une colonne manque), puis `process_portfolio_controls(..., rules)` lance les contrôles et stocke le résultat dans `st.session_state["result"]`.
- Changer un filtre (Anomalies ou Prix) : Streamlit relance le script et relit `st.session_state["result"]` dans `show_exceptions_tab()` ou `show_price_movements_tab()` sans relancer `processor.py`.
- Cliquer sur "Télécharger le reporting Excel" : `build_excel_report()` appelle `write_executive_summary()` et `format_table_sheet()` pour construire les 5 onglets en mémoire (`BytesIO`, sans écriture sur disque) et envoyer `reporting_<valuation_date>.xlsx` au navigateur.

Étapes internes de `process_portfolio_controls()` (`processor.py`) :
1. `prepare_table()` : nettoie les colonnes texte et convertit les nombres et les dates sur les 3 tables.
2. `build_isin_lookup()` : associe chaque `ISIN` à son portefeuille, nom de titre et type d'actif pour enrichir les anomalies des autres fichiers.
3. Les 3 blocs de contrôles :
   - `check_positions()` (+ `collect_missing_values()` sur `previous_prices`) : valeurs manquantes, `Rating` manquant / `NR`, doublons `(Portfolio, ISIN)`, nominaux et prix `<= 0`.
   - `compare_prices()` : rapproche les prix du jour et de la veille par `ISIN`, repère les nouveaux titres sans historique et vérifie les variations via `get_price_threshold_pct()`.
   - `check_cashflows_and_upcoming()` : repère valeurs manquantes, doublons, cashflows orphelins et `Forecast` passés, puis filtre les flux attendus (`Forecast` / `Confirmed`) sur l'horizon configuré (30 jours par défaut).
4. Synthèses : trie les anomalies par sévérité, puis calcule `build_data_quality_table()` (bilan des 12 règles) et `build_executive_summary()` (KPI globaux et totaux par devise).

## Principales hypothèses

- Niveaux de prix entre `CLO Debt` / `ABS` et `CLO Equity` : par simplification, la même plage de prix (`95-102`) est utilisée pour tous les actifs générés ; en pratique, j'ai cru comprendre que la `CLO Equity` cote généralement plus bas et avec davantage de volatilité.
- Onglet `Cashflows 30D` : l'énoncé mentionne `Cashflows 3D` dans la section 4 alors que les contrôles portent sur les 30 prochains jours ; l'onglet a été nommé `Cashflows 30D` par cohérence.
- Montants multi-devises sans conversion FX (`processor.py`) : sans table de taux de change en entrée, `total_nominal` additionne les nominaux bruts (`EUR`, `USD`, `GBP`) à titre indicatif et est complété par le détail par devise (`nominal_by_currency`, `upcoming_cashflows_by_currency`).
- Clés d'unicité et rating `NR` : un doublon de position est vérifié sur le couple `(Portfolio, ISIN)` (un même titre peut être détenu dans plusieurs portefeuilles), et le rating `NR` (normal sur `CLO Equity`) n'est pas considéré comme manquant par défaut (option activable dans Streamlit).
- Signe des cashflows `Fee` et reproductibilité : les montants `Fee` sont générés positifs (montants bruts, alors que des frais payés par le fonds seraient négatifs en comptabilité réelle), et les dates (`2026-11-27` / `2026-11-26`) ainsi que `seed = 42` sont figées pour garder des tests reproductibles.

## Limites de la solution

- Chemins relatifs : les scripts utilisent le chemin relatif `Path("data/inputs")` et supposent donc d'être exécutés depuis la racine du projet avec un dossier déjà existant.
- Dates figées dans les données de test : `VALUATION_DATE` (`2026-11-27`) et `PREVIOUS_DATE` (`2026-11-26`) sont fixes plutôt que calculées dynamiquement.
- Pas de conversion FX : sans table de taux de change, `total_nominal` additionne des montants `EUR`, `USD` et `GBP` sans les convertir dans une devise commune.
- Contrôles simplifiés : certains cas ne sont pas couverts dans ce prototype (doublons dans `previous_prices.xlsx` où seule la 1re ligne est gardée, incohérence de devise entre position et cashflow, montant de cashflow `<= 0`).

## Améliorations avec plus de temps

- Relecture complète de `processor.py` et tests étendus : par manque de temps dans le cadre de ce cas pratique, je n'ai pas pu relire `processor.py` en entier pour me l'approprier comme les autres fichiers. Avec plus de temps, j'aurais relu tout le moteur.
- Gestion des taux de change (FX) : ajouter une table de taux de change en entrée pour calculer un nominal total et des cashflows convertis dans une devise de référence (ex. `EUR`), en plus du détail par devise.
- Contrôles complémentaires : activer les vérifications non implémentées dans le prototype (doublons dans `previous_prices.xlsx`, incohérence de devise entre position et cashflow, montant de cashflow `<= 0`, distinction entre cellule vide et format invalide).