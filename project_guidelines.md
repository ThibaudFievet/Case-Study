Contexte et objectif

Construire un prototype d'outil qui charge des fichiers Excel, contrôle et traite les données avec Python, puis restitue les résultats dans une application Streamlit et dans un reporting Excel généré automatiquement.

1. Inputs Excel synthétiques à créer

Créer trois fichiers Excel synthétiques en entrée de l'application :

positions.xlsx (colonnes minimales) : ValuationDate (date de valorisation), Portfolio (identifiant du portefeuille), ISIN (identifiant du titre), SecurityName (nom du titre), AssetType (CLO Debt, CLO Equity ou ABS), Currency (devise), Nominal (nominal détenu), BookPrice (prix comptable), MarketPrice (prix de marché), Rating (notation du titre), MaturityDate (date de maturité).
previous_prices.xlsx (colonnes minimales) : ISIN, PreviousDate, PreviousPrice, PriceSource.
cashflows.xlsx (colonnes minimales) : Portfolio, ISIN, CashflowDate, CashflowType (Coupon, Principal ou Fee), Currency, Amount, Status (Forecast, Confirmed ou Paid).

L'outil doit permettre à l'utilisateur de charger ces trois fichiers puis de lancer automatiquement les traitements et contrôles.

Construction des données synthétiques :
Le nombre de lignes et la répartition des anomalies sont libres. Les fichiers doivent contenir plusieurs portefeuilles, devises, types d'actifs, ratings, dates de maturité et cashflows.
Pour tester l'application, il faut introduire volontairement des anomalies, par exemple : ISIN manquant, doublon de position, prix de marché manquant, rating manquant, nouveau titre sans historique de prix, variation importante de prix, nominal nul ou négatif, prix nul ou négatif, cashflow sans position correspondante, doublon de cashflow, cashflow dont la date est passée mais dont le statut reste Forecast.
Il faut documenter ces anomalies volontaires et les résultats attendus afin de vérifier le bon fonctionnement des contrôles.

2. Traitements et contrôles Python

À partir des trois fichiers Excel, le traitement Python doit notamment :
charger et valider les inputs
vérifier la présence des colonnes obligatoires
détecter les anomalies de qualité de données
détecter les doublons
identifier les données manquantes
comparer les prix du jour aux prix précédents
calculer les variations absolues et en pourcentage
signaler les variations supérieures à 5 % pour CLO Debt et ABS, et supérieures à 15 % pour CLO Equity
identifier les nouveaux titres sans historique de prix
identifier les cashflows attendus au cours des 30 prochains jours
classifier les anomalies, par exemple en Critical, Warning ou Information

Les règles et seuils doivent être paramétrables autant que possible plutôt que codés en dur.

3. Application Streamlit

Privilégier une interface simple, claire et fonctionnelle plutôt qu'un design sophistiqué. Elle doit permettre au minimum de :
charger les trois fichiers Excel d'entrée
contrôler que les fichiers et colonnes attendus sont présents
lancer les traitements
afficher un Executive Summary
afficher le nombre total de positions analysées
afficher le nombre d'exceptions par niveau de sévérité
visualiser les principales anomalies
filtrer les anomalies par portefeuille, type d'actif, sévérité ou autre critère pertinent
visualiser les principaux mouvements de prix
visualiser les cashflows à venir
télécharger le reporting Excel généré par l'application

4. Reporting Excel généré automatiquement

Le fichier Excel généré doit être directement exploitable par un utilisateur (filtres, formats cohérents, colonnes lisibles et identification claire des exceptions importantes) et contenir au minimum les onglets suivants :

Executive Summary : nombre de positions, nominal total, nombre total d'anomalies, nombre d'anomalies par niveau de sévérité, principaux indicateurs jugés pertinents.
Exceptions : Portfolio, ISIN, SecurityName, type d'anomalie, valeur observée, niveau de sévérité, commentaire permettant de comprendre l'exception.
Price Movements : ISIN, prix actuel, prix précédent, variation absolue, variation en pourcentage, seuil applicable, statut du contrôle.
Cashflows 3D (attention : le sujet écrit "Cashflows 3D" alors que les contrôles parlent des 30 prochains jours, donc probablement une coquille pour "Cashflows 30D" ; il faudra trancher et documenter ce choix dans les hypothèses) : Portfolio, ISIN, date, type de cashflow, devise, montant, statut.
Data Quality : contrôles effectués, nombre d'anomalies détectées par contrôle, tout autre indicateur pertinent.