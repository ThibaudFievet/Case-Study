"""
Moteur de chargement, validation, traitement et contrôle pour le prototype CLO/ABS.

Implémente la partie 2 de ``project_guidelines.md`` en 6 étapes simples :
1. Charger les trois fichiers Excel (positions, previous_prices, cashflows).
2. Vérifier la présence des colonnes obligatoires et nettoyer les types.
3. Contrôler les positions (valeurs manquantes, doublons, nominal/prix <= 0).
4. Comparer les prix du jour aux prix précédents et repérer les nouveaux titres.
5. Contrôler les cashflows (orphelins, doublons, Forecast passés) et filtrer ceux à 30 jours.
6. Construire les synthèses (Exceptions, Data Quality et Executive Summary).
"""

from datetime import date, timedelta

import numpy as np
import pandas as pd

# 1. Colonnes obligatoires et libellés des anomalies
REQUIRED_POSITION_COLUMNS = ["ValuationDate", "Portfolio", "ISIN", "SecurityName", "AssetType", "Currency", "Nominal", "BookPrice", "MarketPrice", "Rating", "MaturityDate"]
REQUIRED_PREVIOUS_PRICE_COLUMNS = ["ISIN", "PreviousDate", "PreviousPrice", "PriceSource"]
REQUIRED_CASHFLOW_COLUMNS = ["Portfolio", "ISIN", "CashflowDate", "CashflowType", "Currency", "Amount", "Status"]

REQUIRED_COLUMNS_BY_TABLE = {
    "positions": REQUIRED_POSITION_COLUMNS,
    "previous_prices": REQUIRED_PREVIOUS_PRICE_COLUMNS,
    "cashflows": REQUIRED_CASHFLOW_COLUMNS,
}

SEVERITY_LEVELS = ("Critical", "Warning", "Information")
SEVERITY_ORDER = {"Critical": 0, "Warning": 1, "Information": 2}

EXCEPTION_COLUMNS = ["Portfolio", "ISIN", "SecurityName", "AssetType", "AnomalyType", "RuleCode", "ObservedValue", "Severity", "Comment"]
PRICE_MOVEMENT_COLUMNS = ["Portfolio", "ISIN", "SecurityName", "AssetType", "MarketPrice", "PreviousPrice", "PreviousDate", "PriceSource", "AbsoluteChange", "PctChange", "ApplicableThreshold", "ThresholdBreached", "ControlStatus"]
UPCOMING_CASHFLOW_COLUMNS = ["Portfolio", "ISIN", "SecurityName", "AssetType", "CashflowDate", "DaysToCashflow", "CashflowType", "Currency", "Amount", "Status"]
DATA_QUALITY_COLUMNS = ["RuleCode", "ControlName", "Enabled", "ConfiguredSeverity", "AnomaliesDetected", "Status"]

RULE_LABELS = {
    "MISSING_ISIN": "ISIN manquant",
    "DUPLICATE_POSITION": "Doublon de position",
    "MISSING_MARKET_PRICE": "Prix de marché manquant",
    "MISSING_RATING": "Rating manquant",
    "MISSING_REQUIRED_FIELD": "Champ obligatoire manquant",
    "NON_POSITIVE_NOMINAL": "Nominal nul ou négatif",
    "NON_POSITIVE_PRICE": "Prix nul ou négatif",
    "PRICE_VARIATION_BREACH": "Variation de prix supérieure au seuil",
    "NEW_SECURITY_NO_PREVIOUS_PRICE": "Nouveau titre sans historique de prix",
    "ORPHAN_CASHFLOW": "Cashflow sans position correspondante",
    "DUPLICATE_CASHFLOW": "Doublon de cashflow",
    "STALE_FORECAST_CASHFLOW": "Cashflow passé resté en Forecast",
}


# 2. Règles et seuils modifiables depuis Streamlit
def create_default_rules():
    """Crée et renvoie le dictionnaire des seuils, options et sévérités par défaut."""
    # Active toutes les règles par défaut (True = activée, False = désactivée)
    enabled_rules = {}
    for code in RULE_LABELS:
        enabled_rules[code] = True

    rules = {
        # Seuils de variation de prix (%) tolérés selon le type d'actif
        "price_thresholds_pct": {"CLO Debt": 5.0, "ABS": 5.0, "CLO Equity": 15.0},
        "default_price_threshold_pct": 5.0,
        # Paramètres d'horizon et de statut pour le contrôle des cashflows
        "cashflow_horizon_days": 30,
        "expected_cashflow_statuses": ["Forecast", "Confirmed"],
        "stale_cashflow_statuses": ["Forecast"],
        # Options activables dans l'interface
        "allow_zero_nominal": False,
        "treat_nr_as_missing": False,
        # Niveau d'alerte associé à chaque code de règle
        "rule_severities": {
            "MISSING_ISIN": "Critical",
            "DUPLICATE_POSITION": "Critical",
            "MISSING_MARKET_PRICE": "Critical",
            "MISSING_RATING": "Warning",
            "MISSING_REQUIRED_FIELD": "Warning",
            "NON_POSITIVE_NOMINAL": "Critical",
            "NON_POSITIVE_PRICE": "Critical",
            "PRICE_VARIATION_BREACH": "Warning",
            "NEW_SECURITY_NO_PREVIOUS_PRICE": "Information",
            "ORPHAN_CASHFLOW": "Warning",
            "DUPLICATE_CASHFLOW": "Warning",
            "STALE_FORECAST_CASHFLOW": "Warning",
        },
        "enabled_rules": enabled_rules,
    }
    return rules

def is_rule_enabled(rules, rule_code):
    """Indique si la règle demandée est activée (True par défaut)."""
    return rules["enabled_rules"].get(rule_code, True)

def get_rule_severity(rules, rule_code):
    """Renvoie la sévérité d'une règle (Critical, Warning ou Information)."""
    severity = rules["rule_severities"].get(rule_code, "Warning")
    if severity in SEVERITY_LEVELS:
        return severity
    return "Warning"

def get_price_threshold_pct(rules, asset_type):
    """Renvoie le seuil de variation de prix (%) correspondant au type d'actif."""
    if pd.isna(asset_type):
        return rules["default_price_threshold_pct"]

    # Nettoie le texte pour éviter les écarts de casse ou d'espaces avec Excel
    asset_text = asset_type.strip().lower()
    for configured_type, threshold in rules["price_thresholds_pct"].items():
        if configured_type.lower() == asset_text:
            return threshold

    # Utilise le seuil par défaut si le type d'actif n'est pas listé
    return rules["default_price_threshold_pct"]


# 3. Chargement, validation des colonnes et normalisation
def _read_excel(source, table_name):
    """Lit un fichier Excel (chemin ou flux uploadé) et nettoie les noms de colonnes."""
    try:
        if hasattr(source, "seek"):
            source.seek(0)
        df = pd.read_excel(source, engine="openpyxl")
    except Exception as exc:
        raise ValueError(f"Erreur de lecture du fichier '{table_name}' : {exc}") from exc

    df = df.copy()
    clean_columns = []
    for col in df.columns:
        clean_columns.append(str(col).strip())
    df.columns = clean_columns
    return df


def load_inputs(positions_source, previous_prices_source, cashflows_source):
    """Charge les trois fichiers Excel d'entrée."""
    positions_df = _read_excel(positions_source, "positions")
    previous_prices_df = _read_excel(previous_prices_source, "previous_prices")
    cashflows_df = _read_excel(cashflows_source, "cashflows")
    return positions_df, previous_prices_df, cashflows_df


def validate_inputs(positions_df, previous_prices_df, cashflows_df):
    """Vérifie la présence des colonnes obligatoires et si ``positions`` est non vide."""
    tables = {"positions": positions_df, "previous_prices": previous_prices_df, "cashflows": cashflows_df}
    errors = []

    for table_name, df in tables.items():
        present_cols = set()
        for col in df.columns:
            present_cols.add(str(col).strip())

        missing = []
        for col in REQUIRED_COLUMNS_BY_TABLE[table_name]:
            if col not in present_cols:
                missing.append(col)

        if missing:
            errors.append(f"Colonnes manquantes dans '{table_name}' : {', '.join(missing)}")

        if table_name == "positions" and len(df) == 0:
            errors.append("Le fichier 'positions' est vide.")

    return {
        "is_valid": len(errors) == 0,
        "errors": errors,
    }


def prepare_table(df, string_cols, numeric_cols, date_cols):
    """Copie la table et convertit proprement textes, nombres et dates."""
    clean_df = df.copy().reset_index(drop=True)
    clean_columns = []
    for col in clean_df.columns:
        clean_columns.append(str(col).strip())
    clean_df.columns = clean_columns

    for col in string_cols:
        series = clean_df[col]
        # Garde les NaN intactes pour ne pas les transformer en "nan"
        stripped = series.where(series.isna(), series.astype("str").str.strip())
        clean_df[col] = stripped.replace("", np.nan)

    for col in numeric_cols:
        clean_df[col] = pd.to_numeric(clean_df[col], errors="coerce")

    for col in date_cols:
        clean_df[col] = pd.to_datetime(clean_df[col], errors="coerce").dt.normalize()

    return clean_df


# 4. Utilitaires d'anomalies
def clean_text(value, default=""):
    """Retourne ``default`` si la valeur est vide (NaN), sinon la valeur."""
    if pd.isna(value):
        return default
    return value


def add_exception(exceptions, rules, rule_code, portfolio, isin, security_name, asset_type, observed_value, comment):
    """Ajoute une anomalie formatée dans la liste ``exceptions``."""
    exceptions.append({
        "Portfolio": clean_text(portfolio),
        "ISIN": clean_text(isin, default="MANQUANT"),
        "SecurityName": clean_text(security_name),
        "AssetType": clean_text(asset_type),
        "AnomalyType": RULE_LABELS.get(rule_code, rule_code),
        "RuleCode": rule_code,
        "ObservedValue": clean_text(observed_value),
        "Severity": get_rule_severity(rules, rule_code),
        "Comment": comment,
    })


def build_isin_lookup(positions):
    """Associe chaque ISIN à son portefeuille, nom de titre et classe d'actifs."""
    lookup = {}
    for _, row in positions.iterrows():
        isin = row["ISIN"]
        if pd.notna(isin) and isin not in lookup:
            lookup[isin] = {
                "Portfolio": clean_text(row["Portfolio"]),
                "SecurityName": clean_text(row["SecurityName"]),
                "AssetType": clean_text(row["AssetType"]),
            }
    return lookup


def collect_missing_values(df, table_name, columns, rule_code, rules, isin_lookup, exceptions):
    """Signale les valeurs manquantes sur les colonnes spécifiées."""
    if not is_rule_enabled(rules, rule_code):
        return

    for col in columns:
        for idx, row in df[df[col].isna()].iterrows():
            isin = row["ISIN"]

            if pd.notna(isin):
                meta = isin_lookup.get(isin, {})
            else:
                meta = {}

            if "Portfolio" in df.columns:
                portfolio = row["Portfolio"]
            else:
                portfolio = meta.get("Portfolio", "")

            if "SecurityName" in df.columns:
                security_name = row["SecurityName"]
            else:
                security_name = meta.get("SecurityName", "")

            if "AssetType" in df.columns:
                asset_type = row["AssetType"]
            else:
                asset_type = meta.get("AssetType", "")

            add_exception(
                exceptions, rules, rule_code, portfolio, isin, security_name, asset_type,
                f"{col} manquant", f"[{table_name}.xlsx ligne {idx + 2}] Colonne '{col}' manquante.",
            )


# 5. Contrôles (Positions, Prix, Cashflows)
def check_positions(positions, rules, isin_lookup):
    """Détecte valeurs manquantes, doublons, nominaux <= 0 et prix <= 0 sur ``positions``."""
    exceptions = []

    collect_missing_values(positions, "positions", ["ISIN"], "MISSING_ISIN", rules, isin_lookup, exceptions)
    collect_missing_values(positions, "positions", ["MarketPrice"], "MISSING_MARKET_PRICE", rules, isin_lookup, exceptions)
    other_required = ["ValuationDate", "Portfolio", "SecurityName", "AssetType", "Currency", "Nominal", "BookPrice", "MaturityDate"]
    collect_missing_values(positions, "positions", other_required, "MISSING_REQUIRED_FIELD", rules, isin_lookup, exceptions)

    if is_rule_enabled(rules, "MISSING_RATING"):
        for idx, row in positions.iterrows():
            rating = row["Rating"]
            is_empty = pd.isna(rating)
            is_nr = pd.notna(rating) and rating.upper() == "NR"
            if is_empty or (rules["treat_nr_as_missing"] and is_nr):
                if is_nr:
                    observed = "NR"
                else:
                    observed = "Rating manquant"
                add_exception(
                    exceptions, rules, "MISSING_RATING", row["Portfolio"], row["ISIN"],
                    row["SecurityName"], row["AssetType"], observed, f"[positions.xlsx ligne {idx + 2}] {observed}.",
                )

    if is_rule_enabled(rules, "DUPLICATE_POSITION"):
        valid_keys = positions.dropna(subset=["Portfolio", "ISIN"])
        for (portfolio, isin), group in valid_keys.groupby(["Portfolio", "ISIN"], sort=False):
            if len(group) > 1:
                row_numbers = []
                for i in group.index:
                    row_numbers.append(str(i + 2))
                excel_rows = ", ".join(row_numbers)
                first = group.iloc[0]
                add_exception(
                    exceptions, rules, "DUPLICATE_POSITION", portfolio, isin,
                    first["SecurityName"], first["AssetType"], f"{len(group)} occurrences",
                    f"[positions.xlsx lignes {excel_rows}] Doublon sur ({portfolio}, {isin}).",
                )

    if is_rule_enabled(rules, "NON_POSITIVE_NOMINAL"):
        for idx, row in positions.iterrows():
            nominal = row["Nominal"]
            if pd.notna(nominal):
                if rules["allow_zero_nominal"]:
                    is_invalid = nominal < 0
                else:
                    is_invalid = nominal <= 0
                if is_invalid:
                    add_exception(
                        exceptions, rules, "NON_POSITIVE_NOMINAL", row["Portfolio"], row["ISIN"],
                        row["SecurityName"], row["AssetType"], f"{nominal:,.2f}",
                        f"[positions.xlsx ligne {idx + 2}] Nominal nul ou négatif ({nominal:,.2f}).",
                    )

    if is_rule_enabled(rules, "NON_POSITIVE_PRICE"):
        for col in ("MarketPrice", "BookPrice"):
            for idx, row in positions.iterrows():
                price = row[col]
                if pd.notna(price) and price <= 0:
                    add_exception(
                        exceptions, rules, "NON_POSITIVE_PRICE", row["Portfolio"], row["ISIN"],
                        row["SecurityName"], row["AssetType"], f"{col} = {price:.2f}",
                        f"[positions.xlsx ligne {idx + 2}] {col} nul ou négatif ({price:.2f}).",
                    )

    return exceptions


def compare_prices(positions, previous_prices, rules):
    """Compare les prix du jour aux prix précédents par ISIN unique."""
    valid_positions = positions[positions["ISIN"].notna()]
    if valid_positions.empty:
        return pd.DataFrame(columns=PRICE_MOVEMENT_COLUMNS), []

    unique_positions = valid_positions.drop_duplicates(subset=["ISIN"], keep="first")
    unique_previous = previous_prices[previous_prices["ISIN"].notna()].drop_duplicates(subset=["ISIN"], keep="first")
    merged = pd.merge(
        unique_positions[["Portfolio", "ISIN", "SecurityName", "AssetType", "MarketPrice"]],
        unique_previous[["ISIN", "PreviousPrice", "PreviousDate", "PriceSource"]],
        on="ISIN",
        how="left",
        indicator="_merge_status",
    )

    movement_rows = []
    exceptions = []

    for _, row in merged.iterrows():
        isin = row["ISIN"]
        portfolio = row["Portfolio"]
        security_name = row["SecurityName"]
        asset_type = row["AssetType"]
        market_price = row["MarketPrice"]
        previous_price = row["PreviousPrice"]
        threshold = get_price_threshold_pct(rules, asset_type) / 100.0
        abs_change = np.nan
        pct_change = np.nan
        breached = False

        if pd.isna(market_price):
            status = "Prix marché manquant"
        elif row["_merge_status"] != "both":
            status = "Nouveau titre (sans historique)"
            if is_rule_enabled(rules, "NEW_SECURITY_NO_PREVIOUS_PRICE"):
                add_exception(
                    exceptions, rules, "NEW_SECURITY_NO_PREVIOUS_PRICE", portfolio, isin,
                    security_name, asset_type, "Absent de previous_prices",
                    f"Titre '{security_name}' ({isin}) sans historique dans previous_prices.",
                )
        elif pd.isna(previous_price):
            status = "Prix précédent manquant"
        elif market_price <= 0 or previous_price <= 0:
            status = "Prix invalide (<= 0)"
            if previous_price <= 0 and is_rule_enabled(rules, "NON_POSITIVE_PRICE"):
                add_exception(
                    exceptions, rules, "NON_POSITIVE_PRICE", portfolio, isin,
                    security_name, asset_type, f"PreviousPrice = {previous_price:.2f}",
                    f"[previous_prices.xlsx] PreviousPrice nul ou négatif ({previous_price:.2f}).",
                )
        else:
            abs_change = market_price - previous_price
            pct_change = abs_change / previous_price
            if not is_rule_enabled(rules, "PRICE_VARIATION_BREACH"):
                status = "Contrôle désactivé"
            elif abs(pct_change) > threshold:
                breached = True
                status = "Seuil dépassé"
                add_exception(
                    exceptions, rules, "PRICE_VARIATION_BREACH", portfolio, isin,
                    security_name, asset_type, f"{pct_change:+.2%} (seuil {threshold:.2%})",
                    f"Variation de {pct_change:+.2%} ({previous_price:.2f} -> {market_price:.2f}) supérieure au seuil de {threshold:.2%} ({asset_type}).",
                )
            else:
                status = "OK"

        movement_rows.append({
            "Portfolio": clean_text(portfolio),
            "ISIN": isin,
            "SecurityName": clean_text(security_name),
            "AssetType": clean_text(asset_type),
            "MarketPrice": market_price,
            "PreviousPrice": previous_price,
            "PreviousDate": row["PreviousDate"],
            "PriceSource": clean_text(row["PriceSource"]),
            "AbsoluteChange": abs_change,
            "PctChange": pct_change,
            "ApplicableThreshold": threshold,
            "ThresholdBreached": breached,
            "ControlStatus": status,
        })

    movements_df = pd.DataFrame(movement_rows, columns=PRICE_MOVEMENT_COLUMNS)
    if not movements_df.empty:
        movements_df["_abs_pct"] = movements_df["PctChange"].abs().fillna(-1.0)
        movements_df = movements_df.sort_values(by=["ThresholdBreached", "_abs_pct", "ISIN"], ascending=[False, False, True])
        movements_df = movements_df.drop(columns=["_abs_pct"]).reset_index(drop=True)
    return movements_df, exceptions


def check_cashflows_and_upcoming(positions, cashflows, rules, reference_date, isin_lookup):
    """Contrôle les cashflows et extrait ceux attendus sur l'horizon configuré."""
    exceptions = []

    collect_missing_values(cashflows, "cashflows", ["ISIN"], "MISSING_ISIN", rules, isin_lookup, exceptions)
    other_cf_cols = ["Portfolio", "CashflowDate", "CashflowType", "Currency", "Amount", "Status"]
    collect_missing_values(cashflows, "cashflows", other_cf_cols, "MISSING_REQUIRED_FIELD", rules, isin_lookup, exceptions)

    if is_rule_enabled(rules, "DUPLICATE_CASHFLOW"):
        key_cols = ["Portfolio", "ISIN", "CashflowDate", "CashflowType"]
        for (portfolio, isin, cf_date, cf_type), group in cashflows.dropna(subset=key_cols).groupby(key_cols, sort=False):
            if len(group) > 1:
                row_numbers = []
                for i in group.index:
                    row_numbers.append(str(i + 2))
                excel_rows = ", ".join(row_numbers)
                meta = isin_lookup.get(isin, {})
                add_exception(
                    exceptions, rules, "DUPLICATE_CASHFLOW", portfolio, isin,
                    meta.get("SecurityName", ""), meta.get("AssetType", ""),
                    f"{len(group)} occurrences ({cf_type})",
                    f"[cashflows.xlsx lignes {excel_rows}] Doublon {cf_type} le {cf_date.date()}.",
                )

    valid_positions = positions.dropna(subset=["Portfolio", "ISIN"])
    position_keys = set(zip(valid_positions["Portfolio"], valid_positions["ISIN"]))
    ref_timestamp = pd.Timestamp(reference_date)

    stale_statuses = []
    for status in rules["stale_cashflow_statuses"]:
        stale_statuses.append(status.lower())

    for idx, row in cashflows.iterrows():
        excel_row = idx + 2
        portfolio = row["Portfolio"]
        isin = row["ISIN"]
        cf_date = row["CashflowDate"]
        status = row["Status"]
        if pd.notna(isin):
            meta = isin_lookup.get(isin, {})
        else:
            meta = {}

        if is_rule_enabled(rules, "ORPHAN_CASHFLOW") and pd.notna(portfolio) and pd.notna(isin):
            if (portfolio, isin) not in position_keys:
                add_exception(
                    exceptions, rules, "ORPHAN_CASHFLOW", portfolio, isin,
                    meta.get("SecurityName", ""), meta.get("AssetType", ""),
                    f"{portfolio} | {isin}", f"[cashflows.xlsx ligne {excel_row}] Aucune position correspondante.",
                )

        if is_rule_enabled(rules, "STALE_FORECAST_CASHFLOW") and pd.notna(cf_date) and pd.notna(status):
            if cf_date < ref_timestamp and status.lower() in stale_statuses:
                currency = clean_text(row["Currency"])
                if pd.isna(row["Amount"]):
                    amount_text = "N/A"
                else:
                    amount_text = f"{row['Amount']:,.2f} {currency}".strip()
                add_exception(
                    exceptions, rules, "STALE_FORECAST_CASHFLOW", portfolio, isin,
                    meta.get("SecurityName", ""), meta.get("AssetType", ""),
                    f"{cf_date.date()} | {status} | {amount_text}",
                    f"[cashflows.xlsx ligne {excel_row}] Cashflow {row['CashflowType']} du {cf_date.date()} toujours au statut '{status}'.",
                )

    end_timestamp = pd.Timestamp(reference_date + timedelta(days=rules["cashflow_horizon_days"]))
    expected_statuses = []
    for status in rules["expected_cashflow_statuses"]:
        expected_statuses.append(status.lower())

    in_window = (cashflows["CashflowDate"] >= ref_timestamp) & (cashflows["CashflowDate"] <= end_timestamp)
    status_ok = cashflows["Status"].fillna("").str.lower().isin(expected_statuses)
    upcoming = cashflows[cashflows["CashflowDate"].notna() & in_window & status_ok].copy()

    if upcoming.empty:
        return pd.DataFrame(columns=UPCOMING_CASHFLOW_COLUMNS), exceptions

    upcoming["DaysToCashflow"] = (upcoming["CashflowDate"] - ref_timestamp).dt.days
    security_names = []
    asset_types = []
    for isin in upcoming["ISIN"]:
        if pd.notna(isin) and isin in isin_lookup:
            security_names.append(isin_lookup[isin]["SecurityName"])
            asset_types.append(isin_lookup[isin]["AssetType"])
        else:
            security_names.append("")
            asset_types.append("")
    upcoming["SecurityName"] = security_names
    upcoming["AssetType"] = asset_types

    upcoming = upcoming[UPCOMING_CASHFLOW_COLUMNS].sort_values(by=["CashflowDate", "Portfolio", "ISIN", "CashflowType"])
    return upcoming.reset_index(drop=True), exceptions


# 6. Synthèses et pipeline principal
def build_data_quality_table(rules, exceptions_df):
    """Construit le tableau de suivi des contrôles effectués."""
    if exceptions_df.empty:
        counts = {}
    else:
        counts = exceptions_df["RuleCode"].value_counts().to_dict()

    rows = []
    for rule_code, label in RULE_LABELS.items():
        count = counts.get(rule_code, 0)
        enabled = is_rule_enabled(rules, rule_code)
        if not enabled:
            status = "Désactivé"
        elif count > 0:
            status = "Anomalie détectée"
        else:
            status = "OK"

        rows.append({
            "RuleCode": rule_code,
            "ControlName": label,
            "Enabled": enabled,
            "ConfiguredSeverity": get_rule_severity(rules, rule_code),
            "AnomaliesDetected": count,
            "Status": status,
        })
    return pd.DataFrame(rows, columns=DATA_QUALITY_COLUMNS)


def build_executive_summary(positions, exceptions_df, price_movements_df, upcoming_cashflows_df, rules, reference_date):
    """Calcule les indicateurs clés de l'Executive Summary."""
    severity_counts = {}
    for sev in SEVERITY_LEVELS:
        if exceptions_df.empty:
            severity_counts[sev] = 0
        else:
            severity_counts[sev] = int((exceptions_df["Severity"] == sev).sum())

    nominal_by_currency = {}
    valid_nominal = positions.dropna(subset=["Currency", "Nominal"])
    for ccy, val in valid_nominal.groupby("Currency")["Nominal"].sum().items():
        nominal_by_currency[ccy] = round(float(val), 2)

    cf_by_currency = {}
    valid_cf = upcoming_cashflows_df.dropna(subset=["Currency", "Amount"])
    for ccy, val in valid_cf.groupby("Currency")["Amount"].sum().items():
        cf_by_currency[ccy] = round(float(val), 2)

    if price_movements_df.empty:
        price_breaches_count = 0
    else:
        price_breaches_count = int(price_movements_df["ThresholdBreached"].sum())

    if exceptions_df.empty:
        new_securities_count = 0
    else:
        new_securities_count = int((exceptions_df["RuleCode"] == "NEW_SECURITY_NO_PREVIOUS_PRICE").sum())

    return {
        "valuation_date": reference_date,
        "cashflow_horizon_days": rules["cashflow_horizon_days"],
        "total_positions": len(positions),
        "unique_positions": positions.dropna(subset=["Portfolio", "ISIN"]).drop_duplicates(["Portfolio", "ISIN"]).shape[0],
        "total_nominal": round(float(positions["Nominal"].sum(skipna=True)), 2),
        "nominal_by_currency": nominal_by_currency,
        "total_exceptions": len(exceptions_df),
        "exceptions_by_severity": severity_counts,
        "price_breaches_count": price_breaches_count,
        "new_securities_count": new_securities_count,
        "upcoming_cashflows_count": len(upcoming_cashflows_df),
        "upcoming_cashflows_by_currency": cf_by_currency,
    }


def process_portfolio_controls(positions_df, previous_prices_df, cashflows_df, rules=None):
    """Valide les entrées, exécute les contrôles et retourne le dictionnaire de résultats."""
    report = validate_inputs(positions_df, previous_prices_df, cashflows_df)
    if not report["is_valid"]:
        raise ValueError(" ; ".join(report["errors"]))

    if rules is None:
        active_rules = create_default_rules()
    else:
        active_rules = rules

    positions = prepare_table(positions_df, ["Portfolio", "ISIN", "SecurityName", "AssetType", "Currency", "Rating"], ["Nominal", "BookPrice", "MarketPrice"], ["ValuationDate", "MaturityDate"])
    previous_prices = prepare_table(previous_prices_df, ["ISIN", "PriceSource"], ["PreviousPrice"], ["PreviousDate"])
    cashflows = prepare_table(cashflows_df, ["Portfolio", "ISIN", "CashflowType", "Currency", "Status"], ["Amount"], ["CashflowDate"])

    if positions["ValuationDate"].notna().any():
        reference_date = positions["ValuationDate"].dropna().max().date()
    else:
        reference_date = date.today()

    isin_lookup = build_isin_lookup(positions)

    exceptions = []
    exceptions.extend(check_positions(positions, active_rules, isin_lookup))
    collect_missing_values(previous_prices, "previous_prices", ["ISIN"], "MISSING_ISIN", active_rules, isin_lookup, exceptions)
    collect_missing_values(previous_prices, "previous_prices", ["PreviousDate", "PreviousPrice", "PriceSource"], "MISSING_REQUIRED_FIELD", active_rules, isin_lookup, exceptions)

    price_movements_df, price_exceptions = compare_prices(positions, previous_prices, active_rules)
    exceptions.extend(price_exceptions)

    upcoming_cashflows_df, cf_exceptions = check_cashflows_and_upcoming(positions, cashflows, active_rules, reference_date, isin_lookup)
    exceptions.extend(cf_exceptions)

    exceptions_df = pd.DataFrame(exceptions, columns=EXCEPTION_COLUMNS)
    if not exceptions_df.empty:
        exceptions_df["_rank"] = exceptions_df["Severity"].map(SEVERITY_ORDER).fillna(99)
        exceptions_df = exceptions_df.sort_values(by=["_rank", "Portfolio", "ISIN", "RuleCode"]).drop(columns=["_rank"]).reset_index(drop=True)

    data_quality_df = build_data_quality_table(active_rules, exceptions_df)
    summary = build_executive_summary(positions, exceptions_df, price_movements_df, upcoming_cashflows_df, active_rules, reference_date)

    return {
        "exceptions": exceptions_df,
        "price_movements": price_movements_df,
        "upcoming_cashflows": upcoming_cashflows_df,
        "data_quality": data_quality_df,
        "summary": summary,
    }