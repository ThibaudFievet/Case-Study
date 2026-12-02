"""
Générateur des fichiers Excel synthétiques d'entrée pour le prototype CLO/ABS.

Ce module crée les trois fichiers d'entrée attendus dans ``data/inputs/`` :
- ``positions.xlsx`` : portefeuille de positions CLO Debt, CLO Equity et ABS.
- ``previous_prices.xlsx`` : historique de prix de la veille par ISIN.
- ``cashflows.xlsx`` : flux de trésorerie passés et à venir (Coupon, Principal, Fee).

Six anomalies volontaires y sont injectées afin de tester les futurs contrôles.
"""
from datetime import date, timedelta
from pathlib import Path
import numpy as np
import pandas as pd

INPUTS_DIR = Path("data/inputs")
VALUATION_DATE = date(2026, 11, 27)
PREVIOUS_DATE = date(2026, 11, 26)

POSITION_COLUMNS = ["ValuationDate", "Portfolio", "ISIN", "SecurityName", "AssetType", "Currency", "Nominal","BookPrice","MarketPrice", "Rating", "MaturityDate"]
PREVIOUS_PRICE_COLUMNS = ["ISIN", "PreviousDate", "PreviousPrice", "PriceSource"]
CASHFLOW_COLUMNS = ["Portfolio", "ISIN", "CashflowDate", "CashflowType", "Currency", "Amount", "Status"]

def build_base_positions() -> pd.DataFrame:
    """Construit un jeu de positions CLO/ABS sans anomalies."""
    securities = [
        ("CLO_EUR_CORE", "XS2451982301", "Euro CLO 2024-1", "CLO Debt", "EUR", "AAA", date(2034, 4, 15)),
        ("CLO_EUR_CORE", "XS2451982483", "Euro CLO 2024-2", "CLO Debt", "EUR", "AA", date(2034, 4, 15)),
        ("CLO_EUR_CORE", "XS2598104412", "Euro CLO 2024-3", "CLO Debt", "EUR", "A", date(2035, 7, 20)),
        ("CLO_EUR_CORE", "XS2612049811", "Euro CLO 2025-1", "CLO Debt", "EUR", "BBB", date(2036, 1, 15)),
        ("CLO_EUR_CORE", "XS2645120089", "Euro CLO 2025-2", "CLO Debt", "EUR", "BB", date(2036, 10, 25)),
        ("CLO_EUR_CORE", "XS2690451120", "Euro CLO 2024-1 Equity", "CLO Equity", "EUR", "NR", date(2037, 4, 15)),
        ("ABS_EUR_IG", "XS2388112204", "DE Auto ABS 2024-1", "ABS", "EUR", "AAA", date(2030, 6, 20)),
        ("ABS_EUR_IG", "XS2411223309", "NL RMBS 2024-1", "ABS", "EUR", "AAA", date(2032, 9, 22)),
        ("ABS_EUR_IG", "FR001400ABC1", "FR Consumer ABS 2024-1", "ABS", "EUR", "AA", date(2029, 11, 25)),
        ("ABS_EUR_IG", "IT0005591234", "IT Consumer ABS 2024-1", "ABS", "EUR", "A", date(2031, 3, 27)),
        ("ABS_EUR_IG", "XS2555001198", "UK RMBS 2024-1", "ABS", "GBP", "AAA", date(2033, 5, 18)),
        ("ABS_EUR_IG", "XS2577889901", "UK RMBS 2025-1", "ABS", "GBP", "BBB", date(2033, 8, 18)),
        ("CLO_USD_CORE", "US12565KAA16", "US CLO 2024-1", "CLO Debt", "USD", "AAA", date(2035, 1, 20)),
        ("CLO_USD_CORE", "US67115PAB40", "US CLO 2024-2", "CLO Debt", "USD", "A", date(2035, 10, 20)),
        ("CLO_USD_CORE", "US04018CAE93", "US CLO 2025-1", "CLO Debt", "USD", "BBB", date(2036, 7, 15)),
        ("CLO_USD_CORE", "US74981EAD58", "US CLO 2025-2", "CLO Debt", "USD", "B", date(2036, 4, 20)),
        ("CLO_USD_CORE", "US671230AA45", "US CLO 2024-1 Equity", "CLO Equity", "USD", "NR", date(2036, 4, 20)),
        ("CLO_EUR_CORE", "IE0009876543", "Euro CLO 2025-1 Equity", "CLO Equity", "EUR", "NR", date(2037, 7, 20)),
    ]

    nominal_choices = [1_000_000.0, 1_500_000.0, 2_000_000.0, 2_500_000.0, 3_000_000.0, 5_000_000.0]
    df = pd.DataFrame(securities, columns=["Portfolio", "ISIN", "SecurityName", "AssetType", "Currency", "Rating", "MaturityDate"])
    n = len(df)
    df["ValuationDate"] = VALUATION_DATE
    df["Nominal"] = np.random.choice(nominal_choices, size=n)
    df["MarketPrice"] = np.round(np.random.uniform(95.0, 102.0, size=n), 2)
    df["BookPrice"] = np.round(df["MarketPrice"] + np.random.uniform(-1.5, 1.5, size=n), 2)
    return df[POSITION_COLUMNS]

def build_previous_prices(positions_df: pd.DataFrame) -> pd.DataFrame:
    """Construit l'historique des prix de la veille avec de faibles variations normales (±1,2 %)."""
    sources = ["Bloomberg", "Markit"]
    n = len(positions_df)
    daily_noise = np.random.uniform(-0.012, 0.012, size=n)
    df = pd.DataFrame({"ISIN": positions_df["ISIN"], "PreviousDate": PREVIOUS_DATE, "PreviousPrice": np.round(positions_df["MarketPrice"] * (1.0 - daily_noise), 2), "PriceSource": np.random.choice(sources, size=n)})
    return df[PREVIOUS_PRICE_COLUMNS]

def build_cashflows(positions_df: pd.DataFrame) -> pd.DataFrame:
    """Construit un calendrier de cashflows passés, sous 30 jours et au-delà de 30 jours."""
    # Planning prédéfini : index de position, décalage en jours vs ValuationDate, type, statut
    schedule = [
        (0, -10, "Coupon", "Paid"),
        (6, -5, "Principal", "Paid"),
        (12, -3, "Coupon", "Paid"),
        (0, 4, "Coupon", "Confirmed"),
        (1, 4, "Coupon", "Confirmed"),
        (2, 8, "Coupon", "Confirmed"),
        (3, 12, "Coupon", "Forecast"),
        (5, 15, "Coupon", "Forecast"),
        (6, 18, "Coupon", "Confirmed"),
        (6, 18, "Principal", "Confirmed"),
        (7, 21, "Coupon", "Confirmed"),
        (8, 22, "Fee", "Confirmed"),
        (10, 25, "Coupon", "Forecast"),
        (12, 27, "Coupon", "Confirmed"),
        (14, 29, "Coupon", "Forecast"),
        (16, 30, "Coupon", "Forecast"),
        (4, 45, "Coupon", "Forecast"),
        (9, 52, "Principal", "Forecast"),
        (13, 60, "Coupon", "Forecast"),
        (17, 75, "Fee", "Forecast"),
    ]

    rows = []
    for pos_idx, day_offset, cf_type, status in schedule:
        pos = positions_df.iloc[pos_idx]
        nominal = pos["Nominal"]
        if cf_type == "Coupon":
            amount = round(nominal * np.random.uniform(0.010, 0.025), 2)
        elif cf_type == "Principal":
            amount = round(nominal * np.random.uniform(0.04, 0.08), 2)
        else:
            amount = round(np.random.uniform(5_000.0, 25_000.0), 2)
        rows.append({"Portfolio": pos["Portfolio"], "ISIN": pos["ISIN"], "CashflowDate": VALUATION_DATE + timedelta(days=day_offset), "CashflowType": cf_type, "Currency": pos["Currency"], "Amount": amount, "Status": status})

    return pd.DataFrame(rows, columns=CASHFLOW_COLUMNS)

def inject_anomalies(positions_df: pd.DataFrame, previous_prices_df: pd.DataFrame, cashflows_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Injecte exactement 6 types d'anomalies volontaires dans les trois tables."""
    # Évite de modifier les DataFrames initiaux
    positions = positions_df.copy()
    previous_prices = previous_prices_df.copy()
    cashflows = cashflows_df.copy()

    # 1. Doublon de position : on recopie la première position
    duplicate_row = positions.iloc[[0]].copy()
    positions = pd.concat([positions, duplicate_row], ignore_index=True)

    # 2. Prix de marché manquant sur la position d'index 2
    positions.loc[2, "MarketPrice"] = np.nan

    # 3. Nominal négatif sur la position d'index 7
    positions.loc[7, "Nominal"] = -500_000.0

    # 4. Nouveau titre sans historique de prix (présent dans positions, absent de previous_prices)
    new_security = pd.DataFrame(
        [
            {
                "ValuationDate": VALUATION_DATE,
                "Portfolio": "CLO_EUR_CORE",
                "ISIN": "XS2899001122",
                "SecurityName": "Euro CLO 2025-3", 
                "AssetType": "CLO Debt",
                "Currency": "EUR",
                "Nominal": 2_000_000.0,
                "BookPrice": 99.50,
                "MarketPrice": 99.80,
                "Rating": "AA",
                "MaturityDate": date(2037, 1, 20),
            }
        ],
        columns=POSITION_COLUMNS)

    positions = pd.concat([positions, new_security], ignore_index=True)

    # 5. Variation importante de prix
    debt_isin = positions.loc[1, "ISIN"]
    debt_market_price = positions.loc[1, "MarketPrice"]
    # On augmente le prix d'hier de 8 % pour provoquer une baisse aujourd'hui
    previous_prices.loc[previous_prices["ISIN"] == debt_isin, "PreviousPrice"] = round(debt_market_price * 1.08, 2)

    equity_isin = positions.loc[16, "ISIN"]
    equity_market_price = positions.loc[16, "MarketPrice"]
    # On baisse le prix d'hier de 20 % pour provoquer une hausse aujourd'hui
    previous_prices.loc[previous_prices["ISIN"] == equity_isin, "PreviousPrice"] = round(equity_market_price * 0.80, 2)

    # 6. Cashflow dont la date est passée mais dont le statut reste "Forecast"
    stale_cashflow = pd.DataFrame([{"Portfolio": positions.loc[11, "Portfolio"], "ISIN": positions.loc[11, "ISIN"], "CashflowDate": VALUATION_DATE - timedelta(days=7), "CashflowType": "Coupon", "Currency": positions.loc[11, "Currency"], "Amount": 28_500.00, "Status": "Forecast"}], columns=CASHFLOW_COLUMNS)
    cashflows = pd.concat([cashflows, stale_cashflow], ignore_index=True)
    
    return positions, previous_prices, cashflows

def main():
    """Génère les données synthétiques, injecte les anomalies et écrit les 3 fichiers Excel."""
    np.random.seed(42)
    positions_base = build_base_positions()
    previous_prices_base = build_previous_prices(positions_base)
    cashflows_base = build_cashflows(positions_base)
    positions_df, previous_prices_df, cashflows_df = inject_anomalies(positions_base, previous_prices_base, cashflows_base)

    positions_df.to_excel(INPUTS_DIR / "positions.xlsx", index=False, engine="openpyxl")
    previous_prices_df.to_excel(INPUTS_DIR / "previous_prices.xlsx", index=False, engine="openpyxl")
    cashflows_df.to_excel(INPUTS_DIR / "cashflows.xlsx", index=False, engine="openpyxl")
    print(f"Fichiers générés dans : {INPUTS_DIR}")
    print(f"- positions.xlsx       : {len(positions_df)} lignes")
    print(f"- previous_prices.xlsx : {len(previous_prices_df)} lignes")
    print(f"- cashflows.xlsx       : {len(cashflows_df)} lignes")

if __name__ == "__main__":
    main()