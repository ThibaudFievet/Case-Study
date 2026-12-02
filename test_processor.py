"""Script simple pour tester ``processor.py`` sur les fichiers synthétiques de ``data/inputs``."""

from pathlib import Path
from processor import load_inputs, process_portfolio_controls

# Dossier contenant les 3 fichiers Excel de test
inputs_dir = Path("data/inputs")

positions_df, previous_prices_df, cashflows_df = load_inputs(inputs_dir / "positions.xlsx", inputs_dir / "previous_prices.xlsx", inputs_dir / "cashflows.xlsx")
result = process_portfolio_controls(positions_df, previous_prices_df, cashflows_df)

summary = result["summary"]
print("Valorisation :", summary["valuation_date"])
print("Positions :", summary["total_positions"], "| Uniques :", summary["unique_positions"])
print("Exceptions :", summary["total_exceptions"], "->", summary["exceptions_by_severity"])
print("Cashflows à venir :", summary["upcoming_cashflows_count"])

print("\n EXCEPTIONS ")
print(result["exceptions"][["Portfolio", "ISIN", "AnomalyType", "Severity", "ObservedValue"]])

assert summary["total_positions"] == 20
assert summary["unique_positions"] == 19
assert summary["total_exceptions"] == 7
assert summary["exceptions_by_severity"] == {"Critical": 3, "Warning": 3, "Information": 1}
assert summary["upcoming_cashflows_count"] == 13
print("\nTest OK !")