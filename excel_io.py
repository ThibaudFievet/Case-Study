"""
Générateur du reporting Excel automatisé pour le prototype CLO/ABS.

Produit un classeur directement exploitable avec 5 onglets :``Executive Summary``, ``Exceptions``, ``Price Movements``, ``Cashflows 30D``, ``Data Quality``

Codes de formatage Excel utilisés dans ce fichier :
    # "#,##0"          : entier avec séparateur de milliers (ex. 20 ; 1 250)
    # "#,##0.00"       : montant avec séparateur de milliers et 2 décimales (ex. 52 500 000,00)
    # "0.00"           : prix à 2 décimales (ex. 101,95)
    # "+0.00;-0.00;0.00" : variation signée (positif ; négatif ; zéro)
    # "0.00%"          : pourcentage à 2 décimales (ex. -0.0741 -> -7,41 %)
"""

from io import BytesIO

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1B4F3B")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=13, color="1B4F3B")
SECTION_FONT = Font(bold=True, size=11, color="1B4F3B")

STATUS_STYLES = {
    "Critical": (PatternFill("solid", fgColor="FDE2E1"), Font(bold=True, color="9B1C1C")),
    "Seuil dépassé": (PatternFill("solid", fgColor="FDE2E1"), Font(bold=True, color="9B1C1C")),
    "Anomalie détectée": (PatternFill("solid", fgColor="FDE2E1"), Font(bold=True, color="9B1C1C")),
    "Warning": (PatternFill("solid", fgColor="FEF3C7"), Font(bold=True, color="92400E")),
    "Information": (PatternFill("solid", fgColor="E0F2FE"), Font(bold=True, color="075985")),
    "OK": (PatternFill("solid", fgColor="DCFCE7"), Font(bold=True, color="166534")),
}

def format_table_sheet(ws, df, number_formats=None, highlight_col=None):
    """Applique en-têtes, volets figés, filtres auto, largeurs et formats numériques."""
    ws.freeze_panes = "A2"
    # Active les filtres Excel sur toute la plage utilisée (ex. "A1:H8")
    ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Associe chaque nom de colonne à son numéro dans Excel (ex: pour Exceptions, {"Portfolio": 1, "ISIN": 2,...)
    col_positions = {}
    for col_idx, col_name in enumerate(df.columns, start=1):
        col_positions[col_name] = col_idx

    if number_formats:
        for col_name, fmt in number_formats.items():
            col_idx = col_positions[col_name]
            # Parcourt toutes les lignes (à partir de la ligne 2 pour sauter l'en-tête)
            for row_idx in range(2, ws.max_row + 1):
                ws.cell(row=row_idx, column=col_idx).number_format = fmt

    if highlight_col:
        col_idx = col_positions[highlight_col]
        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            # Si le texte de la cellule a un style défini, récupère (fond, police) et l'applique
            if cell.value in STATUS_STYLES:
                fill, font = STATUS_STYLES[cell.value]
                cell.fill = fill
                cell.font = font

    # Ajuste la largeur de chaque colonne Excel selon son texte le plus long
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = len(str(col_name))
        for row_idx in range(2, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                # Garde la plus grande longueur entre l'en-tête et toutes les cellules de la colonne
                max_len = max(max_len, len(str(val)))
        # Convertit le n° en lettre Excel (1 -> "A"), ajoute 4 de marge et plafonne à 75
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 75)

def write_executive_summary(ws, summary):
    """Remplit et met en forme l'onglet ``Executive Summary``."""
    ws["A1"] = "Reporting de contrôle CLO / ABS - Executive Summary"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = f"Date de valorisation : {summary['valuation_date']}"

    severities = summary["exceptions_by_severity"]
    horizon = summary["cashflow_horizon_days"]

    rows = [
        # Tuple (str, str, None), None car aucun formatage numérique sur l'en-tête
        ("Indicateur", "Valeur", None),
        ("Positions analysées (lignes)", summary["total_positions"], "#,##0"),
        ("Positions uniques (Portfolio, ISIN)", summary["unique_positions"], "#,##0"),
        ("Nominal total brut (multi-devises)", summary["total_nominal"], "#,##0.00"),
        ("Nombre total d'anomalies", summary["total_exceptions"], "#,##0"),
        ("Anomalies - Critical", severities["Critical"], "#,##0"),
        ("Anomalies - Warning", severities["Warning"], "#,##0"),
        ("Anomalies - Information", severities["Information"], "#,##0"),
        ("Dépassements de seuil de prix", summary["price_breaches_count"], "#,##0"),
        ("Nouveaux titres sans historique de prix", summary["new_securities_count"], "#,##0"),
        (f"Cashflows attendus ({horizon} prochains jours)", summary["upcoming_cashflows_count"], "#,##0"),
    ]

    start_row = 4
    offset = 0
    for label, value, num_fmt in rows:
        row_idx = start_row + offset
        label_cell = ws.cell(row=row_idx, column=1, value=label)
        val_cell = ws.cell(row=row_idx, column=2, value=value)
        # Mise en forme des en-têtes
        if offset == 0:
            label_cell.fill = HEADER_FILL
            label_cell.font = HEADER_FONT
            val_cell.fill = HEADER_FILL
            val_cell.font = HEADER_FONT
        elif num_fmt:
            val_cell.number_format = num_fmt
        offset += 1

    next_row = start_row + len(rows) + 2
    # Liste de 2 tuples (str, dict)
    for title, data in [("Nominal par devise (sans conversion FX)", summary["nominal_by_currency"]), (f"Cashflows attendus à {horizon}J par devise", summary["upcoming_cashflows_by_currency"])]:
        ws.cell(row=next_row, column=1, value=title).font = SECTION_FONT
        next_row += 1
        col_idx = 1
        for header in ["Devise", "Montant"]:
            cell = ws.cell(row=next_row, column=col_idx, value=header)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            col_idx += 1
        next_row += 1
        for currency, amount in data.items():
            ws.cell(row=next_row, column=1, value=currency)
            amt_cell = ws.cell(row=next_row, column=2, value=amount)
            amt_cell.number_format = "#,##0.00"
            next_row += 1
        next_row += 1

    ws.column_dimensions["A"].width = 45
    ws.column_dimensions["B"].width = 22

def build_excel_report(result):
    """Génère le reporting Excel complet en mémoire et retourne ses octets."""
    # Fichier virtuel en RAM (évite d'écrire un fichier temporaire sur disque avant le téléchargement Streamlit)
    buffer = BytesIO()

    exceptions_df = result["exceptions"][["Portfolio", "ISIN", "SecurityName", "AssetType", "AnomalyType", "ObservedValue", "Severity", "Comment"]]
    price_df = result["price_movements"][["Portfolio", "ISIN", "SecurityName", "AssetType", "MarketPrice", "PreviousPrice", "AbsoluteChange", "PctChange", "ApplicableThreshold", "ControlStatus"]]
    cashflows_df = result["upcoming_cashflows"][["Portfolio", "ISIN", "SecurityName", "AssetType", "CashflowDate", "DaysToCashflow", "CashflowType", "Currency", "Amount", "Status"]]
    data_quality_df = result["data_quality"]

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary_ws = writer.book.create_sheet("Executive Summary")
        write_executive_summary(summary_ws, result["summary"])

        # Liste de 4 tuples : (nom_onglet: str, tableau: DataFrame, formats: dict | None, colonne_a_colorer: str | None)
        sheets = [
            ("Exceptions", exceptions_df, None, "Severity"),
            ("Price Movements", price_df, {"MarketPrice": "0.00", "PreviousPrice": "0.00", "AbsoluteChange": "+0.00;-0.00;0.00", "PctChange": "0.00%", "ApplicableThreshold": "0.00%"}, "ControlStatus"),
            ("Cashflows 30D", cashflows_df, {"CashflowDate": "yyyy-mm-dd", "Amount": "#,##0.00"}, None),
            ("Data Quality", data_quality_df, {"AnomaliesDetected": "#,##0"}, "Status"),
        ]

        for sheet_name, df, formats, highlight_col in sheets:
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            format_table_sheet(writer.sheets[sheet_name], df, number_formats=formats, highlight_col=highlight_col)

    # Extrait les octets bruts (.xlsx) contenus dans le fichier virtuel pour st.download_button
    return buffer.getvalue()