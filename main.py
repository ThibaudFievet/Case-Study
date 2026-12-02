"""
Interface principale Streamlit pour le contrôle de portefeuilles CLO/ABS.

Permet de charger les trois fichiers Excel, modifier les règles de contrôle, lancer les traitements de ``processor.py``, explorer les résultats et télécharger le reporting Excel généré par ``excel_io.py``.
"""

from pathlib import Path
import streamlit as st
from processor import (RULE_LABELS, SEVERITY_LEVELS, create_default_rules, load_inputs, process_portfolio_controls, validate_inputs)
from excel_io import build_excel_report

DEFAULT_INPUTS_DIR = Path("data/inputs")

def build_rules_from_sidebar():
    """Affiche les paramètres dans la barre latérale et remplit le dictionnaire de règles."""
    rules = create_default_rules()

    st.subheader("2. Seuils et options")
    rules["price_thresholds_pct"]["CLO Debt"] = st.number_input("Seuil prix CLO Debt (%)", min_value=0.0, max_value=100.0, value=5.0, step=0.5)
    rules["price_thresholds_pct"]["ABS"] = st.number_input("Seuil prix ABS (%)", min_value=0.0, max_value=100.0, value=5.0, step=0.5)
    rules["price_thresholds_pct"]["CLO Equity"] = st.number_input("Seuil prix CLO Equity (%)", min_value=0.0, max_value=100.0, value=15.0, step=0.5)
    rules["cashflow_horizon_days"] = st.number_input("Horizon cashflows (jours)", min_value=1, max_value=365, value=30, step=1)
    rules["allow_zero_nominal"] = st.checkbox("Autoriser un nominal égal à 0", value=False)
    rules["treat_nr_as_missing"] = st.checkbox("Considérer 'NR' comme Rating manquant", value=False)

    with st.expander("3. Règles et sévérités"):
        for code, label in RULE_LABELS.items():
            # Savoir si la règle est activée
            rules["enabled_rules"][code] = st.checkbox(label, value=True)
            # Permet de récupérer la sévérité par défaut
            default_sev = rules["rule_severities"][code]
            # st.selectbox attend la position (0, 1 ou 2) de la valeur par défaut dans SEVERITY_LEVELS d'où l'utilisation de .index
            rules["rule_severities"][code] = st.selectbox("Sévérité", SEVERITY_LEVELS, index=SEVERITY_LEVELS.index(default_sev), key=code, label_visibility="collapsed")

    return rules

def show_executive_summary(summary):
    """Affiche les indicateurs clés de l'Executive Summary."""
    st.subheader(f"Executive Summary (Valorisation au {summary['valuation_date']})")
    severities = summary["exceptions_by_severity"]

    # Découpe en 6 colonnes pour afficher les indicateurs clés en ligne et non en colonne
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    # 3ème argument correspond au delta (partie en dessous de la case) d'où mise en forme
    col1.metric("Positions analysées", summary["total_positions"], f"{summary['unique_positions']} uniques", delta_arrow="off")
    col2.metric("Nominal total (brut)", f"{summary['total_nominal']:,.0f}")
    col3.metric("Total anomalies", summary["total_exceptions"])
    col4.metric("Critical", severities["Critical"])
    col5.metric("Warning", severities["Warning"])
    col6.metric("Information", severities["Information"])

    currency_parts = []
    # .items() parcourt chaque paire du dico et non pas uniquement les clés, ex. ("EUR", 31000000.0)
    for currency, amount in summary["nominal_by_currency"].items():
        currency_parts.append(f"{currency} : {amount:,.0f}")
    if currency_parts:
        # " | ".join(...) colle la liste en une phrase (ex. "EUR : 31,000,000 | GBP : 4,500,000")
        st.caption("Nominal par devise (sans conversion FX) : " + " | ".join(currency_parts))

def show_exceptions_tab(exceptions_df):
    """Affiche les anomalies avec des filtres dynamiques."""
    if exceptions_df.empty:
        st.success("Aucune anomalie détectée avec les règles actuelles.")
        return

    col1, col2, col3, col4 = st.columns(4)
    portfolios = sorted(exceptions_df["Portfolio"].dropna().unique())
    asset_types = sorted(exceptions_df["AssetType"].dropna().unique())
    anomaly_types = sorted(exceptions_df["AnomalyType"].dropna().unique())

    sel_ptf = col1.multiselect("Portefeuille", portfolios, default=portfolios)
    sel_type = col2.multiselect("Type d'actif", asset_types, default=asset_types)
    sel_sev = col3.multiselect("Sévérité", SEVERITY_LEVELS, default=SEVERITY_LEVELS)
    sel_anom = col4.multiselect("Type d'anomalie", anomaly_types, default=anomaly_types)

    filtered = exceptions_df[exceptions_df["Portfolio"].isin(sel_ptf)]
    filtered = filtered[filtered["AssetType"].isin(sel_type)]
    filtered = filtered[filtered["Severity"].isin(sel_sev)]
    filtered = filtered[filtered["AnomalyType"].isin(sel_anom)]

    st.write(f"**{len(filtered)} anomalie(s) affichée(s)** sur {len(exceptions_df)}")
    st.dataframe(filtered, hide_index=True)

def show_price_movements_tab(price_df):
    """Affiche les variations de prix et dépassements de seuil."""
    only_breaches = st.checkbox("Afficher uniquement les dépassements de seuil", value=False)
    view_df = price_df[price_df["ThresholdBreached"]] if only_breaches else price_df

    st.dataframe(view_df, hide_index=True, column_config={"PctChange": st.column_config.NumberColumn("Variation (%)", format="percent"), "ApplicableThreshold": st.column_config.NumberColumn("Seuil (%)", format="percent")})

def show_cashflows_tab(upcoming_df, summary):
    """Affiche les cashflows attendus sur l'horizon configuré."""
    horizon = summary["cashflow_horizon_days"]
    st.write(f"**{len(upcoming_df)} cashflow(s) attendu(s)** dans les {horizon} prochains jours")

    currency_parts = []
    for currency, amount in summary["upcoming_cashflows_by_currency"].items():
        currency_parts.append(f"{currency} : {amount:,.2f}")
    if currency_parts:
        st.caption("Total attendu par devise : " + " | ".join(currency_parts))
    st.dataframe(upcoming_df, hide_index=True)

def main():
    st.set_page_config(page_title="Contrôle CLO / ABS", layout="wide")
    st.title("Outil de contrôle de portefeuilles CLO / ABS")

    with st.sidebar:
        st.subheader("1. Fichiers d'entrée (.xlsx)")
        use_sample = st.checkbox("Utiliser les fichiers synthétiques (data/inputs)", value=True)

        if use_sample:
            pos_src = DEFAULT_INPUTS_DIR / "positions.xlsx"
            prev_src = DEFAULT_INPUTS_DIR / "previous_prices.xlsx"
            cf_src = DEFAULT_INPUTS_DIR / "cashflows.xlsx"
        else:
            pos_src = st.file_uploader("positions.xlsx", type=["xlsx"])
            prev_src = st.file_uploader("previous_prices.xlsx", type=["xlsx"])
            cf_src = st.file_uploader("cashflows.xlsx", type=["xlsx"])

        rules = build_rules_from_sidebar()
        run_clicked = st.button("Lancer les traitements", type="primary", width="stretch")

    if run_clicked:
        if pos_src is None or prev_src is None or cf_src is None:
            st.error("Merci de charger les trois fichiers Excel avant de lancer les contrôles.")
            return
        try:
            positions_df, previous_prices_df, cashflows_df = load_inputs(pos_src, prev_src, cf_src)
        except ValueError as e:
            st.error(str(e))
            return

        report = validate_inputs(positions_df, previous_prices_df, cashflows_df)
        if not report["is_valid"]:
            for err in report["errors"]:
                st.error(err)
            return

        st.session_state["result"] = process_portfolio_controls(positions_df, previous_prices_df, cashflows_df, rules=rules)

    # Gérer l'état de l'application
    if "result" not in st.session_state:
        st.info("Chargez les fichiers dans la barre latérale puis cliquez sur **Lancer les traitements**.")
        return

    result = st.session_state["result"]
    show_executive_summary(result["summary"])

    tab_exc, tab_px, tab_cf, tab_dq = st.tabs(["Anomalies", "Mouvements de prix", "Cashflows à venir", "Data Quality"])
    with tab_exc:
        show_exceptions_tab(result["exceptions"])
    with tab_px:
        show_price_movements_tab(result["price_movements"])
    with tab_cf:
        show_cashflows_tab(result["upcoming_cashflows"], result["summary"])
    with tab_dq:
        st.dataframe(result["data_quality"], hide_index=True)

    st.divider()
    # Prépare l'Excel en RAM avant le clic (sans enregistrer sur le PC) pour que le navigateur télécharge dès qu'on clique
    excel_bytes = build_excel_report(result)
    st.download_button("Télécharger le reporting Excel", data=excel_bytes, file_name=f"reporting_{result['summary']['valuation_date']}.xlsx", width="stretch")

if __name__ == "__main__":
    main()