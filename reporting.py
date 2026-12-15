# -*- coding: utf-8 -*-
"""
Application Streamlit — Pilotage Commercial & Reporting DCM (STAR Madagascar)
Permet de visualiser les KPIs en temps réel et de générer/télécharger les 3 présentations PPTX.
Lancement local : streamlit run streamlit_app.py
"""

import datetime
import sys
from pathlib import Path
import streamlit as st

# Assure la résolution des imports locaux (racine du dépôt ou sous-dossier star_dcm_reporting/)
_APP_DIR = Path(__file__).resolve().parent
for _candidate in (_APP_DIR, _APP_DIR / "star_dcm_reporting"):
    if (_candidate / "config.py").exists() and str(_candidate) not in sys.path:
        sys.path.insert(0, str(_candidate))

from config import DATA_DIR, OUTPUT_DIR
from data_generator import generate_all_data
from kpi_engine import KPIEngine
from charts_factory import (
    chart_credit_evolution,
    chart_deconsignation_12m,
    chart_dn_courbe_hebdo,
    chart_historique_1993_2026,
    chart_qa_na_regularite,
    chart_saisonnalite_3ans,
    chart_segment_bars,
    chart_sop_12m,
    chart_stock_cageots,
    chart_ventes_journalieres,
)
from generate_codir_hebdo import generate_codir_hebdo
from generate_cocor import generate_cocor
from generate_mensuel import generate_mensuel

# ==============================================================================
# CONFIGURATION DE LA PAGE
# ==============================================================================
st.set_page_config(
    page_title="STAR Madagascar — Reporting DCM",
    page_icon="🍺",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .main-header {
        background: linear-gradient(90deg, #1A1F2B 0%, #B0040E 100%);
        padding: 1.2rem 1.5rem;
        border-radius: 10px;
        color: white;
        margin-bottom: 1.2rem;
    }
    .main-header h1 { margin: 0; font-size: 1.7rem; }
    .main-header p { margin: 0.25rem 0 0 0; opacity: 0.9; font-size: 0.95rem; }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(show_spinner="Chargement du socle de données STAR DCM...")
def ensure_data_and_load(ref_date_str: str):
    if not (DATA_DIR / "fact_ventes_journalieres.parquet").exists():
        generate_all_data()
    return KPIEngine(ref_date_str=ref_date_str)


# ==============================================================================
# SIDEBAR — PARAMÈTRES & EXPORT PPTX
# ==============================================================================
with st.sidebar:
    st.markdown("### ⚙️ Paramètres de Pilotage")
    ref_date = st.date_input(
        "Date d'arrêté",
        value=datetime.date(2026, 11, 30),
        min_value=datetime.date(2024, 1, 1),
        max_value=datetime.date(2026, 11, 30),
    )
    ref_date_str = ref_date.strftime("%Y-%m-%d")

    if st.button("🔄 Régénérer les données (/data)", use_container_width=True):
        with st.spinner("Génération du modèle en étoile..."):
            generate_all_data()
            st.cache_data.clear()
        st.success("Données régénérées avec succès !")

    st.divider()
    st.markdown("### 📊 Export Présentations PPTX")

kpi = ensure_data_and_load(ref_date_str)
g = kpi.get_global_kpis()
j = kpi.jours_info

with st.sidebar:
    if st.button("📥 Générer CODIR Hebdo (7 slides)", use_container_width=True):
        p = generate_codir_hebdo(kpi, OUTPUT_DIR)
        st.download_button("Télécharger CODIR PPTX", data=p.read_bytes(), file_name=p.name, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)

    if st.button("📥 Générer COCOR DCM (17 slides)", use_container_width=True):
        p = generate_cocor(kpi, OUTPUT_DIR)
        st.download_button("Télécharger COCOR PPTX", data=p.read_bytes(), file_name=p.name, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)

    if st.button("📥 Générer Mensuel (28 slides)", use_container_width=True):
        p = generate_mensuel(kpi, OUTPUT_DIR)
        st.download_button("Télécharger Mensuel PPTX", data=p.read_bytes(), file_name=p.name, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)


# ==============================================================================
# EN-TÊTE & KPIs PRINCIPAUX
# ==============================================================================
st.markdown(
    f"""
    <div class="main-header">
        <h1>STAR Madagascar — Pilotage Commercial DCM</h1>
        <p>Situation au {kpi.ref_date.strftime('%d/%m/%Y')} ({kpi.semaine_iso}) • Jours ouvrés : {j['jours_travailles']} / {j['jours_ouvres_mois']} ({j['avancement_temps_pct']:.1f}%)</p>
    </div>
    """,
    unsafe_allow_html=True,
)

c1, c2, c3, c4 = st.columns(4)
c1.metric(f"Volume {kpi.mois_nom}", f"{g['hl_mois']:,.0f} HL".replace(",", " "), f"{g['vs_a1_mois_pct']:+.1f}% vs A-1")
c2.metric("Extrapolation Mois", f"{g['extrap_mois']:,.0f} HL".replace(",", " "), f"{g['extrap_vs_r0_pct']:+.1f}% vs R0")
c3.metric("Cumul YTD", f"{g['hl_ytd']/1e6:.2f} M HL", f"{g['vs_a1_ytd_pct']:+.1f}% vs A-1")
c4.metric("CA Mois", f"{g['ca_mois_milliard']:.1f} Mds Ar", f"YTD : {g['ca_ytd_milliard']:.1f} Mds Ar")

# ==============================================================================
# ONGLETS ANALYTIQUES
# ==============================================================================
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📈 Ventes & S&OP",
    "🗺️ Segments, DRV & Agences",
    "🎯 DN, QA/NA & Régularité",
    "📦 Supply & Ruptures",
    "♻️ Déconsignation & Crédit",
])

with tab1:
    col_a, col_b = st.columns(2)
    with col_a:
        st.subheader("Tendance Journalière & Extrapolation")
        st.image(chart_ventes_journalieres(kpi.get_daily_sales_series(), g["r0_mois"], "st_daily.png"), use_container_width=True)
    with col_b:
        st.subheader("Saisonnalité 2024–2026")
        st.image(chart_saisonnalite_3ans(kpi.ventes_enr, "st_sais.png"), use_container_width=True)

    st.subheader("Prévisions S&OP 12 Mois Glissants")
    st.image(chart_sop_12m(kpi.get_sop_12m_rolling(), "st_sop12.png"), use_container_width=True)

    st.subheader("Historique Long Terme (1993–2026)")
    st.image(chart_historique_1993_2026(kpi.get_historique_annuel(), "st_hist.png"), use_container_width=True)

with tab2:
    col1, col2 = st.columns([1, 1.2])
    df_seg = kpi.get_breakdown("segment", "MOIS")
    with col1:
        st.subheader("Mix par Segment")
        st.image(chart_segment_bars(df_seg, "st_seg.png"), use_container_width=True)
    with col2:
        st.subheader("Tableau Segments (Mois)")
        st.dataframe(df_seg[["segment", "hl_n", "poids_n_pct", "vs_a1_pct", "vs_r0_pct", "ecart_mix_pts"]].round(2), use_container_width=True)

    st.subheader("Performance des 17 Agences (Mois)")
    df_ag = kpi.get_breakdown("code_agence", "MOIS").merge(kpi.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence")
    st.dataframe(df_ag[["nom_agence", "drv_region", "hl_n", "poids_n_pct", "vs_a1_pct", "vs_r0_pct"]].round(2), use_container_width=True)

with tab3:
    dn = kpi.get_dn_summary()
    col_d1, col_d2 = st.columns(2)
    with col_d1:
        st.subheader("Courbe DN Cumulative Hebdomadaire")
        st.image(chart_dn_courbe_hebdo(dn["trend_hebdo"], "st_dn.png"), use_container_width=True)
    with col_d2:
        st.subheader("QA/NA & Taux de Régularité")
        st.image(chart_qa_na_regularite(dn["trend_hebdo"], "st_qa.png"), use_container_width=True)
    st.subheader(f"Détail par Typologie PDV ({dn['latest_week']})")
    st.dataframe(dn["by_typo"].round(2), use_container_width=True)

with tab4:
    stk = kpi.get_stocks_summary()
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Stock APY", f"{stk['stock_apy']:,.0f} HL".replace(",", " "))
    k2.metric("Stock DIE", f"{stk['stock_die']:,.0f} HL".replace(",", " "))
    k3.metric("Parc Cageots", f"{stk['stock_cageots']:,.0f}".replace(",", " "), f"{stk['couv_cageots_j']:.1f} j")
    k4.metric("Ruptures PV", f"{stk['rupture_pv_total_hl']:,.0f} HL".replace(",", " "), f"{stk['nb_lignes_rupture']} ruptures")

    st.image(chart_stock_cageots(stk["trend_df"], "st_cag.png"), use_container_width=True)
    st.subheader("Alertes Stocks Critiques & Ruptures")
    st.dataframe(stk["alertes_df"][["nom_agence", "drv_region", "sku_nom", "stock_restant_ag", "couverture_jours", "prevision_arrivee_jours", "statut_agence"]], use_container_width=True)

with tab5:
    dc = kpi.get_deconsignation_summary()
    cred = kpi.get_credit_summary()
    c_dc, c_cr = st.columns(2)
    with c_dc:
        st.subheader("Déconsignation 12 Mois Glissants")
        st.image(chart_deconsignation_12m(dc["trend_12m"], "st_dc.png"), use_container_width=True)
    with c_cr:
        st.subheader("Évolution Crédit Clients")
        st.image(chart_credit_evolution(cred["trend_annee"], "st_cred.png"), use_container_width=True)
    st.subheader("Plans d'Action 1=1 par Agence")
    st.dataframe(dc["agences_1_egal_1"][["nom_agence", "drv_region", "taux_dc_pct", "ecart_dc_cols", "nb_ds_impactants", "action_1_egal_1"]], use_container_width=True)
