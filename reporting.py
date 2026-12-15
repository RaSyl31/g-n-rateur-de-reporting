# -*- coding: utf-8 -*-
"""
STAR Madagascar — Outil Automatisé de Reporting DCM (Version Monofichier Autonome Streamlit)
Contient : Configuration, Générateur de données, Moteur KPI, Graphiques, Générateurs PPTX (7/17/28 slides) et Interface Streamlit.
Déploiement GitHub / Streamlit Cloud : il suffit de ce fichier reporting.py + requirements.txt !
"""

import argparse
import datetime as dt
import sqlite3
import sys
from datetime import date
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


# ==============================================================================
# SECTION : config.py
# ==============================================================================

from pathlib import Path
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

# ==============================================================================
# CHEMINS DU PROJET
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
CHARTS_DIR = OUTPUT_DIR / "_charts_tmp"

DATA_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
CHARTS_DIR.mkdir(parents=True, exist_ok=True)

# ==============================================================================
# CHARTE GRAPHIQUE STAR MADAGASCAR
# ==============================================================================
HEX_COLORS = {
    "STAR_RED": "#E30613",
    "STAR_RED_DARK": "#B0040E",
    "STAR_DARK": "#1A1F2B",
    "KPI_GREEN": "#00843D",
    "LIGHT_GREEN": "#00FF00",
    "SOFT_GREEN_BG": "#E6F4EA",
    "ALERT_RED": "#FF0000",
    "SOFT_RED_BG": "#FDE8E8",
    "WARNING_AMBER": "#D97706",
    "SOFT_AMBER_BG": "#FEF3C7",
    "NEUTRAL_GRAY": "#64748B",
    "DARK_TEXT": "#1E293B",
    "LIGHT_BG": "#F8FAFC",
    "CARD_BG": "#F1F5F9",
    "BORDER_GRAY": "#CBD5E1",
    "WHITE": "#FFFFFF",
    "BLUE_ACCENT": "#0284C7",
    "TEAL_ACCENT": "#0D9488",
    "PURPLE_ACCENT": "#7C3AED",
}

def rgb(hex_str: str) -> RGBColor:
    """Convertit un code hexadécimal '#RRGGBB' en RGBColor."""
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

COLORS = {k: rgb(v) for k, v in HEX_COLORS.items()}

# Typographies
FONT_DISPLAY = "Calibri"
FONT_BODY = "Calibri"

# Dimensions Slide Widescreen 16:9
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
MARGIN_LEFT = Inches(0.45)
MARGIN_RIGHT = Inches(0.45)
CONTENT_WIDTH = Inches(12.433)

# ==============================================================================
# SEUILS DE MISE EN FORME CONDITIONNELLE
# ==============================================================================
THRESHOLDS = {
    "ecart_pct_positif": 0.0,       # >= 0% -> Vert KPI
    "ecart_pct_alerte": -0.05,      # < -5% -> Rouge alerte
    "couverture_critique_j": 7.0,   # <= 7 jours -> Critique
    "couverture_rupture_j": 2.0,    # <= 2 jours -> Rupture
    "taux_dc_cible_pct": 95.0,      # >= 95% -> Vert
    "taux_dc_alerte_pct": 88.0,     # < 88% -> Rouge
    "dn_cible_pct": 80.0,           # >= 80% de la cible -> Vert
}

# ==============================================================================
# MAPPING AGENCES & DRV (17 entités officielles)
# ==============================================================================
AGENCES_MAPPING = [
    {"code": "01-TNJ", "nom": "Tananarive (TNJ)", "drv": "Centre", "resp": "Robert", "poids": 0.245},
    {"code": "09-TMV", "nom": "Tamatave (TMV)", "drv": "Est", "resp": "Fidy", "poids": 0.125},
    {"code": "12-ABE", "nom": "Antsirabe (ABE)", "drv": "Centre", "resp": "Robert", "poids": 0.085},
    {"code": "07-MJG", "nom": "Majunga (MJG)", "drv": "Nord", "resp": "Alan/Benja", "poids": 0.075},
    {"code": "05-FNR", "nom": "Fianarantsoa (FNR)", "drv": "Sud", "resp": "Tolotra", "poids": 0.068},
    {"code": "03-DIE", "nom": "Diego-Suarez (DIE)", "drv": "Nord", "resp": "Alan/Benja", "poids": 0.062},
    {"code": "04-TUL", "nom": "Tuléar (TUL)", "drv": "Sud", "resp": "Tolotra", "poids": 0.058},
    {"code": "19-SBV", "nom": "Sambava (SBV)", "drv": "Nord", "resp": "Alan/Benja", "poids": 0.048},
    {"code": "21-NSB", "nom": "Nosy Be (NSB)", "drv": "Nord", "resp": "Alan/Benja", "poids": 0.038},
    {"code": "11-AND", "nom": "Andilamena / Alaotra (AND)", "drv": "Est", "resp": "Fidy", "poids": 0.035},
    {"code": "08-MNK", "nom": "Manakara (MNK)", "drv": "Est", "resp": "Fidy", "poids": 0.032},
    {"code": "24-FTD", "nom": "Fort-Dauphin (FTD)", "drv": "Sud", "resp": "Tolotra", "poids": 0.030},
    {"code": "18-ABJ", "nom": "Ambanja (ABJ)", "drv": "Nord", "resp": "Alan/Benja", "poids": 0.028},
    {"code": "23-MDV", "nom": "Morondava (MDV)", "drv": "Sud", "resp": "Tolotra", "poids": 0.025},
    {"code": "06-IHS", "nom": "Ihosy (IHS)", "drv": "Sud", "resp": "Tolotra", "poids": 0.020},
    {"code": "00-Export", "nom": "Export", "drv": "Export", "resp": "Export", "poids": 0.016},
    {"code": "00-Siege", "nom": "Siège / Grands Comptes", "drv": "Siege", "resp": "Siege", "poids": 0.010},
]

DRV_ORDER = ["Centre", "Nord", "Est", "Sud", "Export", "Siege"]

SEGMENTS_ORDER = ["1-BIERES", "2-BG", "3-ENERGY", "4-EAUX", "5-ALCOMIX", "7-VIN"]

SEGMENT_COLORS = {
    "1-BIERES": "#E30613",
    "2-BG": "#0284C7",
    "3-ENERGY": "#D97706",
    "4-EAUX": "#0D9488",
    "5-ALCOMIX": "#7C3AED",
    "7-VIN": "#9F1239",
}

MOIS_FR = {
    1: "Janvier", 2: "Février", 3: "Mars", 4: "Avril",
    5: "Mai", 6: "Juin", 7: "Juillet", 8: "Août",
    9: "Septembre", 10: "Octobre", 11: "Novembre", 12: "Décembre"
}

MOIS_COURTS_FR = {
    1: "Jan", 2: "Fév", 3: "Mar", 4: "Avr", 5: "Mai", 6: "Jun",
    7: "Jul", 8: "Aoû", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Déc"
}

# ==============================================================================
# SECTION : data_generator.py
# ==============================================================================

import sqlite3
from datetime import date, timedelta
import numpy as np
import pandas as pd


SEED = 42


def get_madagascar_holidays(year: int) -> set:
    """Retourne les jours fériés principaux à Madagascar pour une année donnée."""
    fixed = {
        date(year, 1, 1),   # Jour de l'an
        date(year, 3, 29),  # Martyrs 1947
        date(year, 5, 1),   # Fête du Travail
        date(year, 6, 26),  # Fête Nationale
        date(year, 8, 15),  # Assomption
        date(year, 11, 1),  # Toussaint
        date(year, 12, 25), # Noël
    }
    return fixed


def build_dim_temps() -> pd.DataFrame:
    """Construit la dimension Temps du 2024-01-01 au 2027-12-31."""
    dates = pd.date_range("2024-01-01", "2027-12-31", freq="D")
    holidays = set()
    for y in [2024, 2025, 2026, 2027]:
        holidays |= get_madagascar_holidays(y)

    rows = []
    jours_fr = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]
    for dt in dates:
        d = dt.date()
        iso = d.isocalendar()
        dow = d.weekday()  # 0=Lundi .. 6=Dimanche
        est_samedi = dow == 5
        est_dimanche = dow == 6
        est_ferie = d in holidays
        # Jour ouvré standard commercial (inclut samedi, exclut dimanche & férié)
        est_jour_ouvre = (not est_dimanche) and (not est_ferie)
        rows.append({
            "date": d.isoformat(),
            "annee": d.year,
            "mois": MOIS_FR[d.month],
            "num_mois": d.month,
            "semaine_iso": f"{iso[0]}-S{iso[1]:02d}",
            "jour_semaine": jours_fr[dow],
            "est_jour_ouvre": est_jour_ouvre,
            "est_samedi": est_samedi,
            "est_dimanche": est_dimanche,
            "est_ferie": est_ferie,
        })
    return pd.DataFrame(rows)


def build_dim_geographie() -> pd.DataFrame:
    """Construit la dimension Géographie (17 agences & DRV)."""
    return pd.DataFrame([
        {
            "code_agence": a["code"],
            "nom_agence": a["nom"],
            "drv_region": a["drv"],
            "responsable_drv": a["resp"],
        }
        for a in AGENCES_MAPPING
    ])


def build_dim_produit() -> pd.DataFrame:
    """Construit la dimension Produit (24 SKUs représentatifs STAR Madagascar)."""
    skus = [
        # 1-BIERES (~48% du volume)
        ("SKU001", "THB 65cl", "THB", "1-BIERES", "Bières Blondes", "VER", "65 Verte", 0.078, False, 0.230, 560000),
        ("SKU002", "THB 33cl CAN", "THB", "1-BIERES", "Bières Blondes", "CAN", "Perdu", 0.0792, False, 0.055, 760000),
        ("SKU003", "THB 50cl", "THB", "1-BIERES", "Bières Blondes", "VER", "Brune 50", 0.060, False, 0.048, 590000),
        ("SKU004", "FOSA 50cl CAN", "FOSA", "1-BIERES", "Bières Spéciales", "CAN", "Perdu", 0.120, True, 0.042, 790000),
        ("SKU005", "Queens 33cl VER", "Queens", "1-BIERES", "Bières Spéciales", "VER", "Verte 33", 0.0792, False, 0.038, 650000),
        ("SKU006", "Gold 50cl", "Gold", "1-BIERES", "Bières Premium", "VER", "Brune 50", 0.060, False, 0.032, 680000),
        ("SKU007", "THB Fût 30L", "THB", "1-BIERES", "Bières Pression", "FUT", "Perdu", 0.300, False, 0.022, 540000),
        ("SKU008", "SKOL 65cl", "SKOL", "1-BIERES", "Bières Blondes", "VER", "65 Verte", 0.078, False, 0.028, 530000),
        # 2-BG (~24% du volume)
        ("SKU009", "BBA 150cl PET", "BBA", "2-BG", "Boissons Gazeuses PET", "PET", "Perdu", 0.090, False, 0.075, 420000),
        ("SKU010", "BBA 35cl PET", "BBA", "2-BG", "Boissons Gazeuses PET", "PET", "Perdu", 0.084, False, 0.052, 470000),
        ("SKU011", "Coca-Cola 33cl VER", "Coca-Cola", "2-BG", "Boissons Gazeuses VER", "VER", "Verte 33", 0.0792, False, 0.048, 450000),
        ("SKU012", "Sprite 150cl PET", "Sprite", "2-BG", "Boissons Gazeuses PET", "PET", "Perdu", 0.090, False, 0.035, 420000),
        ("SKU013", "Fanta Orange 33cl CAN", "Fanta", "2-BG", "Boissons Gazeuses CAN", "CAN", "Perdu", 0.0792, False, 0.025, 510000),
        ("SKU014", "Caprice 30cl VER", "Caprice", "2-BG", "Boissons Gazeuses VER", "VER", "Verte 33", 0.072, True, 0.018, 490000),
        # 3-ENERGY (~6% du volume)
        ("SKU015", "XXL 33cl CAN", "XXL", "3-ENERGY", "Energy Drinks", "CAN", "Perdu", 0.0792, False, 0.028, 920000),
        ("SKU016", "XXL 30cl VER", "XXL", "3-ENERGY", "Energy Drinks", "VER", "Verte 33", 0.072, False, 0.018, 860000),
        ("SKU017", "XXL 35cl PET", "XXL", "3-ENERGY", "Energy Drinks", "PET", "Perdu", 0.084, True, 0.016, 840000),
        # 4-EAUX (~18% du volume)
        ("SKU018", "Eau Vive 150cl PET", "Eau Vive", "4-EAUX", "Eaux Plates", "PET", "Perdu", 0.090, False, 0.110, 210000),
        ("SKU019", "Eau Vive 50cl PET", "Eau Vive", "4-EAUX", "Eaux Plates", "PET", "Perdu", 0.060, False, 0.045, 250000),
        ("SKU020", "Cristalline 100cl PET", "Cristalline", "4-EAUX", "Eaux Gazeuses", "PET", "Perdu", 0.060, False, 0.022, 340000),
        # 5-ALCOMIX (~2.5% du volume)
        ("SKU021", "Booster Cider 33cl CAN", "Booster", "5-ALCOMIX", "Alcomix", "CAN", "Perdu", 0.0792, True, 0.014, 880000),
        ("SKU022", "THB Panaché 33cl VER", "THB", "5-ALCOMIX", "Alcomix", "VER", "Verte 33", 0.0792, False, 0.011, 720000),
        # 7-VIN (~1.5% du volume)
        ("SKU023", "Lazan'i Betsileo Rouge 75cl", "Lazan'i Betsileo", "7-VIN", "Vins Rouges", "VER", "65 Verte", 0.090, False, 0.009, 1150000),
        ("SKU024", "Clos Malaza Rosé 75cl", "Clos Malaza", "7-VIN", "Vins Rosés", "VER", "65 Verte", 0.090, False, 0.004, 1250000),
    ]
    df = pd.DataFrame(skus, columns=[
        "sku_id", "sku_nom", "marque", "segment", "sous_segment",
        "format", "type_emballage", "facteur_hl_par_col", "est_lancement",
        "_poids_base", "_prix_hl_ar"
    ])
    df["_poids_base"] = df["_poids_base"] / df["_poids_base"].sum()
    return df


def build_dim_canal_client(rng: np.random.Generator) -> pd.DataFrame:
    """Construit la dimension Canal / Client (~120 comptes/typologies représentatifs)."""
    configs = [
        ("Traditionnel", "G1 Distributeur STAR", "DS", 34),
        ("Traditionnel", "D32 CHR Distributeur", "CHR", 16),
        ("Traditionnel", "G1 Distributeur STAR", "Epi-bar", 14),
        ("Traditionnel", "G1 Distributeur STAR", "Epicerie", 14),
        ("Traditionnel", "G1 Distributeur STAR", "PPN", 8),
        ("Traditionnel", "G1 Distributeur STAR", "Gargotte", 8),
        ("Traditionnel", "G1 Distributeur STAR", "Kiosque", 6),
        ("Modern Trade", "S1 GMS", "GMS", 8),
        ("Modern Trade", "D30 Resto Premium", "CHR", 5),
        ("Modern Trade", "D13 Circuit Sélectif", "CHR", 4),
        ("Alternatif", "D60 Station Service", "SS", 5),
        ("Alternatif", "C3 Collectivité", "CHR", 4),
        ("Export", "Export Direct", "DS", 4),
    ]
    agences_trad = [a["code"] for a in AGENCES_MAPPING if a["code"] not in ("00-Export", "00-Siege")]
    rows = []
    cid = 1
    for macro, circuit, typo, count in configs:
        for i in range(count):
            if macro == "Export":
                ag = "00-Export"
                nom = f"Importateur Export {i+1}"
            elif macro == "Modern Trade" and i < 3:
                ag = "01-TNJ"
                nom = f"{typo} {circuit.split()[1]} #{cid:03d}"
            else:
                ag = agences_trad[cid % len(agences_trad)]
                nom = f"{typo} {ag.split('-')[1]} #{cid:03d}"
            rows.append({
                "client_id": f"CLI{cid:04d}",
                "nom_client_enseigne": nom,
                "canal_macro": macro,
                "circuit": circuit,
                "typologie_pdv": typo,
                "code_agence": ag,
            })
            cid += 1
    return pd.DataFrame(rows)


def build_dim_force_vente() -> pd.DataFrame:
    """Construit la dimension Force de Vente (MV et CS par agence)."""
    prenoms = ["Hery", "Mamy", "Tiana", "Rivo", "Lala", "Niry", "Fetra", "Sitraka", "Andry", "Tojo", "Koto", "Vola"]
    noms = ["Rakoto", "Randria", "Rasoanaivo", "Ravelo", "Andriana", "Razafy", "Rabe", "Rajaona"]
    rows = []
    idx = 1
    for a in AGENCES_MAPPING:
        code = a["code"]
        # 1 MV par agence (est_jpm=True pour grandes agences)
        rows.append({
            "matricule": f"FV{idx:03d}",
            "nom_complet": f"{prenoms[idx % len(prenoms)]} {noms[idx % len(noms)]}",
            "role": "MV",
            "est_jpm": a["poids"] >= 0.055,
            "code_agence": code,
        })
        idx += 1
        # 1 à 2 CS par agence
        nb_cs = 2 if a["poids"] >= 0.06 else 1
        for _ in range(nb_cs):
            rows.append({
                "matricule": f"FV{idx:03d}",
                "nom_complet": f"{prenoms[idx % len(prenoms)]} {noms[idx % len(noms)]}",
                "role": "CS",
                "est_jpm": False,
                "code_agence": code,
            })
            idx += 1
    return pd.DataFrame(rows)


def generate_all_data():
    rng = np.random.default_rng(SEED)

    dim_temps = build_dim_temps()
    dim_geo = build_dim_geographie()
    dim_prod_full = build_dim_produit()
    dim_prod = dim_prod_full.drop(columns=["_poids_base", "_prix_hl_ar"])
    dim_canal = build_dim_canal_client(rng)
    dim_fv = build_dim_force_vente()

    # ------------------------------------------------------------------
    # 1. FACT_HISTORIQUE_MENSUEL (1993 à 2026)
    # ------------------------------------------------------------------
    saisonnalite = {
        1: 0.90, 2: 0.80, 3: 0.88, 4: 0.86, 5: 0.84, 6: 0.82,
        7: 0.85, 8: 0.92, 9: 1.00, 10: 1.10, 11: 1.15, 12: 1.38
    }
    sais_norm = {m: v / np.mean(list(saisonnalite.values())) for m, v in saisonnalite.items()}

    hist_rows = []
    # Croissance tendancielle de 1.15M HL (1993) à ~4.30M HL (2026)
    for yr in range(1993, 2027):
        progress = (yr - 1993) / (2026 - 1993)
        # Légère inflexion COVID en 2020-2021
        covid_factor = 0.88 if yr == 2020 else (0.94 if yr == 2021 else 1.0)
        annual_base = (1_150_000 + 3_150_000 * (progress ** 1.12)) * covid_factor
        if yr == 2024:
            annual_base = 3_950_000
        elif yr == 2025:
            annual_base = 4_120_000
        elif yr == 2026:
            annual_base = 4_300_000

        for m in range(1, 13):
            noise = 1.0 + rng.normal(0, 0.015) if yr < 2024 else 1.0
            vol = round(annual_base / 12.0 * sais_norm[m] * noise, 1)
            hist_rows.append({
                "annee": yr,
                "mois": MOIS_FR[m],
                "num_mois": m,
                "volume_total_hl": vol,
            })
    fact_hist = pd.DataFrame(hist_rows)

    # ------------------------------------------------------------------
    # 2. FACT_OBJECTIFS_SOP (2024, 2025, 2026, 2027)
    # ------------------------------------------------------------------
    seg_weights = dim_prod_full.groupby("segment")["_poids_base"].sum().to_dict()
    seg_prices = dim_prod_full.groupby("segment")["_prix_hl_ar"].mean().to_dict()
    ag_weights = {a["code"]: a["poids"] for a in AGENCES_MAPPING}

    sop_rows = []
    annual_targets = {2024: 3_980_000, 2025: 4_150_000, 2026: 4_350_000, 2027: 4_580_000}
    for yr, yr_target in annual_targets.items():
        for m in range(1, 13):
            m_target = yr_target / 12.0 * sais_norm[m]
            for ag, ag_w in ag_weights.items():
                for seg, seg_w in seg_weights.items():
                    bu_r0 = m_target * ag_w * seg_w
                    r2 = bu_r0 * rng.uniform(0.985, 1.025)
                    sop = bu_r0 * rng.uniform(0.99, 1.03)
                    sop_rows.append({
                        "annee": yr,
                        "mois": MOIS_FR[m],
                        "num_mois": m,
                        "code_agence": ag,
                        "segment": seg,
                        "budget_r0_hl": round(bu_r0, 2),
                        "objectif_r2_hl": round(r2, 2),
                        "demand_plan_sop_hl": round(sop, 2),
                        "prix_moyen_cible_ar_hl": round(seg_prices[seg], 0),
                    })
    fact_sop = pd.DataFrame(sop_rows)

    # ------------------------------------------------------------------
    # 3. FACT_VENTES_JOURNALIERES (2024-01-01 au 2026-11-30)
    #    Strictement cohérente avec fact_historique_mensuel pour 2024-2026!
    # ------------------------------------------------------------------
    temps_sales = dim_temps[(dim_temps["annee"].isin([2024, 2025, 2026])) & (dim_temps["date"] <= "2026-11-30")].copy()
    temps_sales = temps_sales[temps_sales["est_jour_ouvre"]].copy()

    # Pré-mapper clients & force de vente par agence
    clients_by_ag = dim_canal.groupby("code_agence")["client_id"].apply(list).to_dict()
    all_clients = dim_canal["client_id"].tolist()
    fv_by_ag = dim_fv.groupby("code_agence")["matricule"].apply(list).to_dict()

    sku_ids = dim_prod_full["sku_id"].tolist()
    sku_weights = dim_prod_full["_poids_base"].values
    sku_factors = dim_prod_full.set_index("sku_id")["facteur_hl_par_col"].to_dict()
    sku_prices = dim_prod_full.set_index("sku_id")["_prix_hl_ar"].to_dict()

    # Facteur de réalisation mensuelle (pour avoir des écarts réalistes vs R0)
    hist_lookup = fact_hist.set_index(["annee", "num_mois"])["volume_total_hl"].to_dict()

    # On génère au grain (date_ouvrée x agence x sku_subset) pour garder une taille rapide & propre (~130k lignes)
    sales_chunks = []
    for (yr, m), grp in temps_sales.groupby(["annee", "num_mois"]):
        target_month_hl = hist_lookup[(yr, m)]
        dates_m = grp["date"].tolist()
        n_days = len(dates_m)
        # Bruit journalier + légère rampe fin de mois
        day_weights = np.linspace(0.92, 1.12, n_days) * rng.uniform(0.92, 1.08, n_days)
        day_weights /= day_weights.sum()

        # Matrice Agence x SKU pour ce mois
        ag_codes = [a["code"] for a in AGENCES_MAPPING]
        ag_w = np.array([a["poids"] for a in AGENCES_MAPPING])
        ag_noise = rng.uniform(0.93, 1.07, len(ag_codes))
        ag_w = (ag_w * ag_noise)
        ag_w /= ag_w.sum()

        sku_noise = rng.uniform(0.92, 1.08, len(sku_ids))
        sk_w = sku_weights * sku_noise
        sk_w /= sk_w.sum()

        for d_idx, d_str in enumerate(dates_m):
            day_hl = target_month_hl * day_weights[d_idx]
            # Produit extérieur ag_w x sk_w pour ce jour
            mat = np.outer(ag_w, sk_w) * day_hl
            for i_ag, ag in enumerate(ag_codes):
                cl_pool = clients_by_ag.get(ag, all_clients)
                fv_pool = fv_by_ag[ag]
                # Sélection des 12 principaux SKUs ou tous les 24 selon poids
                for i_sk, sku in enumerate(sku_ids):
                    vol_hl = float(mat[i_ag, i_sk])
                    if vol_hl < 0.05:
                        continue
                    cols = vol_hl / sku_factors[sku]
                    ca_ar = vol_hl * sku_prices[sku] * rng.uniform(0.98, 1.02)
                    cl = cl_pool[(d_idx + i_sk) % len(cl_pool)]
                    fv = fv_pool[(d_idx + i_sk) % len(fv_pool)]
                    type_v = "Direct" if (ag in ("01-TNJ", "09-TMV", "00-Siege") and i_sk % 3 == 0) else "Indirect"
                    sales_chunks.append((
                        d_str, ag, sku, cl, fv,
                        round(vol_hl, 3), round(cols, 1), round(ca_ar, 0),
                        int(max(1, round(cols / 18))), int(min(12, max(1, round(vol_hl / 5)))),
                        type_v
                    ))

    fact_ventes = pd.DataFrame(sales_chunks, columns=[
        "date", "code_agence", "sku_id", "client_id", "matricule_fv",
        "volume_hl", "volume_cols", "ca_ar", "nb_commandes", "nb_references_activees", "type_vente"
    ])

    # ------------------------------------------------------------------
    # 4. FACT_DECONSIGNATION (Mensuelle 2024-2026)
    # ------------------------------------------------------------------
    decons_rows = []
    emballages_dc = ["Global", "Brune 50", "Verte 33", "65 Verte"]
    actions_pool = [
        "Visite conjointe MV/DS + relance hebdo cageots",
        "Blocage partiel crédit emballage si taux < 88%",
        "Plan 1=1 actif sur tournées urbaines",
        "Inventaire contradictoire parc DS fin de mois",
        "Sensibilisation tri et retour emballages consignés",
    ]
    for yr in [2024, 2025, 2026]:
        max_m = 11 if yr == 2026 else 12
        for m in range(1, max_m + 1):
            dt_sit = (date(yr, m, 28)).isoformat()
            for a in AGENCES_MAPPING:
                if a["code"] in ("00-Export", "00-Siege"):
                    continue
                for emb in emballages_dc:
                    base_dc = 93.5 if emb == "Global" else (95.0 if emb == "65 Verte" else (91.5 if emb == "Verte 33" else 89.5))
                    taux = float(np.clip(base_dc + rng.normal(0, 3.8), 78.0, 102.0))
                    ecart_cols = int(round((taux - 95.0) * rng.uniform(120, 350)))
                    ecart_btls = ecart_cols * (12 if emb == "65 Verte" else 24)
                    for ptype in ["MOIS", "CUMUL_ANNEE", "12_MOIS_GLISSANT"]:
                        adj = 0.0 if ptype == "MOIS" else (0.6 if ptype == "CUMUL_ANNEE" else 1.1)
                        decons_rows.append({
                            "date_situation": dt_sit,
                            "annee": yr,
                            "num_mois": m,
                            "code_agence": a["code"],
                            "type_emballage": emb,
                            "periode_type": ptype,
                            "taux_dc_pct": round(min(103.0, taux + adj), 2),
                            "ecart_dc_btls": ecart_btls,
                            "ecart_dc_cols": ecart_cols,
                            "nb_ds_impactants": int(max(0, round((96.0 - taux) / 2.2))),
                            "action_1_egal_1": actions_pool[hash(a["code"] + emb) % len(actions_pool)],
                        })
    fact_decons = pd.DataFrame(decons_rows)

    # ------------------------------------------------------------------
    # 5. FACT_STOCKS_RUPTURES (Situations hebdomadaires 2026 + fin de mois)
    # ------------------------------------------------------------------
    stock_dates = pd.date_range("2026-01-05", "2026-11-30", freq="W-MON").strftime("%Y-%m-%d").tolist()
    if "2026-11-30" not in stock_dates:
        stock_dates.append("2026-11-30")
    top_skus = dim_prod_full["sku_id"].tolist()[:12]  # 12 SKUs principaux suivis en stock
    stock_rows = []
    for d_str in stock_dates:
        stock_apy = round(rng.uniform(42000, 68000), 0)
        stock_die = round(rng.uniform(14000, 26000), 0)
        stock_cag = round(rng.uniform(185000, 245000), 0)
        couv_cag = round(stock_cag / 14500.0, 1)
        for a in AGENCES_MAPPING:
            if a["code"] == "00-Siege":
                continue
            for sku in top_skus:
                couv = float(np.clip(rng.normal(13.5, 5.5), 0.5, 32.0))
                if a["code"] in ("24-FTD", "23-MDV", "06-IHS") and sku in ("SKU004", "SKU015", "SKU002"):
                    couv = float(rng.uniform(0.8, 5.5))
                statut = "Rupture" if couv <= 2.0 else ("Critique" if couv <= 7.0 else "OK")
                stock_rest = round(couv * 45.0 * a["poids"] * 10, 1)
                en_cours = round(rng.uniform(10, 180) if statut != "OK" else rng.uniform(0, 90), 1)
                prev_arr = int(rng.integers(1, 6)) if en_cours > 0 else 0
                rupt_pv = round(rng.uniform(40, 220), 1) if statut == "Rupture" else (round(rng.uniform(5, 45), 1) if statut == "Critique" else 0.0)
                taux_rupt = round(rupt_pv / 450.0 * 100.0, 2) if rupt_pv > 0 else 0.0
                stock_rows.append({
                    "date": d_str,
                    "code_agence": a["code"],
                    "sku_id": sku,
                    "stock_restant_ag": stock_rest,
                    "en_cours": en_cours,
                    "couverture_jours": round(couv, 1),
                    "prevision_arrivee_jours": prev_arr,
                    "statut_agence": statut,
                    "rupture_pv_hl": rupt_pv,
                    "taux_rupture_hecto_pct": taux_rupt,
                    "stock_usine_apy": stock_apy,
                    "stock_usine_die": stock_die,
                    "stock_cageots": stock_cag,
                    "couverture_cageots_j": couv_cag,
                })
    fact_stocks = pd.DataFrame(stock_rows)

    # ------------------------------------------------------------------
    # 6. FACT_CREDIT_CLIENTS (2024, 2025, 2026)
    # ------------------------------------------------------------------
    credit_rows = []
    for yr in [2024, 2025, 2026]:
        max_m = 11 if yr == 2026 else 12
        yr_mult = 1.0 if yr == 2024 else (1.06 if yr == 2025 else 1.11)
        for m in range(1, max_m + 1):
            encours = round(18.5e9 * yr_mult * sais_norm[m] * rng.uniform(0.95, 1.05), 0)
            univers = 1450
            nb_cred = int(round(320 * yr_mult * rng.uniform(0.95, 1.05)))
            duree = round(14.8 - (yr - 2024) * 0.6 + rng.normal(0, 0.4), 1)
            val_moy = round(encours / nb_cred, 0)
            poids_ca = round(26.5 - (yr - 2024) * 0.8 + rng.normal(0, 0.7), 2)
            hl_tot_m = hist_lookup[(yr, m)]
            poids_hl = round(poids_ca - 1.2, 2)
            hl_cred = round(hl_tot_m * poids_hl / 100.0, 1)
            credit_rows.append({
                "annee": yr,
                "num_mois": m,
                "mois": MOIS_FR[m],
                "encours_credit_ar": encours,
                "nb_clients_credit": nb_cred,
                "univers_clients": univers,
                "duree_moy_paiement_j": duree,
                "valeur_moy_credit_ar": val_moy,
                "poids_ca_pct": poids_ca,
                "hecto_a_credit": hl_cred,
                "poids_hecto_pct": poids_hl,
                "nb_ds_credit_ouvert": int(round(nb_cred * 0.62)),
            })
    fact_credit = pd.DataFrame(credit_rows)

    # ------------------------------------------------------------------
    # 7. FACT_DN_PENETRATION (Semaines 2026-S36 à 2026-S48 par SKU clé & typologie)
    # ------------------------------------------------------------------
    typos = [
        ("DS", 280, 95.0), ("GMS", 65, 92.0), ("Epi-bar", 4200, 72.0),
        ("Epicerie", 8500, 68.0), ("PPN", 5200, 58.0), ("Gargotte", 3100, 64.0),
        ("Kiosque", 1800, 55.0), ("SS", 190, 88.0), ("CHR", 1650, 78.0),
    ]
    dn_skus = ["SKU001", "SKU004", "SKU009", "SKU015", "SKU018", "SKU021"]
    weeks_2026 = [f"2026-S{w:02d}" for w in range(36, 49)]
    dn_rows = []
    for sku in dn_skus:
        for typo, univ, cible in typos:
            cumul = int(univ * (cible / 100.0) * 0.42)
            for w_idx, w_iso in enumerate(weeks_2026):
                # Progression réaliste cumulative croissante
                step_gain = int(univ * (cible / 100.0) * 0.045 * rng.uniform(0.7, 1.25))
                cumul = min(univ, cumul + step_gain)
                dn_reelle = round(cumul / univ * 100.0, 2)
                actifs_sem = int(round(cumul * rng.uniform(0.38, 0.56)))
                qa_na_cols = round(rng.uniform(4.5, 18.0) if typo not in ("DS", "GMS") else rng.uniform(45, 160), 2)
                vol_cols = round(actifs_sem * qa_na_cols, 1)
                vol_hl = round(vol_cols * sku_factors[sku], 2)
                qa_na_hl = round(vol_hl / max(1, actifs_sem), 3)
                reg_pct = round(float(np.clip(52.0 + w_idx * 1.4 + rng.normal(0, 2.0), 35.0, 92.0)), 2)
                dn_rows.append({
                    "semaine_iso": w_iso,
                    "sku_id": sku,
                    "typologie_pdv": typo,
                    "univers_total": univ,
                    "nb_clients_actifs_sem": actifs_sem,
                    "cumul_clients_distincts": cumul,
                    "dn_reelle_pct": dn_reelle,
                    "cible_dn_pct": cible,
                    "volume_cols": vol_cols,
                    "volume_hl": vol_hl,
                    "qa_na_cols": qa_na_cols,
                    "qa_na_hecto": qa_na_hl,
                    "taux_regularite_reachat_pct": reg_pct,
                    "freq_achat_hebdo": round(rng.uniform(1.1, 2.6), 2),
                    "vol_moy_commande": round(qa_na_hl * rng.uniform(0.6, 0.9), 3),
                    "vol_hebdo_moy_client": qa_na_hl,
                })
    fact_dn = pd.DataFrame(dn_rows)

    # ------------------------------------------------------------------
    # 8. FACT_ACTIVITES_TERRAIN (4 sous-tables pour 2026)
    # ------------------------------------------------------------------
    rtm_rows = []
    for m in range(1, 12):
        inscrits = 195 + m * 6
        actifs = int(round(inscrits * (0.74 + m * 0.012)))
        rtm_rows.append({
            "annee": 2026,
            "num_mois": m,
            "mois": MOIS_FR[m],
            "nb_ds_total": 280,
            "nb_ds_eleader_inscrits": inscrits,
            "nb_ds_eleader_actifs": actifs,
            "licences_deployees": 240 + m * 8,
        })
    fact_rtm = pd.DataFrame(rtm_rows)

    trade_rows = []
    ops = [
        ("D30 Resto Premium", "Afterwork THB & FOSA", 24, 380, 350, "Forte adhésion CHR premium Tana & Tamatave"),
        ("S1 GMS", "Têtes de gondole & Dégustation XXL/Caprice", 18, 620, 600, "Boost weekend sur hypermarchés"),
        ("D60 Station Service", "Promo Combo Eau Vive + XXL", 15, 290, 310, "Légère rupture XXL 35cl PET semaine 46"),
        ("G1 Distributeur STAR", "Caravanes & Soirées Quartier THB", 32, 950, 900, "Impact direct volume +11% sur zones ciblées"),
    ]
    for m in [10, 11]:
        for circ, op, nb_a, v_hl, obj_hl, comm in ops:
            mult = 1.0 if m == 11 else 0.92
            trade_rows.append({
                "annee": 2026,
                "num_mois": m,
                "mois": MOIS_FR[m],
                "circuit": circ,
                "operation": op,
                "nb_anim": int(round(nb_a * mult)),
                "ventes_hl": round(v_hl * mult, 1),
                "objectif_hl": round(obj_hl * mult, 1),
                "commentaire": comm,
            })
    fact_trade = pd.DataFrame(trade_rows)

    peint_rows = []
    for m in [10, 11]:
        for a in AGENCES_MAPPING:
            if a["code"] in ("00-Export", "00-Siege"):
                continue
            pdv_r = int(max(2, round(a["poids"] * 180 + rng.integers(-2, 4))))
            peint_rows.append({
                "annee": 2026,
                "num_mois": m,
                "mois": MOIS_FR[m],
                "code_agence": a["code"],
                "pdv_realises": pdv_r,
                "m2_realises": round(pdv_r * rng.uniform(14.5, 22.0), 1),
                "pdv_travaux_en_cours": int(rng.integers(1, 8)),
                "pdv_bc_en_cours": int(rng.integers(2, 10)),
            })
    fact_peintures = pd.DataFrame(peint_rows)

    raf_rows = [
        {"annee": 2026, "num_mois": 11, "mois": "Novembre", "categorie": "RAF placés", "realise": 4850, "prochaines_etapes": "Audit géolocalisation parc actif Q1", "echeance": "2026-12-20"},
        {"annee": 2026, "num_mois": 11, "mois": "Novembre", "categorie": "Nouveaux RAF", "realise": 142, "prochaines_etapes": "Déploiement lot 200 vitrines Sud & Est", "echeance": "2026-12-15"},
        {"annee": 2026, "num_mois": 11, "mois": "Novembre", "categorie": "Moteurs", "realise": 68, "prochaines_etapes": "Réception stock 80 compresseurs", "echeance": "2026-12-10"},
        {"annee": 2026, "num_mois": 11, "mois": "Novembre", "categorie": "Diagnostic/Remise en état", "realise": 215, "prochaines_etapes": "Tournée maintenance préventive Nord", "echeance": "2026-12-18"},
        {"annee": 2026, "num_mois": 11, "mois": "Novembre", "categorie": "Rhabillage", "realise": 310, "prochaines_etapes": "Habillage FOSA & XXL sur CHR", "echeance": "2026-12-22"},
    ]
    fact_raf = pd.DataFrame(raf_rows)

    # ------------------------------------------------------------------
    # EXPORT CSV, PARQUET ET SQLITE
    # ------------------------------------------------------------------
    tables = {
        "dim_temps": dim_temps,
        "dim_geographie": dim_geo,
        "dim_produit": dim_prod,
        "dim_canal_client": dim_canal,
        "dim_force_vente": dim_fv,
        "fact_ventes_journalieres": fact_ventes,
        "fact_objectifs_sop": fact_sop,
        "fact_historique_mensuel": fact_hist,
        "fact_deconsignation": fact_decons,
        "fact_stocks_ruptures": fact_stocks,
        "fact_credit_clients": fact_credit,
        "fact_dn_penetration": fact_dn,
        "fact_activites_rtm": fact_rtm,
        "fact_activites_trade": fact_trade,
        "fact_activites_peintures": fact_peintures,
        "fact_activites_raf": fact_raf,
    }

    db_path = DATA_DIR / "star_dcm.db"
    if db_path.exists():
        db_path.unlink()
    conn = sqlite3.connect(db_path)

    for name, df in tables.items():
        df.to_csv(DATA_DIR / f"{name}.csv", index=False, encoding="utf-8-sig")
        df.to_parquet(DATA_DIR / f"{name}.parquet", index=False)
        df.to_sql(name, conn, if_exists="replace", index=False)

    conn.close()
    print(f"[OK] {len(tables)} tables exportées (CSV, Parquet, SQLite) dans {DATA_DIR}")
    print(f"     - fact_ventes_journalieres : {len(fact_ventes):,} lignes")
    print(f"     - Total HL 2026 (Jan-Nov)  : {fact_ventes[fact_ventes['date'].str.startswith('2026')]['volume_hl'].sum():,.1f} HL")
    return tables



# ==============================================================================
# SECTION : kpi_engine.py
# ==============================================================================

from datetime import date, datetime
import numpy as np
import pandas as pd



class KPIEngine:
    """Charge le modèle en étoile et calcule tous les indicateurs métier à une date de référence."""

    def __init__(self, ref_date_str: str = "2026-11-30"):
        self.ref_date = datetime.strptime(ref_date_str, "%Y-%m-%d").date()
        self.annee = self.ref_date.year
        self.num_mois = self.ref_date.month
        self.mois_nom = MOIS_FR[self.num_mois]
        iso = self.ref_date.isocalendar()
        self.semaine_iso = f"{iso[0]}-S{iso[1]:02d}"
        self.semaine_num = iso[1]

        # Chargement des tables depuis /data (Parquet pour rapidité)
        self.dim_temps = pd.read_parquet(DATA_DIR / "dim_temps.parquet")
        self.dim_geo = pd.read_parquet(DATA_DIR / "dim_geographie.parquet")
        self.dim_prod = pd.read_parquet(DATA_DIR / "dim_produit.parquet")
        self.dim_canal = pd.read_parquet(DATA_DIR / "dim_canal_client.parquet")
        self.dim_fv = pd.read_parquet(DATA_DIR / "dim_force_vente.parquet")

        self.fact_ventes = pd.read_parquet(DATA_DIR / "fact_ventes_journalieres.parquet")
        self.fact_sop = pd.read_parquet(DATA_DIR / "fact_objectifs_sop.parquet")
        self.fact_hist = pd.read_parquet(DATA_DIR / "fact_historique_mensuel.parquet")
        self.fact_decons = pd.read_parquet(DATA_DIR / "fact_deconsignation.parquet")
        self.fact_stocks = pd.read_parquet(DATA_DIR / "fact_stocks_ruptures.parquet")
        self.fact_credit = pd.read_parquet(DATA_DIR / "fact_credit_clients.parquet")
        self.fact_dn = pd.read_parquet(DATA_DIR / "fact_dn_penetration.parquet")
        self.fact_rtm = pd.read_parquet(DATA_DIR / "fact_activites_rtm.parquet")
        self.fact_trade = pd.read_parquet(DATA_DIR / "fact_activites_trade.parquet")
        self.fact_peintures = pd.read_parquet(DATA_DIR / "fact_activites_peintures.parquet")
        self.fact_raf = pd.read_parquet(DATA_DIR / "fact_activites_raf.parquet")

        # Enrichissement de fact_ventes avec les dimensions
        self.ventes_enr = (
            self.fact_ventes
            .merge(self.dim_temps[["date", "annee", "num_mois", "mois", "semaine_iso"]], on="date", how="left")
            .merge(self.dim_geo, on="code_agence", how="left")
            .merge(self.dim_prod, on="sku_id", how="left")
            .merge(self.dim_canal[["client_id", "canal_macro", "circuit", "typologie_pdv"]], on="client_id", how="left")
        )

        # Calcul des jours ouvrés du mois de référence
        self.jours_info = self._compute_working_days()

    def _compute_working_days(self) -> dict:
        """Calcule les jours ouvrés du mois, travaillés à date, et restants."""
        ref_str = self.ref_date.isoformat()
        t_mois = self.dim_temps[
            (self.dim_temps["annee"] == self.annee) & (self.dim_temps["num_mois"] == self.num_mois)
        ]
        jo_mois = int(t_mois["est_jour_ouvre"].sum())
        jo_trav = int(t_mois[(t_mois["date"] <= ref_str) & (t_mois["est_jour_ouvre"])].shape[0])
        jo_rest = max(0, jo_mois - jo_trav)
        return {
            "jours_ouvres_mois": jo_mois,
            "jours_travailles": jo_trav,
            "jours_restants": jo_rest,
            "avancement_temps_pct": round(jo_trav / max(1, jo_mois) * 100.0, 1),
        }

    # ==========================================================================
    # HELPERS DE CALCUL METIER
    # ==========================================================================
    @staticmethod
    def safe_pct(num: float, den: float) -> float:
        if den == 0 or pd.isna(den):
            return 0.0
        return (num - den) / den * 100.0

    def extrapolate(self, val_realise: float) -> float:
        jt = self.jours_info["jours_travailles"]
        jm = self.jours_info["jours_ouvres_mois"]
        if jt <= 0:
            return val_realise
        return val_realise / jt * jm

    # ==========================================================================
    # VENTES GLOBALES & COMPTE À REBOURS
    # ==========================================================================
    def get_global_kpis(self) -> dict:
        """KPIs globaux Mois, YTD, et Semaine ISO courante."""
        ref_str = self.ref_date.isoformat()
        v = self.ventes_enr[self.ventes_enr["date"] <= ref_str]

        # Mois N, N-1, N-2
        v_m = v[(v["annee"] == self.annee) & (v["num_mois"] == self.num_mois)]
        v_m1 = v[(v["annee"] == self.annee - 1) & (v["num_mois"] == self.num_mois)]
        v_m2 = v[(v["annee"] == self.annee - 2) & (v["num_mois"] == self.num_mois)]

        # YTD N, N-1, N-2 (jusqu'à num_mois inclus)
        v_ytd = v[(v["annee"] == self.annee) & (v["num_mois"] <= self.num_mois)]
        v_ytd1 = v[(v["annee"] == self.annee - 1) & (v["num_mois"] <= self.num_mois)]
        v_ytd2 = v[(v["annee"] == self.annee - 2) & (v["num_mois"] <= self.num_mois)]

        # Semaine courante & semaine S-1
        v_sem = v[v["semaine_iso"] == self.semaine_iso]
        prev_sem_iso = f"{self.annee}-S{max(1, self.semaine_num - 1):02d}"
        v_sem_prev = v[v["semaine_iso"] == prev_sem_iso]

        # Objectifs R0 / R2 / SOP
        sop_m = self.fact_sop[(self.fact_sop["annee"] == self.annee) & (self.fact_sop["num_mois"] == self.num_mois)]
        sop_ytd = self.fact_sop[(self.fact_sop["annee"] == self.annee) & (self.fact_sop["num_mois"] <= self.num_mois)]

        hl_m = float(v_m["volume_hl"].sum())
        hl_m1 = float(v_m1["volume_hl"].sum())
        hl_m2 = float(v_m2["volume_hl"].sum())
        ca_m = float(v_m["ca_ar"].sum())
        ca_m1 = float(v_m1["ca_ar"].sum())

        r0_m = float(sop_m["budget_r0_hl"].sum())
        r2_m = float(sop_m["objectif_r2_hl"].sum())
        extrap_m = self.extrapolate(hl_m)

        hl_ytd = float(v_ytd["volume_hl"].sum())
        hl_ytd1 = float(v_ytd1["volume_hl"].sum())
        hl_ytd2 = float(v_ytd2["volume_hl"].sum())
        ca_ytd = float(v_ytd["ca_ar"].sum())
        r0_ytd = float(sop_ytd["budget_r0_hl"].sum())

        hl_sem = float(v_sem["volume_hl"].sum())
        hl_sem_prev = float(v_sem_prev["volume_hl"].sum())

        jt = max(1, self.jours_info["jours_travailles"])
        jr = self.jours_info["jours_restants"]
        cadence_act = hl_m / jt
        reste_a_faire = max(0.0, r0_m - hl_m)
        cadence_req = reste_a_faire / jr if jr > 0 else 0.0

        return {
            "hl_mois": hl_m,
            "hl_mois_a1": hl_m1,
            "hl_mois_a2": hl_m2,
            "ca_mois_milliard": ca_m / 1e9,
            "ca_mois_a1_milliard": ca_m1 / 1e9,
            "r0_mois": r0_m,
            "r2_mois": r2_m,
            "extrap_mois": extrap_m,
            "vs_a1_mois_pct": self.safe_pct(hl_m, hl_m1),
            "vs_a2_mois_pct": self.safe_pct(hl_m, hl_m2),
            "vs_r0_mois_pct": self.safe_pct(hl_m, r0_m),
            "extrap_vs_r0_pct": self.safe_pct(extrap_m, r0_m),
            "hl_ytd": hl_ytd,
            "hl_ytd_a1": hl_ytd1,
            "hl_ytd_a2": hl_ytd2,
            "ca_ytd_milliard": ca_ytd / 1e9,
            "r0_ytd": r0_ytd,
            "vs_a1_ytd_pct": self.safe_pct(hl_ytd, hl_ytd1),
            "vs_a2_ytd_pct": self.safe_pct(hl_ytd, hl_ytd2),
            "vs_r0_ytd_pct": self.safe_pct(hl_ytd, r0_ytd),
            "hl_semaine": hl_sem,
            "hl_semaine_prev": hl_sem_prev,
            "vs_sem_prev_pct": self.safe_pct(hl_sem, hl_sem_prev),
            "cadence_actuelle_hl_j": cadence_act,
            "cadence_requise_hl_j": cadence_req,
            "reste_a_faire_hl": reste_a_faire,
        }

    def get_breakdown(self, group_col: str, period: str = "MOIS") -> pd.DataFrame:
        """
        Agrégation multi-dimensionnelle (segment, marque, format, type_emballage,
        code_agence, drv_region, canal_macro, circuit, typologie_pdv, type_vente).
        Garantit que la somme des lignes = Total MADA.
        """
        ref_str = self.ref_date.isoformat()
        v = self.ventes_enr[self.ventes_enr["date"] <= ref_str]
        if period == "MOIS":
            cond_n = (v["annee"] == self.annee) & (v["num_mois"] == self.num_mois)
            cond_1 = (v["annee"] == self.annee - 1) & (v["num_mois"] == self.num_mois)
            cond_2 = (v["annee"] == self.annee - 2) & (v["num_mois"] == self.num_mois)
            sop_f = self.fact_sop[(self.fact_sop["annee"] == self.annee) & (self.fact_sop["num_mois"] == self.num_mois)]
        else:  # YTD
            cond_n = (v["annee"] == self.annee) & (v["num_mois"] <= self.num_mois)
            cond_1 = (v["annee"] == self.annee - 1) & (v["num_mois"] <= self.num_mois)
            cond_2 = (v["annee"] == self.annee - 2) & (v["num_mois"] <= self.num_mois)
            sop_f = self.fact_sop[(self.fact_sop["annee"] == self.annee) & (self.fact_sop["num_mois"] <= self.num_mois)]

        g_n = v[cond_n].groupby(group_col, as_index=False).agg(hl_n=("volume_hl", "sum"), ca_n=("ca_ar", "sum"))
        g_1 = v[cond_1].groupby(group_col, as_index=False).agg(hl_a1=("volume_hl", "sum"))
        g_2 = v[cond_2].groupby(group_col, as_index=False).agg(hl_a2=("volume_hl", "sum"))

        df = g_n.merge(g_1, on=group_col, how="outer").merge(g_2, on=group_col, how="outer").fillna(0.0)

        # Ajout Budget R0 si la dimension est dans fact_sop
        if group_col in ("segment", "code_agence"):
            sop_g = sop_f.groupby(group_col, as_index=False).agg(r0_hl=("budget_r0_hl", "sum"), r2_hl=("objectif_r2_hl", "sum"))
            df = df.merge(sop_g, on=group_col, how="left").fillna(0.0)
        elif group_col == "drv_region":
            sop_g = sop_f.merge(self.dim_geo[["code_agence", "drv_region"]], on="code_agence") \
                         .groupby("drv_region", as_index=False).agg(r0_hl=("budget_r0_hl", "sum"), r2_hl=("objectif_r2_hl", "sum"))
            df = df.merge(sop_g, on=group_col, how="left").fillna(0.0)
        else:
            df["r0_hl"] = 0.0
            df["r2_hl"] = 0.0

        tot_n = df["hl_n"].sum()
        tot_1 = df["hl_a1"].sum()
        df["poids_n_pct"] = np.where(tot_n > 0, df["hl_n"] / tot_n * 100.0, 0.0)
        df["poids_a1_pct"] = np.where(tot_1 > 0, df["hl_a1"] / tot_1 * 100.0, 0.0)
        df["ecart_mix_pts"] = df["poids_n_pct"] - df["poids_a1_pct"]
        df["vs_a1_pct"] = np.where(df["hl_a1"] > 0, (df["hl_n"] - df["hl_a1"]) / df["hl_a1"] * 100.0, 0.0)
        df["vs_a2_pct"] = np.where(df["hl_a2"] > 0, (df["hl_n"] - df["hl_a2"]) / df["hl_a2"] * 100.0, 0.0)
        df["vs_r0_pct"] = np.where(df["r0_hl"] > 0, (df["hl_n"] - df["r0_hl"]) / df["r0_hl"] * 100.0, 0.0)

        if group_col == "segment":
            df["_ord"] = df["segment"].apply(lambda x: SEGMENTS_ORDER.index(x) if x in SEGMENTS_ORDER else 99)
            df = df.sort_values("_ord").drop(columns=["_ord"])
        elif group_col == "drv_region":
            df["_ord"] = df["drv_region"].apply(lambda x: DRV_ORDER.index(x) if x in DRV_ORDER else 99)
            df = df.sort_values("_ord").drop(columns=["_ord"])
        else:
            df = df.sort_values("hl_n", ascending=False)
        return df.reset_index(drop=True)

    # ==========================================================================
    # DONNEES SPECIFIQUES AUX SLIDES
    # ==========================================================================
    def get_daily_sales_series(self) -> pd.DataFrame:
        """Série journalière du mois en cours pour graphique tendance & extrapolation."""
        ref_str = self.ref_date.isoformat()
        v = self.ventes_enr[
            (self.ventes_enr["annee"] == self.annee)
            & (self.ventes_enr["num_mois"] == self.num_mois)
            & (self.ventes_enr["date"] <= ref_str)
        ]
        daily = v.groupby("date", as_index=False).agg(hl=("volume_hl", "sum")).sort_values("date")
        daily["cumul_hl"] = daily["hl"].cumsum()
        daily["jour"] = pd.to_datetime(daily["date"]).dt.strftime("%d/%m")
        return daily

    def get_sop_12m_rolling(self) -> pd.DataFrame:
        """Prévisions S&OP 12 mois glissants (à partir du mois suivant jusqu'à M+12)."""
        sop_m = self.fact_sop.groupby(["annee", "num_mois", "mois"], as_index=False).agg(
            r0_hl=("budget_r0_hl", "sum"),
            r2_hl=("objectif_r2_hl", "sum"),
            sop_hl=("demand_plan_sop_hl", "sum"),
        )
        # Fenêtre 12 mois glissants à partir de Déc 2026 .. Nov 2027
        sop_m["ym"] = sop_m["annee"] * 100 + sop_m["num_mois"]
        start_ym = self.annee * 100 + self.num_mois + 1
        if self.num_mois == 12:
            start_ym = (self.annee + 1) * 100 + 1
        end_ym = (self.annee + 1) * 100 + self.num_mois
        df = sop_m[(sop_m["ym"] >= start_ym) & (sop_m["ym"] <= end_ym)].sort_values("ym").copy()
        df["label"] = df["mois"].str[:3] + " " + df["annee"].astype(str).str[-2:]
        return df.reset_index(drop=True)

    def get_historique_annuel(self) -> pd.DataFrame:
        """Historique long terme 1993-2026 (en millions d'HL)."""
        df = self.fact_hist.groupby("annee", as_index=False).agg(volume_hl=("volume_total_hl", "sum"))
        df["volume_m_hl"] = df["volume_hl"] / 1e6
        return df.sort_values("annee").reset_index(drop=True)

    def get_stocks_summary(self) -> dict:
        """Situation la plus récente des stocks, ruptures, usines et cageots."""
        latest_date = self.fact_stocks["date"].max()
        s_now = self.fact_stocks[self.fact_stocks["date"] == latest_date].merge(
            self.dim_prod[["sku_id", "sku_nom", "segment"]], on="sku_id", how="left"
        ).merge(self.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left")

        crit_rupt = s_now[s_now["statut_agence"].isin(["Critique", "Rupture"])].sort_values("couverture_jours")
        trend = self.fact_stocks.groupby("date", as_index=False).agg(
            stock_apy=("stock_usine_apy", "mean"),
            stock_die=("stock_usine_die", "mean"),
            stock_cageots=("stock_cageots", "mean"),
            couv_cageots_j=("couverture_cageots_j", "mean"),
            taux_rupt_moy=("taux_rupture_hecto_pct", "mean"),
        ).sort_values("date")

        return {
            "date": latest_date,
            "nb_lignes_ok": int((s_now["statut_agence"] == "OK").sum()),
            "nb_lignes_critique": int((s_now["statut_agence"] == "Critique").sum()),
            "nb_lignes_rupture": int((s_now["statut_agence"] == "Rupture").sum()),
            "rupture_pv_total_hl": float(s_now["rupture_pv_hl"].sum()),
            "taux_rupture_moy_pct": float(s_now["taux_rupture_hecto_pct"].mean()),
            "stock_apy": float(s_now["stock_usine_apy"].iloc[0]),
            "stock_die": float(s_now["stock_usine_die"].iloc[0]),
            "stock_cageots": float(s_now["stock_cageots"].iloc[0]),
            "couv_cageots_j": float(s_now["couverture_cageots_j"].iloc[0]),
            "alertes_df": crit_rupt,
            "trend_df": trend.tail(12),
        }

    def get_deconsignation_summary(self) -> dict:
        """Synthèse déconsignation Mois, Cumul Année et 12 Mois Glissants."""
        dc = self.fact_decons[(self.fact_decons["annee"] == self.annee) & (self.fact_decons["num_mois"] == self.num_mois)].copy()
        dc_summary = dc.groupby(["type_emballage", "periode_type"], as_index=False).agg(
            taux_dc_pct=("taux_dc_pct", "mean"),
            ecart_dc_cols=("ecart_dc_cols", "sum"),
            ecart_dc_btls=("ecart_dc_btls", "sum"),
            nb_ds_impactants=("nb_ds_impactants", "sum"),
        )
        # Tendance 12 mois glissants Global
        dc_global = self.fact_decons[
            (self.fact_decons["type_emballage"] == "Global") & (self.fact_decons["periode_type"] == "12_MOIS_GLISSANT")
        ].groupby(["annee", "num_mois"], as_index=False).agg(taux_dc_pct=("taux_dc_pct", "mean"))
        dc_global["ym"] = dc_global["annee"] * 100 + dc_global["num_mois"]
        dc_global = dc_global.sort_values("ym").tail(12).reset_index(drop=True)

        # Détail agences pour plan 1=1
        dc_ag = dc[(dc["type_emballage"] == "Global") & (dc["periode_type"] == "12_MOIS_GLISSANT")].merge(
            self.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left"
        ).sort_values("taux_dc_pct")

        return {
            "summary_df": dc_summary,
            "trend_12m": dc_global,
            "agences_1_egal_1": dc_ag,
        }

    def get_credit_summary(self) -> dict:
        """KPIs crédit clients N vs N-1 vs N-2."""
        c_m = self.fact_credit[self.fact_credit["num_mois"] == self.num_mois].sort_values("annee")
        c_trend = self.fact_credit[self.fact_credit["annee"] == self.annee].sort_values("num_mois")
        return {"comparatif_3ans": c_m, "trend_annee": c_trend}

    def get_dn_summary(self) -> dict:
        """Données DN / QA / NA / Régularité pour la semaine courante et l'historique."""
        latest_w = self.fact_dn["semaine_iso"].max()
        dn_now = self.fact_dn[self.fact_dn["semaine_iso"] == latest_w].merge(
            self.dim_prod[["sku_id", "sku_nom"]], on="sku_id", how="left"
        )
        dn_typo = dn_now.groupby("typologie_pdv", as_index=False).agg(
            univers_total=("univers_total", "mean"),
            cumul_clients=("cumul_clients_distincts", "mean"),
            dn_reelle_pct=("dn_reelle_pct", "mean"),
            cible_dn_pct=("cible_dn_pct", "mean"),
            qa_na_hecto=("qa_na_hecto", "mean"),
            qa_na_cols=("qa_na_cols", "mean"),
            regularite_pct=("taux_regularite_reachat_pct", "mean"),
            freq_hebdo=("freq_achat_hebdo", "mean"),
            vol_moy_cmd=("vol_moy_commande", "mean"),
        ).sort_values("dn_reelle_pct", ascending=False)

        dn_hebdo = self.fact_dn.groupby("semaine_iso", as_index=False).agg(
            actifs_sem=("nb_clients_actifs_sem", "sum"),
            dn_reelle_pct=("dn_reelle_pct", "mean"),
            cible_dn_pct=("cible_dn_pct", "mean"),
            qa_na_cols=("qa_na_cols", "mean"),
            regularite_pct=("taux_regularite_reachat_pct", "mean"),
        ).sort_values("semaine_iso")

        return {"latest_week": latest_w, "by_typo": dn_typo, "trend_hebdo": dn_hebdo}

    def get_force_vente_perf(self, role: str = "MV") -> pd.DataFrame:
        """Performance Force de Vente (MV ou CS) sur le mois en cours."""
        v_m = self.ventes_enr[
            (self.ventes_enr["annee"] == self.annee) & (self.ventes_enr["num_mois"] == self.num_mois)
        ]
        fv = self.dim_fv[self.dim_fv["role"] == role].merge(
            self.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left"
        )
        perf = v_m.groupby("matricule_fv", as_index=False).agg(
            volume_hl=("volume_hl", "sum"),
            ca_ar=("ca_ar", "sum"),
            nb_commandes=("nb_commandes", "sum"),
            nb_refs=("nb_references_activees", "mean"),
        )
        res = fv.merge(perf, left_on="matricule", right_on="matricule_fv", how="left").fillna(0.0)
        return res.sort_values("volume_hl", ascending=False).reset_index(drop=True)

    def get_lancements_perf(self) -> pd.DataFrame:
        """Performance des SKUs en lancement (est_lancement=True)."""
        v = self.ventes_enr[self.ventes_enr["est_lancement"] == True]
        v_m = v[(v["annee"] == self.annee) & (v["num_mois"] == self.num_mois)].groupby("sku_nom", as_index=False).agg(
            hl_mois=("volume_hl", "sum"), ca_mois=("ca_ar", "sum")
        )
        v_ytd = v[(v["annee"] == self.annee) & (v["num_mois"] <= self.num_mois)].groupby("sku_nom", as_index=False).agg(
            hl_ytd=("volume_hl", "sum")
        )
        v_ytd1 = v[(v["annee"] == self.annee - 1) & (v["num_mois"] <= self.num_mois)].groupby("sku_nom", as_index=False).agg(
            hl_ytd_a1=("volume_hl", "sum")
        )
        df = v_m.merge(v_ytd, on="sku_nom", how="outer").merge(v_ytd1, on="sku_nom", how="outer").fillna(0.0)
        df["vs_a1_ytd_pct"] = np.where(df["hl_ytd_a1"] > 0, (df["hl_ytd"] - df["hl_ytd_a1"]) / df["hl_ytd_a1"] * 100.0, 0.0)
        return df.sort_values("hl_ytd", ascending=False).reset_index(drop=True)

# ==============================================================================
# SECTION : charts_factory.py
# ==============================================================================

from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd


plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Calibri", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.dpi": 300,
})


def _clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_axisbelow(True)


def chart_historique_1993_2026(df_hist: pd.DataFrame, filename: str = "hist_1993_2026.png") -> str:
    """Courbe long terme 1993-2026 (Millions HL/an)."""
    fig, ax = plt.subplots(figsize=(10.5, 4.2))
    x = df_hist["annee"].values
    y = df_hist["volume_m_hl"].values

    ax.fill_between(x, y, color=HEX_COLORS["STAR_RED"], alpha=0.10)
    ax.plot(x, y, color=HEX_COLORS["STAR_RED"], linewidth=2.6, marker="o", markersize=4)

    # Annotations jalons clés
    for yr_mark in [1993, 2005, 2015, 2020, 2024, 2026]:
        row = df_hist[df_hist["annee"] == yr_mark]
        if not row.empty:
            val = float(row["volume_m_hl"].iloc[0])
            ax.annotate(
                f"{val:.2f}M", (yr_mark, val),
                textcoords="offset points", xytext=(0, 9), ha="center",
                fontsize=9, fontweight="bold", color=HEX_COLORS["DARK_TEXT"]
            )

    ax.set_ylabel("Volume Annuel (Millions HL)", fontsize=10, fontweight="bold", color=HEX_COLORS["DARK_TEXT"])
    ax.set_ylim(0, max(y) * 1.18)
    ax.set_xticks(range(1993, 2027, 3))
    ax.tick_params(labelsize=9.5)
    _clean_ax(ax)
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_saisonnalite_3ans(ventes_enr: pd.DataFrame, filename: str = "saisonnalite_3ans.png") -> str:
    """Comparatif mensuel 2024 vs 2025 vs 2026 (k HL)."""
    grp = ventes_enr.groupby(["annee", "num_mois"], as_index=False)["volume_hl"].sum()
    fig, ax = plt.subplots(figsize=(10.2, 4.2))
    styles = {
        2024: ("#94A3B8", "--", "o"),
        2025: (HEX_COLORS["BLUE_ACCENT"], "-", "s"),
        2026: (HEX_COLORS["STAR_RED"], "-", "D"),
    }
    for yr in [2024, 2025, 2026]:
        sub = grp[grp["annee"] == yr].sort_values("num_mois")
        c, ls, mk = styles[yr]
        lw = 2.8 if yr == 2026 else 1.8
        ax.plot(sub["num_mois"], sub["volume_hl"] / 1000.0, label=str(yr), color=c, linestyle=ls, marker=mk, linewidth=lw, markersize=5)

    ax.set_xticks(range(1, 13))
    ax.set_xticklabels([MOIS_COURTS_FR[m] for m in range(1, 13)], fontsize=9.5)
    ax.set_ylabel("Volume (k HL)", fontsize=10, fontweight="bold", color=HEX_COLORS["DARK_TEXT"])
    ax.legend(frameon=True, facecolor="white", edgecolor="#CBD5E1", fontsize=9.5, loc="upper left")
    _clean_ax(ax)
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_sop_12m(df_sop: pd.DataFrame, filename: str = "sop_12m.png") -> str:
    """Prévisions S&OP 12 mois glissants : Budget R0 vs R2 vs Demand Plan S&OP."""
    fig, ax = plt.subplots(figsize=(10.5, 4.2))
    x = np.arange(len(df_sop))
    w = 0.28
    ax.bar(x - w, df_sop["r0_hl"] / 1000.0, width=w, label="Budget R0", color="#94A3B8")
    ax.bar(x, df_sop["r2_hl"] / 1000.0, width=w, label="Objectif R2", color=HEX_COLORS["BLUE_ACCENT"])
    ax.plot(x + w / 2, df_sop["sop_hl"] / 1000.0, color=HEX_COLORS["STAR_RED"], marker="o", linewidth=2.4, label="Demand Plan S&OP")

    ax.set_xticks(x)
    ax.set_xticklabels(df_sop["label"], fontsize=9, rotation=20)
    ax.set_ylabel("Volume (k HL)", fontsize=10, fontweight="bold", color=HEX_COLORS["DARK_TEXT"])
    ax.legend(frameon=True, facecolor="white", edgecolor="#CBD5E1", fontsize=9.5, loc="upper left")
    _clean_ax(ax)
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_ventes_journalieres(df_daily: pd.DataFrame, r0_mois: float, filename: str = "daily_sales.png") -> str:
    """Courbe journalière : Barres HL/jour + Courbe cumulée vs Cible R0."""
    fig, ax1 = plt.subplots(figsize=(8.0, 4.0))
    x = np.arange(len(df_daily))
    ax1.bar(x, df_daily["hl"] / 1000.0, color=HEX_COLORS["BLUE_ACCENT"], alpha=0.75, label="Ventes / jour (k HL)")
    ax1.set_ylabel("Ventes Jour (k HL)", fontsize=9.5, color=HEX_COLORS["BLUE_ACCENT"], fontweight="bold")
    step = max(1, len(x) // 8)
    ax1.set_xticks(x[::step])
    ax1.set_xticklabels(df_daily["jour"].iloc[::step], fontsize=8.5)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, df_daily["cumul_hl"] / 1000.0, color=HEX_COLORS["STAR_RED"], linewidth=2.5, label="Cumul Réalisé (k HL)")
    ax2.axhline(r0_mois / 1000.0, color=HEX_COLORS["KPI_GREEN"], linestyle="--", linewidth=1.6, label=f"Cible R0 ({r0_mois/1000:.0f}k)")
    ax2.set_ylabel("Cumul Mois (k HL)", fontsize=9.5, color=HEX_COLORS["STAR_RED"], fontweight="bold")
    ax2.spines["top"].set_visible(False)

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_segment_bars(df_seg: pd.DataFrame, filename: str = "segments_bar.png") -> str:
    """Barres horizontales par segment avec étiquette volume + % vs A-1."""
    fig, ax = plt.subplots(figsize=(6.4, 4.1))
    df_s = df_seg.iloc[::-1].reset_index(drop=True)
    colors = [SEGMENT_COLORS.get(s, HEX_COLORS["STAR_RED"]) for s in df_s["segment"]]
    bars = ax.barh(df_s["segment"], df_s["hl_n"] / 1000.0, color=colors, height=0.62)
    max_x = (df_s["hl_n"] / 1000.0).max()
    ax.set_xlim(0, max_x * 1.32)
    for bar, (_, row) in zip(bars, df_s.iterrows()):
        val_k = row["hl_n"] / 1000.0
        vs1 = row["vs_a1_pct"]
        sign = "+" if vs1 >= 0 else ""
        ax.text(val_k + max_x * 0.02, bar.get_y() + bar.get_height() / 2,
                f"{val_k:,.1f}k ({sign}{vs1:.1f}%)", va="center", fontsize=9, fontweight="bold", color=HEX_COLORS["DARK_TEXT"])
    ax.set_xlabel("Volume (k HL)", fontsize=9.5, fontweight="bold")
    _clean_ax(ax)
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_dn_courbe_hebdo(df_dn_trend: pd.DataFrame, filename: str = "dn_courbe_hebdo.png") -> str:
    """Combo Barres (Clients Actifs) + Courbe DN% cumulative vs Cible."""
    fig, ax1 = plt.subplots(figsize=(9.5, 4.1))
    x = np.arange(len(df_dn_trend))
    ax1.bar(x, df_dn_trend["actifs_sem"] / 1000.0, color="#CBD5E1", label="Clients Actifs / sem (k)")
    ax1.set_ylabel("Clients Actifs (k)", fontsize=9.5, color=HEX_COLORS["NEUTRAL_GRAY"], fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(df_dn_trend["semaine_iso"].str[-3:], fontsize=9)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, df_dn_trend["dn_reelle_pct"], color=HEX_COLORS["STAR_RED"], marker="o", linewidth=2.5, label="DN Réelle Cumulée (%)")
    ax2.plot(x, df_dn_trend["cible_dn_pct"], color=HEX_COLORS["KPI_GREEN"], linestyle="--", linewidth=1.8, label="Cible DN (%)")
    ax2.set_ylabel("DN (%)", fontsize=9.5, color=HEX_COLORS["STAR_RED"], fontweight="bold")
    ax2.set_ylim(0, 105)
    ax2.spines["top"].set_visible(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_qa_na_regularite(df_dn_trend: pd.DataFrame, filename: str = "qa_na_reg.png") -> str:
    """Double barres QA/NA (cols) + Ligne Taux de Régularité / Réachat (%)."""
    fig, ax1 = plt.subplots(figsize=(9.5, 4.1))
    x = np.arange(len(df_dn_trend))
    ax1.bar(x, df_dn_trend["qa_na_cols"], width=0.55, color=HEX_COLORS["BLUE_ACCENT"], alpha=0.82, label="QA/NA Moyen (Cols)")
    ax1.set_ylabel("QA / NA (Cols)", fontsize=9.5, color=HEX_COLORS["BLUE_ACCENT"], fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(df_dn_trend["semaine_iso"].str[-3:], fontsize=9)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, df_dn_trend["regularite_pct"], color=HEX_COLORS["KPI_GREEN"], marker="D", linewidth=2.4, label="Taux Régularité (%)")
    ax2.set_ylabel("Régularité (%)", fontsize=9.5, color=HEX_COLORS["KPI_GREEN"], fontweight="bold")
    ax2.set_ylim(30, 100)
    ax2.spines["top"].set_visible(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_stock_cageots(df_trend: pd.DataFrame, filename: str = "stock_cageots.png") -> str:
    """Évolution du stock moyen cageots et couverture en jours."""
    fig, ax1 = plt.subplots(figsize=(9.5, 4.0))
    x = np.arange(len(df_trend))
    ax1.bar(x, df_trend["stock_cageots"] / 1000.0, color=HEX_COLORS["TEAL_ACCENT"], alpha=0.78, label="Stock Cageots (k)")
    ax1.set_ylabel("Stock Cageots (k)", fontsize=9.5, color=HEX_COLORS["TEAL_ACCENT"], fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(pd.to_datetime(df_trend["date"]).dt.strftime("%d/%m"), fontsize=8.5, rotation=20)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, df_trend["couv_cageots_j"], color=HEX_COLORS["STAR_RED"], marker="o", linewidth=2.4, label="Couverture (Jours)")
    ax2.axhline(10.0, color=HEX_COLORS["WARNING_AMBER"], linestyle="--", linewidth=1.4, label="Seuil Min (10 j)")
    ax2.set_ylabel("Couverture (Jours)", fontsize=9.5, color=HEX_COLORS["STAR_RED"], fontweight="bold")
    ax2.set_ylim(0, max(22, df_trend["couv_cageots_j"].max() * 1.25))
    ax2.spines["top"].set_visible(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_deconsignation_12m(df_dc_12m: pd.DataFrame, filename: str = "decons_12m.png") -> str:
    """Tendance déconsignation 12 mois glissants vs cible 95%."""
    fig, ax = plt.subplots(figsize=(9.5, 4.0))
    x = np.arange(len(df_dc_12m))
    labels = [f"{MOIS_COURTS_FR[int(r['num_mois'])]} {str(int(r['annee']))[-2:]}" for _, r in df_dc_12m.iterrows()]
    ax.plot(x, df_dc_12m["taux_dc_pct"], color=HEX_COLORS["STAR_RED"], marker="o", linewidth=2.5, label="Taux Déconsignation 12M (%)")
    ax.axhline(95.0, color=HEX_COLORS["KPI_GREEN"], linestyle="--", linewidth=1.8, label="Objectif Cible (95.0%)")
    for xi, yi in zip(x, df_dc_12m["taux_dc_pct"]):
        ax.annotate(f"{yi:.1f}%", (xi, yi), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.5, rotation=20)
    ax.set_ylabel("Taux DC (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(85, 102)
    ax.legend(loc="lower right", fontsize=9, frameon=True, facecolor="white")
    _clean_ax(ax)
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)


def chart_credit_evolution(df_credit_trend: pd.DataFrame, filename: str = "credit_evol.png") -> str:
    """Encours crédit (Mds Ar) + Durée moyenne de paiement (jours)."""
    fig, ax1 = plt.subplots(figsize=(9.5, 4.0))
    x = np.arange(len(df_credit_trend))
    ax1.bar(x, df_credit_trend["encours_credit_ar"] / 1e9, color="#94A3B8", alpha=0.85, label="Encours Crédit (Mds Ar)")
    ax1.set_ylabel("Encours (Mds Ar)", fontsize=9.5, fontweight="bold", color=HEX_COLORS["DARK_TEXT"])
    ax1.set_xticks(x)
    ax1.set_xticklabels([MOIS_COURTS_FR[int(m)] for m in df_credit_trend["num_mois"]], fontsize=9)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, df_credit_trend["duree_moy_paiement_j"], color=HEX_COLORS["STAR_RED"], marker="o", linewidth=2.4, label="Durée Moy. Paiement (j)")
    ax2.set_ylabel("Durée Paiement (Jours)", fontsize=9.5, fontweight="bold", color=HEX_COLORS["STAR_RED"])
    ax2.set_ylim(8, 20)
    ax2.spines["top"].set_visible(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, transparent=True, bbox_inches="tight", pad_inches=0.1)
    plt.close(fig)
    return str(out)

# ==============================================================================
# SECTION : ppt_helpers.py
# ==============================================================================

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt



def create_presentation() -> Presentation:
    """Initialise une présentation 16:9 Widescreen."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    return prs


def _set_cell_margins(cell, top=0.05, bottom=0.05, left=0.08, right=0.08):
    cell.margin_top = Inches(top)
    cell.margin_bottom = Inches(bottom)
    cell.margin_left = Inches(left)
    cell.margin_right = Inches(right)


def _set_cell_border(cell, border_color="CBD5E1", border_width="6350"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        for existing in tcPr.findall(qn(f"a:{edge}")):
            tcPr.remove(existing)
        ln = parse_xml(
            f'<a:{edge} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="{border_width}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{border_color}"/></a:solidFill>'
            f'</a:{edge}>'
        )
        tcPr.append(ln)


def add_cover_slide(prs: Presentation, kicker: str, title: str, subtitle: str, meta: str):
    """Ajoute une slide de couverture exécutive aux couleurs STAR Madagascar."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond sombre exécutif
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLORS["STAR_DARK"]
    bg.line.fill.background()

    # Bande verticale Rouge STAR à gauche
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.28), SLIDE_HEIGHT)
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = COLORS["STAR_RED"]
    stripe.line.fill.background()

    # Cercle décoratif discret en haut à droite
    deco = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.8), Inches(-1.2), Inches(4.8), Inches(4.8))
    deco.fill.solid()
    deco.fill.fore_color.rgb = COLORS["STAR_RED_DARK"]
    deco.line.fill.background()

    # Badge Kicker
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(1.45), Inches(3.8), Inches(0.42))
    pill.fill.solid()
    pill.fill.fore_color.rgb = COLORS["STAR_RED"]
    pill.line.fill.background()
    tf_p = pill.text_frame
    tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_p = tf_p.paragraphs[0]
    p_p.text = kicker.upper()
    p_p.alignment = PP_ALIGN.CENTER
    p_p.font.name = FONT_BODY
    p_p.font.size = Pt(11)
    p_p.font.bold = True
    p_p.font.color.rgb = COLORS["WHITE"]

    # Titre Principal
    tb = slide.shapes.add_textbox(Inches(0.95), Inches(2.15), Inches(10.5), Inches(2.2))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = FONT_DISPLAY
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = COLORS["WHITE"]

    # Sous-titre
    tb_sub = slide.shapes.add_textbox(Inches(0.95), Inches(4.25), Inches(10.0), Inches(1.1))
    tf_sub = tb_sub.text_frame
    tf_sub.word_wrap = True
    ps = tf_sub.paragraphs[0]
    ps.text = subtitle
    ps.font.name = FONT_BODY
    ps.font.size = Pt(18)
    ps.font.color.rgb = COLORS["BORDER_GRAY"]

    # Ligne de séparation & Métadonnées bas de page
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.95), Inches(6.05), Inches(11.4), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = COLORS["NEUTRAL_GRAY"]
    line.line.fill.background()

    tb_meta = slide.shapes.add_textbox(Inches(0.95), Inches(6.22), Inches(11.4), Inches(0.5))
    tf_m = tb_meta.text_frame
    pm = tf_m.paragraphs[0]
    pm.text = meta
    pm.font.name = FONT_BODY
    pm.font.size = Pt(12)
    pm.font.color.rgb = COLORS["BORDER_GRAY"]
    return slide


def add_section_slide(prs: Presentation, num_str: str, title: str, subtitle: str):
    """Ajoute une slide de séparation de chapitre (fond sombre)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLORS["STAR_DARK"]
    bg.line.fill.background()

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(2.3), Inches(1.1), Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = COLORS["STAR_RED"]
    bar.line.fill.background()

    tb_num = slide.shapes.add_textbox(Inches(0.9), Inches(1.5), Inches(3.0), Inches(0.7))
    pn = tb_num.text_frame.paragraphs[0]
    pn.text = num_str
    pn.font.name = FONT_DISPLAY
    pn.font.size = Pt(36)
    pn.font.bold = True
    pn.font.color.rgb = COLORS["STAR_RED"]

    tb_t = slide.shapes.add_textbox(Inches(0.9), Inches(2.6), Inches(11.0), Inches(1.5))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    pt = tf_t.paragraphs[0]
    pt.text = title
    pt.font.name = FONT_DISPLAY
    pt.font.size = Pt(34)
    pt.font.bold = True
    pt.font.color.rgb = COLORS["WHITE"]

    tb_s = slide.shapes.add_textbox(Inches(0.9), Inches(4.0), Inches(10.0), Inches(1.0))
    tf_s = tb_s.text_frame
    tf_s.word_wrap = True
    ps = tf_s.paragraphs[0]
    ps.text = subtitle
    ps.font.name = FONT_BODY
    ps.font.size = Pt(16)
    ps.font.color.rgb = COLORS["BORDER_GRAY"]
    return slide


def add_content_slide(
    prs: Presentation,
    kicker: str,
    title: str,
    subtitle: str,
    report_label: str,
    slide_num: int,
    total_slides: int,
    nav_sections: list = None,
    active_nav: str = None,
):
    """Crée une slide de contenu standardisée avec en-tête STAR, barre de nav optionnelle et pied de page."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond clair
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLORS["WHITE"]
    bg.line.fill.background()

    # Bandeau supérieur Rouge STAR
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, Inches(0.07))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = COLORS["STAR_RED"]
    top_bar.line.fill.background()

    # Kicker
    tb_k = slide.shapes.add_textbox(Inches(0.45), Inches(0.16), Inches(6.5), Inches(0.28))
    pk = tb_k.text_frame.paragraphs[0]
    pk.text = kicker.upper()
    pk.font.name = FONT_BODY
    pk.font.size = Pt(9.5)
    pk.font.bold = True
    pk.font.color.rgb = COLORS["STAR_RED"]

    # Barre de navigation horizontale (pour le Reporting Mensuel 28 slides)
    if nav_sections:
        nav_w = Inches(1.05)
        start_x = SLIDE_WIDTH - Inches(0.45) - nav_w * len(nav_sections) - Inches(0.06) * (len(nav_sections) - 1)
        for idx, sec in enumerate(nav_sections):
            x = start_x + idx * (nav_w + Inches(0.06))
            is_act = (sec == active_nav)
            pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(0.14), nav_w, Inches(0.26))
            pill.fill.solid()
            pill.fill.fore_color.rgb = COLORS["STAR_RED"] if is_act else COLORS["CARD_BG"]
            pill.line.fill.background()
            tf_n = pill.text_frame
            tf_n.vertical_anchor = MSO_ANCHOR.MIDDLE
            pn = tf_n.paragraphs[0]
            pn.text = sec
            pn.alignment = PP_ALIGN.CENTER
            pn.font.name = FONT_BODY
            pn.font.size = Pt(8)
            pn.font.bold = is_act
            pn.font.color.rgb = COLORS["WHITE"] if is_act else COLORS["NEUTRAL_GRAY"]

    # Titre principal
    tb_t = slide.shapes.add_textbox(Inches(0.45), Inches(0.42), Inches(12.4), Inches(0.42))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    pt = tf_t.paragraphs[0]
    pt.text = title
    pt.font.name = FONT_DISPLAY
    pt.font.size = Pt(20)
    pt.font.bold = True
    pt.font.color.rgb = COLORS["STAR_DARK"]

    # Sous-titre
    if subtitle:
        tb_s = slide.shapes.add_textbox(Inches(0.45), Inches(0.84), Inches(12.4), Inches(0.30))
        tf_s = tb_s.text_frame
        tf_s.word_wrap = True
        ps = tf_s.paragraphs[0]
        ps.text = subtitle
        ps.font.name = FONT_BODY
        ps.font.size = Pt(11)
        ps.font.color.rgb = COLORS["NEUTRAL_GRAY"]

    # Ligne de séparation sous en-tête
    sep = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(1.18), Inches(12.43), Inches(0.015))
    sep.fill.solid()
    sep.fill.fore_color.rgb = COLORS["BORDER_GRAY"]
    sep.line.fill.background()

    # Pied de page STAR
    f_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(7.10), Inches(12.43), Inches(0.012))
    f_line.fill.solid()
    f_line.fill.fore_color.rgb = COLORS["BORDER_GRAY"]
    f_line.line.fill.background()

    tb_fl = slide.shapes.add_textbox(Inches(0.45), Inches(7.14), Inches(6.0), Inches(0.28))
    pfl = tb_fl.text_frame.paragraphs[0]
    pfl.text = f"STAR Madagascar — Direction Commerciale | {report_label}"
    pfl.font.name = FONT_BODY
    pfl.font.size = Pt(8.5)
    pfl.font.color.rgb = COLORS["NEUTRAL_GRAY"]

    tb_fr = slide.shapes.add_textbox(Inches(10.8), Inches(7.14), Inches(2.08), Inches(0.28))
    pfr = tb_fr.text_frame.paragraphs[0]
    pfr.text = f"Slide {slide_num} / {total_slides}"
    pfr.alignment = PP_ALIGN.RIGHT
    pfr.font.name = FONT_BODY
    pfr.font.size = Pt(8.5)
    pfr.font.bold = True
    pfr.font.color.rgb = COLORS["STAR_DARK"]

    return slide


def add_kpi_cards(slide, cards: list, top: float = 1.32, height: float = 1.15):
    """
    Dessine une rangée de 2 à 5 cartes KPI.
    cards = [{"label": ..., "value": ..., "delta": ..., "positive": True|False|None}, ...]
    """
    n = len(cards)
    gap = 0.20
    total_w = 12.43
    card_w = (total_w - gap * (n - 1)) / n

    for i, c in enumerate(cards):
        x = Inches(0.45 + i * (card_w + gap))
        y = Inches(top)
        w = Inches(card_w)
        h = Inches(height)

        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
        box.fill.solid()
        box.fill.fore_color.rgb = COLORS["LIGHT_BG"]
        box.line.color.rgb = COLORS["BORDER_GRAY"]
        box.line.width = Pt(0.75)

        # Barre accent à gauche de la carte
        pos = c.get("positive")
        acc_color = COLORS["KPI_GREEN"] if pos is True else (COLORS["STAR_RED"] if pos is False else COLORS["BLUE_ACCENT"])
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y + Inches(0.12), Inches(0.07), h - Inches(0.24))
        bar.fill.solid()
        bar.fill.fore_color.rgb = acc_color
        bar.line.fill.background()

        tb = slide.shapes.add_textbox(x + Inches(0.16), y + Inches(0.08), w - Inches(0.24), h - Inches(0.14))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = c["label"].upper()
        p1.font.name = FONT_BODY
        p1.font.size = Pt(9)
        p1.font.bold = True
        p1.font.color.rgb = COLORS["NEUTRAL_GRAY"]

        p2 = tf.add_paragraph()
        p2.text = c["value"]
        p2.font.name = FONT_DISPLAY
        p2.font.size = Pt(22)
        p2.font.bold = True
        p2.font.color.rgb = COLORS["STAR_DARK"]

        if c.get("delta"):
            p3 = tf.add_paragraph()
            p3.text = c["delta"]
            p3.font.name = FONT_BODY
            p3.font.size = Pt(9.5)
            p3.font.bold = True
            p3.font.color.rgb = acc_color


def add_styled_table(
    slide,
    columns: list,
    rows: list,
    left: float = 0.45,
    top: float = 2.65,
    width: float = 12.43,
    row_height: float = 0.34,
    col_widths: list = None,
    right_align_cols: set = None,
    cond_cols: dict = None,
    font_size: float = 9.5,
):
    """
    Crée un tableau stylé avec mise en forme conditionnelle.
    cond_cols = {col_idx: "pct" | "statut" | "dc"}
    """
    right_align_cols = right_align_cols or set()
    cond_cols = cond_cols or {}

    n_rows = len(rows) + 1
    n_cols = len(columns)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(n_rows * row_height))
    table = tbl_shape.table

    if col_widths:
        for idx, cw in enumerate(col_widths):
            table.columns[idx].width = Inches(cw)
    else:
        w_each = width / n_cols
        for idx in range(n_cols):
            table.columns[idx].width = Inches(w_each)

    # En-tête
    for c_idx, col_name in enumerate(columns):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = COLORS["STAR_DARK"]
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        _set_cell_margins(cell, 0.04, 0.04, 0.06, 0.06)
        _set_cell_border(cell, "1A1F2B")
        p = cell.text_frame.paragraphs[0]
        p.text = str(col_name)
        p.alignment = PP_ALIGN.RIGHT if c_idx in right_align_cols else PP_ALIGN.LEFT
        p.font.name = FONT_BODY
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = COLORS["WHITE"]

    # Lignes
    for r_idx, row in enumerate(rows):
        is_total = str(row[0]).upper().startswith("TOTAL")
        for c_idx, val in enumerate(row):
            cell = table.cell(r_idx + 1, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_margins(cell, 0.03, 0.03, 0.06, 0.06)
            _set_cell_border(cell, "E2E8F0")

            bg_col = COLORS["CARD_BG"] if is_total else (COLORS["WHITE"] if r_idx % 2 == 0 else COLORS["LIGHT_BG"])
            txt_col = COLORS["STAR_DARK"]
            bold = is_total

            # Coloration conditionnelle
            if c_idx in cond_cols and not is_total:
                mode = cond_cols[c_idx]
                s_val = str(val).strip()
                if mode == "pct":
                    try:
                        num = float(s_val.replace("%", "").replace("+", "").replace("pts", "").replace(",", ".").strip())
                        if num >= 0:
                            bg_col = COLORS["SOFT_GREEN_BG"]
                            txt_col = COLORS["KPI_GREEN"]
                            bold = True
                        elif num < -5.0:
                            bg_col = COLORS["SOFT_RED_BG"]
                            txt_col = COLORS["STAR_RED"]
                            bold = True
                        else:
                            bg_col = COLORS["SOFT_AMBER_BG"]
                            txt_col = COLORS["WARNING_AMBER"]
                            bold = True
                    except ValueError:
                        pass
                elif mode == "statut":
                    if "Rupture" in s_val:
                        bg_col = COLORS["SOFT_RED_BG"]
                        txt_col = COLORS["STAR_RED"]
                        bold = True
                    elif "Critique" in s_val:
                        bg_col = COLORS["SOFT_AMBER_BG"]
                        txt_col = COLORS["WARNING_AMBER"]
                        bold = True
                    elif "OK" in s_val:
                        bg_col = COLORS["SOFT_GREEN_BG"]
                        txt_col = COLORS["KPI_GREEN"]
                        bold = True
                elif mode == "dc":
                    try:
                        num = float(s_val.replace("%", "").replace(",", ".").strip())
                        if num >= 95.0:
                            bg_col = COLORS["SOFT_GREEN_BG"]
                            txt_col = COLORS["KPI_GREEN"]
                            bold = True
                        elif num < 88.0:
                            bg_col = COLORS["SOFT_RED_BG"]
                            txt_col = COLORS["STAR_RED"]
                            bold = True
                    except ValueError:
                        pass

            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_col
            p = cell.text_frame.paragraphs[0]
            p.text = str(val)
            p.alignment = PP_ALIGN.RIGHT if c_idx in right_align_cols else PP_ALIGN.LEFT
            p.font.name = FONT_BODY
            p.font.size = Pt(font_size)
            p.font.bold = bold
            p.font.color.rgb = txt_col

    return tbl_shape


def add_callout_box(slide, title: str, bullets: list, left: float, top: float, width: float, height: float, accent_key: str = "STAR_RED"):
    """Ajoute un encadré de synthèse ou de recommandations."""
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.fill.solid()
    box.fill.fore_color.rgb = COLORS["LIGHT_BG"]
    box.line.color.rgb = COLORS["BORDER_GRAY"]
    box.line.width = Pt(0.75)

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top + 0.1), Inches(0.07), Inches(height - 0.2))
    bar.fill.solid()
    bar.fill.fore_color.rgb = COLORS[accent_key]
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.10), Inches(width - 0.24), Inches(height - 0.16))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = title
    p0.font.name = FONT_BODY
    p0.font.size = Pt(11.5)
    p0.font.bold = True
    p0.font.color.rgb = COLORS[accent_key]

    for b in bullets:
        pb = tf.add_paragraph()
        pb.text = f"• {b}"
        pb.space_before = Pt(4)
        pb.font.name = FONT_BODY
        pb.font.size = Pt(10)
        pb.font.color.rgb = COLORS["DARK_TEXT"]
    return box


def add_chart_image(slide, img_path: str, left: float, top: float, max_width: float, max_height: float):
    """Insère un graphique PNG en préservant strictement son ratio d'aspect."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    w = max_width
    h = w / ratio
    if h > max_height:
        h = max_height
        w = h * ratio
    slide.shapes.add_picture(img_path, Inches(left), Inches(top), width=Inches(w), height=Inches(h))

# ==============================================================================
# SECTION : generate_codir_hebdo.py
# ==============================================================================

from pathlib import Path


def fmt_num(v: float, dec: int = 0) -> str:
    return f"{v:,.{dec}f}".replace(",", " ")


def fmt_pct(v: float) -> str:
    sign = "+" if v >= 0 else ""
    return f"{sign}{v:.1f}%"


def generate_codir_hebdo(kpi: KPIEngine, out_dir: Path = OUTPUT_DIR) -> Path:
    prs = create_presentation()
    total = 7
    label = f"CODIR Revue Hebdo — {kpi.mois_nom} S{kpi.semaine_num:02d} {kpi.annee}"

    g = kpi.get_global_kpis()
    j = kpi.jours_info
    df_seg = kpi.get_breakdown("segment", "MOIS")
    df_emb = kpi.get_breakdown("type_emballage", "MOIS")
    df_drv = kpi.get_breakdown("drv_region", "MOIS")
    stk = kpi.get_stocks_summary()
    dc = kpi.get_deconsignation_summary()
    cred = kpi.get_credit_summary()

    # ------------------------------------------------------------------
    # SLIDE 1 : COVER
    # ------------------------------------------------------------------
    add_cover_slide(
        prs,
        kicker="STAR Madagascar • Direction Commerciale",
        title=f"CODIR — Revue Hebdomadaire DCM",
        subtitle=f"Situation des ventes, stocks, emballages, crédit et trade marketing — {kpi.mois_nom} {kpi.annee} (Semaine {kpi.semaine_iso})",
        meta=f"Date d'arrêté : {kpi.ref_date.strftime('%d/%m/%Y')}  |  Jours ouvrés : {j['jours_travailles']} / {j['jours_ouvres_mois']} ({j['avancement_temps_pct']:.1f}%)",
    )

    # ------------------------------------------------------------------
    # SLIDE 2 : SYNTHÈSE VENTES HEBDO & MOIS EN COURS
    # ------------------------------------------------------------------
    s2 = add_content_slide(
        prs, "Ventes Hebdo & Mois",
        f"Réalisé mois à {fmt_num(g['hl_mois'])} HL ({fmt_pct(g['vs_a1_mois_pct'])} vs A-1) — Extrapolation à {fmt_num(g['extrap_mois'])} HL",
        f"Semaine {kpi.semaine_iso} : {fmt_num(g['hl_semaine'])} HL ({fmt_pct(g['vs_sem_prev_pct'])} vs S-1) • Avancement temps : {j['avancement_temps_pct']:.1f}%",
        label, 2, total,
    )
    add_kpi_cards(s2, [
        {"label": f"Volume {kpi.mois_nom}", "value": f"{fmt_num(g['hl_mois'])} HL", "delta": f"{fmt_pct(g['vs_a1_mois_pct'])} vs A-1 | {fmt_pct(g['vs_r0_mois_pct'])} vs R0", "positive": g["vs_a1_mois_pct"] >= 0},
        {"label": "Extrapolation Fin de Mois", "value": f"{fmt_num(g['extrap_mois'])} HL", "delta": f"{fmt_pct(g['extrap_vs_r0_pct'])} vs Budget R0 ({fmt_num(g['r0_mois'])} HL)", "positive": g["extrap_vs_r0_pct"] >= 0},
        {"label": f"Semaine {kpi.semaine_iso}", "value": f"{fmt_num(g['hl_semaine'])} HL", "delta": f"{fmt_pct(g['vs_sem_prev_pct'])} vs semaine précédente", "positive": g["vs_sem_prev_pct"] >= 0},
        {"label": "Cumul YTD & CA Mois", "value": f"{g['hl_ytd']/1e6:.2f} M HL", "delta": f"CA Mois : {g['ca_mois_milliard']:.1f} Mds Ar ({fmt_pct(g['vs_a1_ytd_pct'])} YTD)", "positive": g["vs_a1_ytd_pct"] >= 0},
    ])
    img_daily = chart_ventes_journalieres(kpi.get_daily_sales_series(), g["r0_mois"], "codir_daily.png")
    add_chart_image(s2, img_daily, 0.45, 2.65, 7.6, 4.15)

    drv_rows = []
    for _, r in df_drv.iterrows():
        drv_rows.append([r["drv_region"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), fmt_pct(r["vs_r0_pct"])])
    drv_rows.append(["TOTAL MADA", fmt_num(df_drv["hl_n"].sum()), "100.0%", fmt_pct(g["vs_a1_mois_pct"]), fmt_pct(g["vs_r0_mois_pct"])])
    add_styled_table(
        s2, ["DRV", "Vol (HL)", "Poids", "vs A-1", "vs R0"], drv_rows,
        left=8.2, top=2.65, width=4.68, row_height=0.40,
        col_widths=[1.15, 1.05, 0.72, 0.88, 0.88],
        right_align_cols={1, 2, 3, 4}, cond_cols={3: "pct", 4: "pct"}, font_size=9.0
    )

    # ------------------------------------------------------------------
    # SLIDE 3 : PERFORMANCE PAR SEGMENT & EMBALLAGE
    # ------------------------------------------------------------------
    s3 = add_content_slide(
        prs, "Segments & Emballages",
        "La Bière et les Eaux tirent la croissance mensuelle ; le Perdu représente la majorité du mix",
        f"Décomposition des {fmt_num(g['hl_mois'])} HL réalisés sur {kpi.mois_nom} {kpi.annee}",
        label, 3, total,
    )
    img_seg = chart_segment_bars(df_seg, "codir_seg.png")
    add_chart_image(s3, img_seg, 0.45, 1.35, 6.1, 3.8)

    seg_rows = []
    for _, r in df_seg.iterrows():
        seg_rows.append([r["segment"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), fmt_pct(r["vs_r0_pct"])])
    seg_rows.append(["TOTAL MADA", fmt_num(df_seg["hl_n"].sum()), "100.0%", fmt_pct(g["vs_a1_mois_pct"]), fmt_pct(g["vs_r0_mois_pct"])])
    add_styled_table(
        s3, ["Segment", "Vol (HL)", "Poids", "vs A-1", "vs R0"], seg_rows,
        left=6.7, top=1.35, width=6.18, row_height=0.38,
        col_widths=[1.55, 1.25, 0.88, 1.25, 1.25],
        right_align_cols={1, 2, 3, 4}, cond_cols={3: "pct", 4: "pct"}, font_size=9.0
    )

    emb_rows = []
    for _, r in df_emb.iterrows():
        emb_rows.append([r["type_emballage"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), f"{r['ecart_mix_pts']:+.2f} pts"])
    add_styled_table(
        s3, ["Type Emballage", "Volume (HL)", "Poids %", "vs A-1", "Écart Mix"], emb_rows,
        left=0.45, top=5.15, width=12.43, row_height=0.34,
        col_widths=[2.8, 2.5, 2.0, 2.5, 2.63],
        right_align_cols={1, 2, 3, 4}, cond_cols={3: "pct", 4: "pct"}, font_size=9.0
    )

    # ------------------------------------------------------------------
    # SLIDE 4 : STOCKS, RUPTURES & USINES
    # ------------------------------------------------------------------
    s4 = add_content_slide(
        prs, "Supply Chain & Ruptures",
        f"Alertes stocks concentrées sur le Sud/Grand Sud ({stk['nb_lignes_rupture']} ruptures, {stk['nb_lignes_critique']} critiques)",
        f"Situation arrêtée au {stk['date']} • Taux de rupture moyen : {stk['taux_rupture_moy_pct']:.2f}% ({fmt_num(stk['rupture_pv_total_hl'])} HL)",
        label, 4, total,
    )
    add_kpi_cards(s4, [
        {"label": "Stock Usine APY", "value": f"{fmt_num(stk['stock_apy'])} HL", "delta": "Couverture nominale usine", "positive": True},
        {"label": "Stock Usine DIE", "value": f"{fmt_num(stk['stock_die'])} HL", "delta": "Approvisionnement Zone Nord", "positive": True},
        {"label": "Parc Cageots", "value": f"{fmt_num(stk['stock_cageots'])}", "delta": f"Couverture : {stk['couv_cageots_j']:.1f} jours", "positive": stk["couv_cageots_j"] >= 10},
        {"label": "Ruptures PV", "value": f"{fmt_num(stk['rupture_pv_total_hl'])} HL", "delta": f"{stk['nb_lignes_rupture']} Ruptures | {stk['nb_lignes_critique']} Critiques", "positive": False},
    ])
    alert_df = stk["alertes_df"].head(8)
    alert_rows = [
        [r["nom_agence"], r["sku_nom"], f"{r['stock_restant_ag']:.0f}", f"{r['couverture_jours']:.1f} j", f"{r['prevision_arrivee_jours']} j", r["statut_agence"]]
        for _, r in alert_df.iterrows()
    ]
    add_styled_table(
        s4, ["Agence", "SKU", "Stock", "Couv.", "Arrivée", "Statut"], alert_rows,
        left=0.45, top=2.65, width=6.5, row_height=0.40,
        col_widths=[1.75, 1.55, 0.75, 0.75, 0.75, 0.95],
        right_align_cols={2, 3, 4}, cond_cols={5: "statut"}, font_size=8.8
    )
    img_cag = chart_stock_cageots(stk["trend_df"], "codir_cag.png")
    add_chart_image(s4, img_cag, 7.15, 2.65, 5.73, 4.1)

    # ------------------------------------------------------------------
    # SLIDE 5 : CRÉDIT CLIENTS & DÉCONSIGNATION
    # ------------------------------------------------------------------
    s5 = add_content_slide(
        prs, "Crédit Clients & Emballages",
        "Maîtrise du délai de paiement crédit et suivi du taux de déconsignation à 12 mois",
        f"Comparatif Crédit {kpi.annee} vs {kpi.annee-1} & Taux de Déconsignation par type d'emballage",
        label, 5, total,
    )
    c_comp = cred["comparatif_3ans"]
    c_now = c_comp[c_comp["annee"] == kpi.annee].iloc[0]
    add_kpi_cards(s5, [
        {"label": "Encours Crédit", "value": f"{c_now['encours_credit_ar']/1e9:.1f} Mds Ar", "delta": f"{int(c_now['nb_clients_credit'])} clients actifs / {int(c_now['univers_clients'])}", "positive": None},
        {"label": "Durée Moy. Paiement", "value": f"{c_now['duree_moy_paiement_j']:.1f} jours", "delta": f"Poids CA : {c_now['poids_ca_pct']:.1f}% | Poids HL : {c_now['poids_hecto_pct']:.1f}%", "positive": c_now["duree_moy_paiement_j"] <= 15.0},
        {"label": "DS Crédit Ouvert", "value": f"{int(c_now['nb_ds_credit_ouvert'])} DS", "delta": f"Volume à crédit : {fmt_num(c_now['hecto_a_credit'])} HL", "positive": True},
    ])
    img_cred = chart_credit_evolution(cred["trend_annee"], "codir_cred.png")
    add_chart_image(s5, img_cred, 0.45, 2.65, 6.2, 4.1)

    dc_sum = dc["summary_df"]
    dc_piv = dc_sum[dc_sum["periode_type"].isin(["MOIS", "CUMUL_ANNEE", "12_MOIS_GLISSANT"])]
    dc_rows = []
    for emb in ["Global", "Brune 50", "Verte 33", "65 Verte"]:
        sub = dc_piv[dc_piv["type_emballage"] == emb].set_index("periode_type")
        m_val = sub.loc["MOIS", "taux_dc_pct"] if "MOIS" in sub.index else 0.0
        y_val = sub.loc["CUMUL_ANNEE", "taux_dc_pct"] if "CUMUL_ANNEE" in sub.index else 0.0
        g_val = sub.loc["12_MOIS_GLISSANT", "taux_dc_pct"] if "12_MOIS_GLISSANT" in sub.index else 0.0
        ec_c = int(sub.loc["MOIS", "ecart_dc_cols"]) if "MOIS" in sub.index else 0
        dc_rows.append([emb, f"{m_val:.1f}%", f"{y_val:.1f}%", f"{g_val:.1f}%", fmt_num(ec_c)])
    add_styled_table(
        s5, ["Emballage", "Mois %", "Cumul YTD %", "12M Gliss. %", "Écart Cols"], dc_rows,
        left=6.85, top=2.65, width=6.03, row_height=0.45,
        col_widths=[1.45, 1.1, 1.15, 1.2, 1.13],
        right_align_cols={1, 2, 3, 4}, cond_cols={1: "dc", 2: "dc", 3: "dc"}, font_size=9.5
    )
    add_callout_box(
        s5, "Priorités Emballages & Crédit",
        [
            "Maintenir le taux DC 12M ≥ 95% sur 65 Verte et accélérer le recouvrement Brune 50.",
            "Appliquer le plan 1=1 strict sur les DS en retard de restitution (> 7 jours).",
        ],
        left=6.85, top=5.10, width=6.03, height=1.65, accent_key="KPI_GREEN"
    )

    # ------------------------------------------------------------------
    # SLIDE 6 : TRADE MARKETING, PEINTURES MURALES & PARC FROID
    # ------------------------------------------------------------------
    s6 = add_content_slide(
        prs, "Trade Marketing & Exécution Terrain",
        "Forte dynamique des animations Trade (+105% vs objectif) et déploiement continu du Parc Froid",
        f"Bilan opérationnel {kpi.mois_nom} {kpi.annee} — Animations, Peintures Murales & RAF",
        label, 6, total,
    )
    tr_m = kpi.fact_trade[kpi.fact_trade["num_mois"] == kpi.num_mois]
    tr_rows = [
        [r["circuit"], r["operation"], str(r["nb_anim"]), f"{r['ventes_hl']:.0f}", f"{r['objectif_hl']:.0f}", f"{(r['ventes_hl']/r['objectif_hl']-1)*100:+.1f}%"]
        for _, r in tr_m.iterrows()
    ]
    add_styled_table(
        s6, ["Circuit", "Opération", "Anim.", "Ventes HL", "Obj. HL", "Écart"], tr_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.38,
        col_widths=[2.2, 4.4, 0.9, 1.5, 1.5, 1.93],
        right_align_cols={2, 3, 4, 5}, cond_cols={5: "pct"}, font_size=9.0
    )

    pm_m = kpi.fact_peintures[kpi.fact_peintures["num_mois"] == kpi.num_mois]
    raf_m = kpi.fact_raf
    add_callout_box(
        s6, "Visibilité Peintures Murales (Mois)",
        [
            f"PDV réalisés : {int(pm_m['pdv_realises'].sum())} PDV ({fmt_num(pm_m['m2_realises'].sum())} m² peints)",
            f"Travaux en cours : {int(pm_m['pdv_travaux_en_cours'].sum())} PDV",
            f"Bons de commande en cours : {int(pm_m['pdv_bc_en_cours'].sum())} PDV",
        ],
        left=0.45, top=3.65, width=5.9, height=3.1, accent_key="BLUE_ACCENT"
    )
    raf_rows = [[r["categorie"], fmt_num(r["realise"]), r["echeance"]] for _, r in raf_m.iterrows()]
    add_styled_table(
        s6, ["Parc Froid (RAF)", "Réalisé", "Échéance"], raf_rows,
        left=6.6, top=3.65, width=6.28, row_height=0.42,
        col_widths=[2.9, 1.5, 1.88], right_align_cols={1}, font_size=9.2
    )

    # ------------------------------------------------------------------
    # SLIDE 7 : PERSPECTIVES & PLAN D'ACTION S+1
    # ------------------------------------------------------------------
    s7 = add_content_slide(
        prs, "Perspectives & Décisions",
        f"Plan d'action prioritaire pour atteindre {fmt_num(g['r0_mois'])} HL et préparer le pic de Décembre",
        f"Cadence actuelle : {fmt_num(g['cadence_actuelle_hl_j'])} HL/j • Cadence requise : {fmt_num(g['cadence_requise_hl_j'])} HL/j",
        label, 7, total,
    )
    add_callout_box(
        s7, "1. Commerce & Force de Vente",
        [
            "Sécuriser les commandes Grands Comptes & GMS avant la haute saison de Décembre.",
            "Accélérer la DN sur les lancements FOSA 50cl CAN et XXL 35cl PET en zone Sud & Est.",
            "Suivi quotidien des cadences MV/CS sur les agences sous R0.",
        ],
        left=0.45, top=1.40, width=6.05, height=2.55, accent_key="STAR_RED"
    )
    add_callout_box(
        s7, "2. Supply Chain & Réapprovisionnement",
        [
            f"Prioriser les expéditions vers les {stk['nb_lignes_rupture']} lignes en rupture (Sud : FTD, MDV, IHS).",
            "Renforcer le stock tampon cageots (objectif > 12 jours de couverture).",
            "Synchroniser le plan de production APY/DIE avec le Demand Plan S&OP M+1.",
        ],
        left=6.83, top=1.40, width=6.05, height=2.55, accent_key="WARNING_AMBER"
    )
    add_callout_box(
        s7, "3. Emballages, Crédit & Trade",
        [
            "Maintenir la pression sur les retours 65 Verte et Brune 50 via le plan 1=1.",
            "Clôturer les travaux de peintures murales et placements RAF avant le 20 Décembre.",
            "Contrôler l'encours crédit DS avant les enlèvements de fin d'année.",
        ],
        left=0.45, top=4.20, width=12.43, height=2.45, accent_key="KPI_GREEN"
    )

    out_path = out_dir / f"CODIR_Revue_Hebdo_{kpi.mois_nom}_S{kpi.semaine_num:02d}_{kpi.annee}.pptx"
    prs.save(out_path)
    print(f"[OK] CODIR Hebdo généré : {out_path}")
    return out_path

# ==============================================================================
# SECTION : generate_cocor.py
# ==============================================================================

from pathlib import Path


def fmt_num(v: float, dec: int = 0) -> str:
    return f"{v:,.{dec}f}".replace(",", " ")


def fmt_pct(v: float) -> str:
    sign = "+" if v >= 0 else ""
    return f"{sign}{v:.1f}%"


def generate_cocor(kpi: KPIEngine, out_dir: Path = OUTPUT_DIR) -> Path:
    prs = create_presentation()
    total = 17
    ddmmyy = kpi.ref_date.strftime("%d%m%y")
    label = f"COCOR DCM — {kpi.ref_date.strftime('%d/%m/%Y')}"

    g = kpi.get_global_kpis()
    j = kpi.jours_info
    df_sop = kpi.get_sop_12m_rolling()
    df_seg = kpi.get_breakdown("segment", "MOIS")
    df_drv = kpi.get_breakdown("drv_region", "MOIS")
    df_ag = kpi.get_breakdown("code_agence", "MOIS").merge(
        kpi.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left"
    )
    dn = kpi.get_dn_summary()
    stk = kpi.get_stocks_summary()
    dc = kpi.get_deconsignation_summary()

    # 1. COVER
    add_cover_slide(
        prs,
        kicker="STAR Madagascar • Comité Commercial & Opérationnel",
        title="COCOR DCM — Pilotage S&OP & Exécution",
        subtitle=f"Prévisions S&OP 12 mois, Compte à Rebours, DN/QA/NA, Stocks Critiques & Déconsignation — {kpi.mois_nom} {kpi.annee}",
        meta=f"Situation arrêtée au {kpi.ref_date.strftime('%d/%m/%Y')}  |  Semaine {kpi.semaine_iso}",
    )

    # 2. AGENDA & SYNTHÈSE EXÉCUTIVE
    s2 = add_content_slide(
        prs, "Synthèse Exécutive COCOR",
        f"Vue consolidée à {j['jours_travailles']}/{j['jours_ouvres_mois']} jours ouvrés : {fmt_num(g['hl_mois'])} HL réalisés",
        "Alignement S&OP, pilotage des cadences, pénétration PDV et sécurisation des emballages",
        label, 2, total,
    )
    add_kpi_cards(s2, [
        {"label": "Réalisé Mois", "value": f"{fmt_num(g['hl_mois'])} HL", "delta": f"{fmt_pct(g['vs_r0_mois_pct'])} vs R0 | {fmt_pct(g['vs_a1_mois_pct'])} vs A-1", "positive": g["vs_a1_mois_pct"] >= 0},
        {"label": "Demand Plan S&OP 12M", "value": f"{df_sop['sop_hl'].sum()/1e6:.2f} M HL", "delta": f"vs R0 12M : {fmt_pct((df_sop['sop_hl'].sum()/df_sop['r0_hl'].sum()-1)*100)}", "positive": True},
        {"label": "DN Moyenne Globale", "value": f"{dn['by_typo']['dn_reelle_pct'].mean():.1f}%", "delta": f"Régularité : {dn['by_typo']['regularite_pct'].mean():.1f}% ({dn['latest_week']})", "positive": True},
        {"label": "Taux Déconsignation 12M", "value": f"{dc['trend_12m']['taux_dc_pct'].iloc[-1]:.1f}%", "delta": "Cible : 95.0% | Suivi Plan 1=1", "positive": dc["trend_12m"]["taux_dc_pct"].iloc[-1] >= 95.0},
    ])
    add_callout_box(
        s2, "Ordre du Jour COCOR (5 Blocs Opérationnels)",
        [
            "1. Prévisions S&OP 12 mois glissants & Compte à Rebours Volume / Mix / DRV",
            "2. Pénétration DN, QA/NA & Régularité par typologie de Point de Vente",
            "3. Réapprovisionnement, Stocks Critiques, Ruptures PV & Usines APY/DIE",
            "4. Déconsignation 12 mois glissants par emballage & Plans d'Action 1=1",
            "5. Décisions inter-directions (Commerce / Supply / Finance)",
        ],
        left=0.45, top=2.70, width=12.43, height=3.85, accent_key="STAR_DARK"
    )

    # 3. PRÉVISIONS S&OP 12 MOIS
    s3 = add_content_slide(
        prs, "Prévisions S&OP 12 Mois",
        f"Demand Plan S&OP 12 mois glissants à {df_sop['sop_hl'].sum()/1e6:.2f} M HL (+{((df_sop['sop_hl'].sum()/df_sop['r0_hl'].sum())-1)*100:.1f}% vs Budget R0)",
        "Horizon glissant M+1 à M+12 : alignement capacités usines APY/DIE et besoins commerciaux",
        label, 3, total,
    )
    img_sop = chart_sop_12m(df_sop, "cocor_sop12.png")
    add_chart_image(s3, img_sop, 0.45, 1.35, 12.43, 3.65)
    sop_rows = [
        ["Budget R0", f"{fmt_num(df_sop['r0_hl'].sum())} HL", f"{fmt_num(df_sop['r0_hl'].mean())} HL/m", "Base budgétaire annuelle"],
        ["Objectif R2", f"{fmt_num(df_sop['r2_hl'].sum())} HL", f"{fmt_num(df_sop['r2_hl'].mean())} HL/m", "Révision opérationnelle"],
        ["Demand Plan S&OP", f"{fmt_num(df_sop['sop_hl'].sum())} HL", f"{fmt_num(df_sop['sop_hl'].mean())} HL/m", "Consensus DCM / Supply Chain"],
    ]
    add_styled_table(
        s3, ["Scénario 12M", "Total 12 Mois", "Moyenne / Mois", "Statut"], sop_rows,
        left=0.45, top=5.15, width=12.43, row_height=0.38, col_widths=[2.5, 2.5, 2.5, 4.93], right_align_cols={1, 2}, font_size=9.5
    )

    # 4. COMPTE À REBOURS VOLUME MENSUEL
    s4 = add_content_slide(
        prs, "Compte à Rebours Volume",
        f"Cadence actuelle {fmt_num(g['cadence_actuelle_hl_j'])} HL/j sur {j['jours_travailles']} j ouvrés (reste {j['jours_restants']} j)",
        f"Objectif R0 : {fmt_num(g['r0_mois'])} HL • Reste à faire : {fmt_num(g['reste_a_faire_hl'])} HL",
        label, 4, total,
    )
    add_kpi_cards(s4, [
        {"label": "Jours Ouvrés Travaillés", "value": f"{j['jours_travailles']} / {j['jours_ouvres_mois']}", "delta": f"Avancement temps : {j['avancement_temps_pct']:.1f}%", "positive": True},
        {"label": "Cadence Actuelle", "value": f"{fmt_num(g['cadence_actuelle_hl_j'])} HL/j", "delta": f"Extrapolation : {fmt_num(g['extrap_mois'])} HL", "positive": g["extrap_vs_r0_pct"] >= 0},
        {"label": "Cadence Requise (Reste)", "value": f"{fmt_num(g['cadence_requise_hl_j'])} HL/j", "delta": f"Reste à faire : {fmt_num(g['reste_a_faire_hl'])} HL", "positive": g["cadence_requise_hl_j"] <= g["cadence_actuelle_hl_j"]},
    ])
    img_d = chart_ventes_journalieres(kpi.get_daily_sales_series(), g["r0_mois"], "cocor_daily.png")
    add_chart_image(s4, img_d, 0.45, 2.65, 8.2, 4.15)
    add_callout_box(
        s4, "Lecture Compte à Rebours",
        [
            f"Écart vs A-1 : {fmt_pct(g['vs_a1_mois_pct'])}",
            f"Écart vs Budget R0 : {fmt_pct(g['vs_r0_mois_pct'])}",
            f"Extrapolation vs R0 : {fmt_pct(g['extrap_vs_r0_pct'])}",
            "Règle : Jours ouvrés incluent Samedis, excluent Dimanches & Fériés.",
        ],
        left=8.85, top=2.65, width=4.03, height=4.15, accent_key="STAR_RED"
    )

    # 5. COMPTE À REBOURS PAR SEGMENT & MIX
    s5 = add_content_slide(
        prs, "Compte à Rebours Segment & Mix",
        "Analyse des volumes réalisés par segment et évolution du mix en points vs A-1",
        f"Total MADA : {fmt_num(g['hl_mois'])} HL (R0 : {fmt_num(g['r0_mois'])} HL)",
        label, 5, total,
    )
    seg_rows = []
    for _, r in df_seg.iterrows():
        seg_rows.append([
            r["segment"], fmt_num(r["hl_n"]), fmt_num(r["r0_hl"]),
            fmt_pct(r["vs_r0_pct"]), fmt_pct(r["vs_a1_pct"]),
            f"{r['poids_n_pct']:.1f}%", f"{r['ecart_mix_pts']:+.2f} pts"
        ])
    seg_rows.append([
        "TOTAL MADA", fmt_num(df_seg["hl_n"].sum()), fmt_num(df_seg["r0_hl"].sum()),
        fmt_pct(g["vs_r0_mois_pct"]), fmt_pct(g["vs_a1_mois_pct"]), "100.0%", "0.00 pts"
    ])
    add_styled_table(
        s5, ["Segment", "Réalisé HL", "Budget R0", "vs R0", "vs A-1", "Mix N %", "Écart Mix"], seg_rows,
        left=0.45, top=1.40, width=12.43, row_height=0.48,
        col_widths=[2.1, 1.8, 1.8, 1.5, 1.5, 1.5, 2.23],
        right_align_cols={1, 2, 3, 4, 5, 6}, cond_cols={3: "pct", 4: "pct", 6: "pct"}, font_size=10.0
    )
    add_callout_box(
        s5, "Effet Mix & Valorisation",
        [
            "Le mix 1-BIERES et 3-ENERGY soutient le prix moyen pondéré (Ar/HL).",
            "Surveiller le rattrapage sur les segments à fort potentiel saisonnier avant Décembre.",
        ],
        left=0.45, top=5.30, width=12.43, height=1.35, accent_key="BLUE_ACCENT"
    )

    # 6. COMPTE À REBOURS PAR DRV & TOP AGENCES
    s6 = add_content_slide(
        prs, "Compte à Rebours DRV & Agences",
        "Performance par Direction Régionale des Ventes (DRV) et top agences contributrices",
        "Réalisé vs Budget R0 et vs A-1",
        label, 6, total,
    )
    drv_rows = [
        [r["drv_region"], fmt_num(r["hl_n"]), fmt_num(r["r0_hl"]), fmt_pct(r["vs_r0_pct"]), fmt_pct(r["vs_a1_pct"]), f"{r['poids_n_pct']:.1f}%"]
        for _, r in df_drv.iterrows()
    ]
    add_styled_table(
        s6, ["DRV", "Réalisé HL", "Budget R0", "vs R0", "vs A-1", "Poids %"], drv_rows,
        left=0.45, top=1.35, width=6.1, row_height=0.45,
        col_widths=[1.2, 1.15, 1.15, 0.85, 0.85, 0.9],
        right_align_cols={1, 2, 3, 4, 5}, cond_cols={3: "pct", 4: "pct"}, font_size=9.2
    )
    ag_rows = [
        [r["nom_agence"], r["drv_region"], fmt_num(r["hl_n"]), fmt_pct(r["vs_r0_pct"]), fmt_pct(r["vs_a1_pct"])]
        for _, r in df_ag.head(10).iterrows()
    ]
    add_styled_table(
        s6, ["Top 10 Agences", "DRV", "Réalisé HL", "vs R0", "vs A-1"], ag_rows,
        left=6.75, top=1.35, width=6.13, row_height=0.42,
        col_widths=[2.05, 0.95, 1.13, 1.0, 1.0],
        right_align_cols={2, 3, 4}, cond_cols={3: "pct", 4: "pct"}, font_size=8.8
    )

    # 7. PÉNÉTRATION DN PAR TYPOLOGIE DE PDV
    s7 = add_content_slide(
        prs, "Pénétration DN par Typologie",
        f"Distribution Numérique (DN) moyenne à {dn['by_typo']['dn_reelle_pct'].mean():.1f}% sur {dn['latest_week']}",
        "Comparatif Univers, Clients Distincts Cumulés, DN Réelle vs Cible par typologie PDV",
        label, 7, total,
    )
    dn_rows = [
        [
            r["typologie_pdv"], fmt_num(r["univers_total"]), fmt_num(r["cumul_clients"]),
            f"{r['dn_reelle_pct']:.1f}%", f"{r['cible_dn_pct']:.1f}%",
            f"{r['dn_reelle_pct']-r['cible_dn_pct']:+.1f} pts", f"{r['qa_na_cols']:.1f}"
        ]
        for _, r in dn["by_typo"].iterrows()
    ]
    add_styled_table(
        s7, ["Typologie PDV", "Univers", "Clients Cum.", "DN Réelle", "Cible DN", "Écart Cible", "QA/NA (Cols)"], dn_rows,
        left=0.45, top=1.40, width=12.43, row_height=0.46,
        col_widths=[1.9, 1.5, 1.7, 1.6, 1.6, 1.9, 2.23],
        right_align_cols={1, 2, 3, 4, 5, 6}, cond_cols={5: "pct"}, font_size=9.5
    )

    # 8. COURBE DN CUMULATIVE & OBJECTIFS
    s8 = add_content_slide(
        prs, "Trajectoire DN Hebdomadaire",
        "Progression continue de la DN cumulée sur les 13 dernières semaines (S36 à S48)",
        "Nombre de clients actifs hebdomadaires (barres) vs DN cumulée (%) et Cible (%)",
        label, 8, total,
    )
    img_dn = chart_dn_courbe_hebdo(dn["trend_hebdo"], "cocor_dn_hebdo.png")
    add_chart_image(s8, img_dn, 0.45, 1.40, 12.43, 5.1)

    # 9. ANALYSE QA/NA & TAUX DE RÉGULARITÉ
    s9 = add_content_slide(
        prs, "QA / NA & Régularité Réachat",
        f"Taux de régularité réachat en hausse à {dn['trend_hebdo']['regularite_pct'].iloc[-1]:.1f}% en {dn['latest_week']}",
        "Quantité Achetée par Acheteur (QA/NA en cols) et fidélisation hebdomadaire",
        label, 9, total,
    )
    img_qa = chart_qa_na_regularite(dn["trend_hebdo"], "cocor_qa_na.png")
    add_chart_image(s9, img_qa, 0.45, 1.40, 12.43, 5.1)

    # 10. FRÉQUENCE D'ACHAT & VOLUME MOYEN PAR COMMANDE
    s10 = add_content_slide(
        prs, "Comportement d'Achat PDV",
        "Fréquence d'achat hebdomadaire et volume moyen par commande selon la typologie",
        "Indicateurs d'activation et d'intensité d'achat",
        label, 10, total,
    )
    freq_rows = [
        [
            r["typologie_pdv"], f"{r['freq_hebdo']:.2f}x / sem",
            f"{r['vol_moy_cmd']:.2f} HL", f"{r['qa_na_hecto']:.2f} HL",
            f"{r['regularite_pct']:.1f}%"
        ]
        for _, r in dn["by_typo"].iterrows()
    ]
    add_styled_table(
        s10, ["Typologie PDV", "Fréquence Hebdo", "Vol. Moy / Cmd", "Vol. Hebdo / Client", "Taux Régularité"], freq_rows,
        left=0.45, top=1.40, width=12.43, row_height=0.48,
        col_widths=[2.4, 2.4, 2.5, 2.6, 2.53],
        right_align_cols={1, 2, 3, 4}, font_size=9.5
    )

    # 11. RÉAPPROVISIONNEMENT & COUVERTURE AGENCES
    s11 = add_content_slide(
        prs, "Réapprovisionnement Agences",
        "État des stocks agences, en-cours de transit et délais d'arrivée prévus",
        f"Situation consolidée au {stk['date']} — Priorisation des expéditions",
        label, 11, total,
    )
    reap_rows = [
        [r["nom_agence"], r["sku_nom"], f"{r['stock_restant_ag']:.0f}", f"{r['en_cours']:.0f}", f"{r['couverture_jours']:.1f} j", f"{r['prevision_arrivee_jours']} j", r["statut_agence"]]
        for _, r in stk["alertes_df"].head(11).iterrows()
    ]
    add_styled_table(
        s11, ["Agence", "SKU", "Stock Ag.", "En-cours", "Couv. (j)", "Arrivée", "Statut"], reap_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.44,
        col_widths=[2.5, 2.4, 1.3, 1.3, 1.4, 1.4, 2.13],
        right_align_cols={2, 3, 4, 5}, cond_cols={6: "statut"}, font_size=9.2
    )

    # 12. FOCUS STOCKS CRITIQUES & RUPTURES PV
    s12 = add_content_slide(
        prs, "Stocks Critiques & Ruptures PV",
        f"Impact ruptures estimé à {fmt_num(stk['rupture_pv_total_hl'])} HL ({stk['taux_rupture_moy_pct']:.2f}% taux moyen)",
        "Lignes Agence x SKU en statut Rupture (<= 2j) ou Critique (<= 7j)",
        label, 12, total,
    )
    rupt_rows = [
        [r["nom_agence"], r["drv_region"], r["sku_nom"], f"{r['couverture_jours']:.1f} j", f"{r['rupture_pv_hl']:.1f} HL", f"{r['taux_rupture_hecto_pct']:.2f}%", r["statut_agence"]]
        for _, r in stk["alertes_df"].head(11).iterrows()
    ]
    add_styled_table(
        s12, ["Agence", "DRV", "SKU", "Couv.", "Rupture PV", "Taux Rupt.", "Statut"], rupt_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.44,
        col_widths=[2.3, 1.2, 2.4, 1.2, 1.6, 1.6, 2.13],
        right_align_cols={3, 4, 5}, cond_cols={6: "statut"}, font_size=9.2
    )

    # 13. STOCK USINES (APY/DIE) & PARC CAGEOTS
    s13 = add_content_slide(
        prs, "Stocks Usines & Parc Cageots",
        f"Stock APY à {fmt_num(stk['stock_apy'])} HL, DIE à {fmt_num(stk['stock_die'])} HL et couverture cageots à {stk['couv_cageots_j']:.1f} j",
        "Évolution du stock moyen cageots et de la couverture sur les 12 dernières semaines",
        label, 13, total,
    )
    add_kpi_cards(s13, [
        {"label": "Stock Usine APY", "value": f"{fmt_num(stk['stock_apy'])} HL", "delta": "Capacité tampon Centre/Est/Sud", "positive": True},
        {"label": "Stock Usine DIE", "value": f"{fmt_num(stk['stock_die'])} HL", "delta": "Capacité tampon Zone Nord", "positive": True},
        {"label": "Stock Moyen Cageots", "value": f"{fmt_num(stk['stock_cageots'])}", "delta": f"Couverture : {stk['couv_cageots_j']:.1f} jours (Seuil 10j)", "positive": stk["couv_cageots_j"] >= 10},
    ])
    img_c = chart_stock_cageots(stk["trend_df"], "cocor_cageots.png")
    add_chart_image(s13, img_c, 0.45, 2.65, 12.43, 4.15)

    # 14. DÉCONSIGNATION MOIS & CUMUL ANNÉE PAR EMBALLAGE
    s14 = add_content_slide(
        prs, "Déconsignation par Emballage",
        "Performance déconsignation Mois, Cumul Année et 12 Mois Glissants par type d'emballage",
        "Objectif cible : >= 95.0% • Alerte rouge si < 88.0%",
        label, 14, total,
    )
    dc_sum = dc["summary_df"]
    dc_rows = []
    for emb in ["Global", "Brune 50", "Verte 33", "65 Verte"]:
        sub = dc_sum[dc_sum["type_emballage"] == emb].set_index("periode_type")
        m_v = sub.loc["MOIS", "taux_dc_pct"] if "MOIS" in sub.index else 0.0
        y_v = sub.loc["CUMUL_ANNEE", "taux_dc_pct"] if "CUMUL_ANNEE" in sub.index else 0.0
        g_v = sub.loc["12_MOIS_GLISSANT", "taux_dc_pct"] if "12_MOIS_GLISSANT" in sub.index else 0.0
        ec_b = int(sub.loc["MOIS", "ecart_dc_btls"]) if "MOIS" in sub.index else 0
        ec_c = int(sub.loc["MOIS", "ecart_dc_cols"]) if "MOIS" in sub.index else 0
        ds_i = int(sub.loc["MOIS", "nb_ds_impactants"]) if "MOIS" in sub.index else 0
        dc_rows.append([emb, f"{m_v:.1f}%", f"{y_v:.1f}%", f"{g_v:.1f}%", fmt_num(ec_c), fmt_num(ec_b), str(ds_i)])
    add_styled_table(
        s14, ["Emballage", "Taux Mois", "Cumul YTD", "12M Gliss.", "Écart Cols", "Écart Btls", "DS Impactants"], dc_rows,
        left=0.45, top=1.45, width=12.43, row_height=0.58,
        col_widths=[2.0, 1.6, 1.6, 1.6, 1.8, 1.9, 1.93],
        right_align_cols={1, 2, 3, 4, 5, 6}, cond_cols={1: "dc", 2: "dc", 3: "dc"}, font_size=10.0
    )
    add_callout_box(
        s14, "Analyse Emballages Consignés",
        [
            "La 65 Verte maintient une bonne rotation grâce aux enlèvements directs DS.",
            "Effort prioritaire requis sur Brune 50 et Verte 33 en zones périphériques.",
        ],
        left=0.45, top=4.70, width=12.43, height=1.8, accent_key="STAR_RED"
    )

    # 15. DÉCONSIGNATION TENDANCE 12 MOIS GLISSANTS
    s15 = add_content_slide(
        prs, "Déconsignation 12 Mois Glissants",
        "Trajectoire du taux de déconsignation Global 12M glissants vs Cible 95.0%",
        "Suivi de la restitution nette sur fenêtre mobile de 12 mois",
        label, 15, total,
    )
    img_dc = chart_deconsignation_12m(dc["trend_12m"], "cocor_dc12m.png")
    add_chart_image(s15, img_dc, 0.45, 1.40, 12.43, 5.1)

    # 16. PLANS D'ACTION 1=1 PAR AGENCE
    s16 = add_content_slide(
        prs, "Plans d'Action 1=1 Déconsignation",
        "Ciblage des agences sous 95% (12M glissants) et actions 1=1 déployées",
        "Classement par taux de déconsignation croissant — Suivi hebdomadaire MV / DS",
        label, 16, total,
    )
    ag_dc_rows = [
        [r["nom_agence"], r["drv_region"], f"{r['taux_dc_pct']:.1f}%", fmt_num(r["ecart_dc_cols"]), str(int(r["nb_ds_impactants"])), r["action_1_egal_1"]]
        for _, r in dc["agences_1_egal_1"].head(11).iterrows()
    ]
    add_styled_table(
        s16, ["Agence", "DRV", "Taux 12M", "Écart Cols", "DS Imp.", "Action 1=1 Déployée"], ag_dc_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.44,
        col_widths=[2.1, 1.0, 1.1, 1.2, 0.9, 6.13],
        right_align_cols={2, 3, 4}, cond_cols={2: "dc"}, font_size=8.8
    )

    # 17. DÉCISIONS COCOR & PROCHAINES ÉTAPES
    s17 = add_content_slide(
        prs, "Décisions COCOR & S&OP",
        "Feuille de route opérationnelle pour la clôture du mois et le cycle S&OP suivant",
        "Engagements DCM, Supply Chain et Contrôle de Gestion",
        label, 17, total,
    )
    add_callout_box(
        s17, "Décisions Commerciales",
        [
            f"Atteindre la cadence de {fmt_num(g['cadence_requise_hl_j'])} HL/j sur les {j['jours_restants']} derniers jours ouvrés.",
            "Valider les engagements S&OP M+1 à M+3 avec les DRV pour anticiper le pic festif.",
        ],
        left=0.45, top=1.40, width=6.05, height=2.5, accent_key="STAR_RED"
    )
    add_callout_box(
        s17, "Décisions Supply & Emballages",
        [
            "Débloquer les transferts inter-agences vers le Sud (FTD, MDV, IHS).",
            "Appliquer le blocage crédit emballage sur les DS < 88% de taux DC.",
        ],
        left=6.83, top=1.40, width=6.05, height=2.5, accent_key="KPI_GREEN"
    )
    add_callout_box(
        s17, "Prochain Rendez-vous",
        [
            f"Prochain COCOR DCM : Semaine S{kpi.semaine_num+1:02d} • Revue des plans d'action 1=1 et clôture mensuelle.",
        ],
        left=0.45, top=4.20, width=12.43, height=2.2, accent_key="STAR_DARK"
    )

    out_path = out_dir / f"COCOR_DCM_{ddmmyy}.pptx"
    prs.save(out_path)
    print(f"[OK] COCOR DCM généré : {out_path}")
    return out_path

# ==============================================================================
# SECTION : generate_mensuel.py
# ==============================================================================

from pathlib import Path

NAV_SECTIONS = ["Synthèse", "Résultats", "Canaux/FV", "RTM & DN", "Supply/DC", "Trade & M+1"]


def fmt_num(v: float, dec: int = 0) -> str:
    return f"{v:,.{dec}f}".replace(",", " ")


def fmt_pct(v: float) -> str:
    sign = "+" if v >= 0 else ""
    return f"{sign}{v:.1f}%"


def generate_mensuel(kpi: KPIEngine, out_dir: Path = OUTPUT_DIR) -> Path:
    prs = create_presentation()
    total = 28
    label = f"Reporting DCM Mensuel — {kpi.mois_nom} {kpi.annee}"

    g = kpi.get_global_kpis()
    j = kpi.jours_info
    df_hist = kpi.get_historique_annuel()
    df_seg_m = kpi.get_breakdown("segment", "MOIS")
    df_seg_y = kpi.get_breakdown("segment", "YTD")
    df_marq = kpi.get_breakdown("marque", "MOIS")
    df_fmt = kpi.get_breakdown("format", "MOIS")
    df_emb = kpi.get_breakdown("type_emballage", "MOIS")
    df_drv_m = kpi.get_breakdown("drv_region", "MOIS")
    df_drv_y = kpi.get_breakdown("drv_region", "YTD")
    df_ag_m = kpi.get_breakdown("code_agence", "MOIS").merge(
        kpi.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left"
    )
    df_ag_y = kpi.get_breakdown("code_agence", "YTD").merge(
        kpi.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left"
    )
    df_canal = kpi.get_breakdown("canal_macro", "MOIS")
    df_circ = kpi.get_breakdown("circuit", "MOIS")
    df_typo = kpi.get_breakdown("typologie_pdv", "MOIS")
    df_tv = kpi.get_breakdown("type_vente", "MOIS")
    df_mv = kpi.get_force_vente_perf("MV")
    df_cs = kpi.get_force_vente_perf("CS")
    dn = kpi.get_dn_summary()
    stk = kpi.get_stocks_summary()
    cred = kpi.get_credit_summary()
    dc = kpi.get_deconsignation_summary()
    df_lanc = kpi.get_lancements_perf()
    df_sop = kpi.get_sop_12m_rolling()

    def s_add(num, kicker, title, subtitle, nav):
        return add_content_slide(prs, kicker, title, subtitle, label, num, total, NAV_SECTIONS, nav)

    # 1. COVER
    add_cover_slide(
        prs,
        kicker="STAR Madagascar • Direction Commerciale & Marketing",
        title=f"Reporting DCM Mensuel — {kpi.mois_nom} {kpi.annee}",
        subtitle="Bilan complet : Historique, Résultats Mois & Cumul YTD, Canaux, Force de Vente, RTM/e-Leader, Supply, Crédit, Trade & Perspectives M+1",
        meta=f"Arrêté au {kpi.ref_date.strftime('%d/%m/%Y')}  |  Socle de données unifié STAR DCM",
    )

    # 2. SOMMAIRE & FAITS MARQUANTS
    s2 = s_add(2, "Sommaire & Faits Marquants",
               f"Croissance YTD de {fmt_pct(g['vs_a1_ytd_pct'])} à {g['hl_ytd']/1e6:.2f} M HL ; CA mensuel à {g['ca_mois_milliard']:.1f} Mds Ar",
               "Architecture du reporting en 6 chapitres et faits marquants du mois", "Synthèse")
    add_kpi_cards(s2, [
        {"label": f"Volume {kpi.mois_nom}", "value": f"{fmt_num(g['hl_mois'])} HL", "delta": f"{fmt_pct(g['vs_a1_mois_pct'])} vs A-1 | {fmt_pct(g['vs_a2_mois_pct'])} vs A-2", "positive": g["vs_a1_mois_pct"] >= 0},
        {"label": "Cumul YTD", "value": f"{g['hl_ytd']/1e6:.2f} M HL", "delta": f"{fmt_pct(g['vs_a1_ytd_pct'])} vs A-1 | {fmt_pct(g['vs_r0_ytd_pct'])} vs R0", "positive": g["vs_a1_ytd_pct"] >= 0},
        {"label": "CA Mois / YTD", "value": f"{g['ca_mois_milliard']:.1f} Mds Ar", "delta": f"Cumul YTD : {g['ca_ytd_milliard']:.1f} Mds Ar", "positive": True},
        {"label": "Taux Déconsignation 12M", "value": f"{dc['trend_12m']['taux_dc_pct'].iloc[-1]:.1f}%", "delta": f"Crédit : {cred['comparatif_3ans'].iloc[-1]['duree_moy_paiement_j']:.1f} j moy.", "positive": True},
    ])
    add_callout_box(
        s2, "Structure du Reporting Mensuel (28 Slides)",
        [
            "1. Synthèse & Historique Long Terme (Slides 2–3)",
            "2. Résultats Globaux, Segments, Marques, Formats, DRV & 17 Agences (Slides 4–11)",
            "3. Canaux Modern Trade / Spéciaux & Force de Vente MV/CS (Slides 12–16)",
            "4. Route to Market, e-Leader & Pénétration DN / QA-NA (Slides 17–18)",
            "5. Supply Chain, Crédit Clients & Déconsignation (Slides 19–21)",
            "6. Trade Marketing, Peintures, Parc Froid, Lancements & Perspectives M+1 (Slides 22–28)",
        ],
        left=0.45, top=2.65, width=12.43, height=4.0, accent_key="STAR_DARK"
    )

    # 3. HISTORIQUE LONG TERME 1993-2026
    s3 = s_add(3, "Historique Long Terme",
               f"Une trajectoire de croissance de 1.15 M HL (1993) à {df_hist['volume_m_hl'].iloc[-1]:.2f} M HL (2026)",
               "Évolution annuelle des volumes STAR Madagascar sur 34 exercices (Millions HL)", "Synthèse")
    img_h = chart_historique_1993_2026(df_hist, "mens_hist.png")
    add_chart_image(s3, img_h, 0.45, 1.35, 12.43, 4.35)
    add_callout_box(
        s3, "Lecture Historique",
        [
            "Triplement des volumes en 30 ans porté par la Bière (THB), les Boissons Gazeuses et les Eaux.",
            "Reprise post-2020 soutenue par l'extension du parc froid, les formats PET/CAN et l'innovation.",
        ],
        left=0.45, top=5.75, width=12.43, height=1.15, accent_key="STAR_RED"
    )

    # 4. RÉSULTATS GLOBAUX MOIS & CUMUL YTD
    s4 = s_add(4, "Résultats Globaux",
               "Synthèse comparative Mois & Cumul YTD vs A-1, A-2 et Budget R0",
               f"Cohérence totale MADA : {fmt_num(g['hl_mois'])} HL sur le mois et {fmt_num(g['hl_ytd'])} HL en cumul", "Résultats")
    glob_rows = [
        ["Volume (HL)", fmt_num(g["hl_mois"]), fmt_num(g["hl_mois_a1"]), fmt_pct(g["vs_a1_mois_pct"]), fmt_pct(g["vs_r0_mois_pct"]),
         fmt_num(g["hl_ytd"]), fmt_num(g["hl_ytd_a1"]), fmt_pct(g["vs_a1_ytd_pct"]), fmt_pct(g["vs_r0_ytd_pct"])],
        ["CA (Mds Ar)", f"{g['ca_mois_milliard']:.2f}", f"{g['ca_mois_a1_milliard']:.2f}",
         fmt_pct((g["ca_mois_milliard"]/max(0.01, g["ca_mois_a1_milliard"])-1)*100), "-",
         f"{g['ca_ytd_milliard']:.2f}", "-", "-", "-"],
    ]
    add_styled_table(
        s4, ["Indicateur", "Mois N", "Mois A-1", "vs A-1 M", "vs R0 M", "YTD N", "YTD A-1", "vs A-1 YTD", "vs R0 YTD"],
        glob_rows, left=0.45, top=1.40, width=12.43, row_height=0.55,
        col_widths=[1.8, 1.35, 1.35, 1.25, 1.25, 1.5, 1.5, 1.25, 1.18],
        right_align_cols={1, 2, 3, 4, 5, 6, 7, 8}, cond_cols={3: "pct", 4: "pct", 7: "pct", 8: "pct"}, font_size=9.5
    )
    img_sais = chart_saisonnalite_3ans(kpi.ventes_enr, "mens_sais.png")
    add_chart_image(s4, img_sais, 0.45, 3.20, 12.43, 3.65)

    # 5. PERFORMANCE PAR SEGMENT MOIS & YTD
    s5 = s_add(5, "Performance Segments",
               "Résultats Mois & Cumul YTD par Segment — Contributions et écarts vs A-1 / R0",
               "6 segments officiels : 1-BIERES, 2-BG, 3-ENERGY, 4-EAUX, 5-ALCOMIX, 7-VIN", "Résultats")
    seg_m_y = df_seg_m.merge(df_seg_y[["segment", "hl_n", "vs_a1_pct", "vs_r0_pct"]], on="segment", suffixes=("_m", "_y"))
    sy_rows = []
    for _, r in seg_m_y.iterrows():
        sy_rows.append([
            r["segment"], fmt_num(r["hl_n_m"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct_m"]), fmt_pct(r["vs_r0_pct_m"]),
            fmt_num(r["hl_n_y"]), fmt_pct(r["vs_a1_pct_y"]), fmt_pct(r["vs_r0_pct_y"])
        ])
    sy_rows.append([
        "TOTAL MADA", fmt_num(g["hl_mois"]), "100.0%", fmt_pct(g["vs_a1_mois_pct"]), fmt_pct(g["vs_r0_mois_pct"]),
        fmt_num(g["hl_ytd"]), fmt_pct(g["vs_a1_ytd_pct"]), fmt_pct(g["vs_r0_ytd_pct"])
    ])
    add_styled_table(
        s5, ["Segment", "Mois HL", "Poids", "vs A-1 M", "vs R0 M", "YTD HL", "vs A-1 YTD", "vs R0 YTD"], sy_rows,
        left=0.45, top=1.40, width=12.43, row_height=0.52,
        col_widths=[2.0, 1.6, 1.1, 1.4, 1.4, 1.9, 1.5, 1.53],
        right_align_cols={1, 2, 3, 4, 5, 6, 7}, cond_cols={3: "pct", 4: "pct", 6: "pct", 7: "pct"}, font_size=9.5
    )

    # 6. ÉVOLUTION MENSUELLE & SAISONNALITÉ
    s6 = s_add(6, "Saisonnalité 2024–2026",
               "Profil saisonnier marqué : reprise dès Septembre et pic attendu en Décembre",
               "Comparaison mensuelle des volumes (k HL) sur les 3 derniers exercices", "Résultats")
    add_chart_image(s6, img_sais, 0.45, 1.40, 12.43, 5.1)

    # 7. PERFORMANCE PAR MARQUE PHARE
    s7 = s_add(7, "Performance par Marque",
               "THB, Eau Vive et BBA concentrent l'essentiel des volumes ; FOSA et XXL dynamisent la croissance",
               f"Top marques sur {kpi.mois_nom} {kpi.annee}", "Résultats")
    mq_rows = [
        [r["marque"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), fmt_pct(r["vs_a2_pct"]), f"{r['ecart_mix_pts']:+.2f} pts"]
        for _, r in df_marq.head(12).iterrows()
    ]
    add_styled_table(
        s7, ["Marque", "Volume (HL)", "Poids %", "vs A-1", "vs A-2", "Écart Mix"], mq_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.41,
        col_widths=[2.8, 2.0, 1.6, 2.0, 2.0, 2.03],
        right_align_cols={1, 2, 3, 4, 5}, cond_cols={3: "pct", 4: "pct", 5: "pct"}, font_size=9.0
    )

    # 8. MIX FORMAT & EMBALLAGE
    s8 = s_add(8, "Mix Format & Emballage",
               "Analyse des formats (VER, PET, CAN, FUT) et types d'emballage consigné vs perdu",
               f"Répartition des {fmt_num(g['hl_mois'])} HL du mois", "Résultats")
    fmt_rows = [[r["format"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"])] for _, r in df_fmt.iterrows()]
    add_styled_table(
        s8, ["Format", "Volume (HL)", "Poids %", "vs A-1"], fmt_rows,
        left=0.45, top=1.45, width=5.8, row_height=0.52, col_widths=[1.5, 1.6, 1.3, 1.4],
        right_align_cols={1, 2, 3}, cond_cols={3: "pct"}, font_size=9.5
    )
    emb_rows = [[r["type_emballage"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"])] for _, r in df_emb.iterrows()]
    add_styled_table(
        s8, ["Type Emballage", "Volume (HL)", "Poids %", "vs A-1"], emb_rows,
        left=6.65, top=1.45, width=6.23, row_height=0.52, col_widths=[1.8, 1.6, 1.3, 1.53],
        right_align_cols={1, 2, 3}, cond_cols={3: "pct"}, font_size=9.5
    )
    img_seg_m = chart_segment_bars(df_seg_m, "mens_seg.png")
    add_chart_image(s8, img_seg_m, 0.45, 4.15, 6.2, 2.75)
    add_callout_box(
        s8, "Faits Marquants Packaging",
        [
            "Progression continue du format CAN (+FOSA & XXL) sur les circuits urbains.",
            "Le verre consigné (65 Verte, Brune 50) reste le socle du canal Traditionnel.",
        ],
        left=6.85, top=4.15, width=6.03, height=2.75, accent_key="STAR_RED"
    )

    # 9. RÉSULTATS PAR DRV MOIS & YTD
    s9 = s_add(9, "Performance par DRV",
               "Les DRV Centre et Est portent près de la moitié des volumes nationaux",
               "Synthèse Mois & Cumul YTD par Direction Régionale des Ventes", "Résultats")
    drv_my = df_drv_m.merge(df_drv_y[["drv_region", "hl_n", "vs_a1_pct", "vs_r0_pct"]], on="drv_region", suffixes=("_m", "_y"))
    dr_rows = [
        [r["drv_region"], fmt_num(r["hl_n_m"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct_m"]), fmt_pct(r["vs_r0_pct_m"]),
         fmt_num(r["hl_n_y"]), fmt_pct(r["vs_a1_pct_y"]), fmt_pct(r["vs_r0_pct_y"])]
        for _, r in drv_my.iterrows()
    ]
    add_styled_table(
        s9, ["DRV", "Mois HL", "Poids", "vs A-1 M", "vs R0 M", "YTD HL", "vs A-1 YTD", "vs R0 YTD"], dr_rows,
        left=0.45, top=1.45, width=12.43, row_height=0.55,
        col_widths=[1.6, 1.6, 1.1, 1.4, 1.4, 2.0, 1.65, 1.68],
        right_align_cols={1, 2, 3, 4, 5, 6, 7}, cond_cols={3: "pct", 4: "pct", 6: "pct", 7: "pct"}, font_size=9.5
    )

    # 10. CLASSEMENT DES 17 AGENCES - MOIS
    s10 = s_add(10, "Agences — Mois",
                f"Classement complet des 17 agences sur {kpi.mois_nom} {kpi.annee}",
                "Volume réalisé (HL), poids MADA, écart vs A-1 et vs Budget R0", "Résultats")
    agm_rows = [
        [r["nom_agence"], r["drv_region"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), fmt_pct(r["vs_r0_pct"])]
        for _, r in df_ag_m.iterrows()
    ]
    add_styled_table(
        s10, ["Agence", "DRV", "Volume Mois (HL)", "Poids %", "vs A-1", "vs R0"], agm_rows,
        left=0.45, top=1.28, width=12.43, row_height=0.31,
        col_widths=[3.6, 1.6, 2.2, 1.5, 1.75, 1.78],
        right_align_cols={2, 3, 4, 5}, cond_cols={4: "pct", 5: "pct"}, font_size=8.4
    )

    # 11. CLASSEMENT DES 17 AGENCES - CUMUL YTD
    s11 = s_add(11, "Agences — Cumul YTD",
                f"Classement complet des 17 agences en cumul YTD (Janvier – {kpi.mois_nom} {kpi.annee})",
                "Volume cumulé (HL), poids MADA, écart vs A-1 et vs Budget R0 YTD", "Résultats")
    agy_rows = [
        [r["nom_agence"], r["drv_region"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), fmt_pct(r["vs_r0_pct"])]
        for _, r in df_ag_y.iterrows()
    ]
    add_styled_table(
        s11, ["Agence", "DRV", "Volume YTD (HL)", "Poids %", "vs A-1 YTD", "vs R0 YTD"], agy_rows,
        left=0.45, top=1.28, width=12.43, row_height=0.31,
        col_widths=[3.6, 1.6, 2.2, 1.5, 1.75, 1.78],
        right_align_cols={2, 3, 4, 5}, cond_cols={4: "pct", 5: "pct"}, font_size=8.4
    )

    # 12. CANAUX DE DISTRIBUTION MACRO
    s12 = s_add(12, "Canaux de Distribution",
                "Le canal Traditionnel reste majoritaire ; Modern Trade et Alternatif progressent",
                "Répartition par macro-canal (Traditionnel, Modern Trade, Alternatif, Export)", "Canaux/FV")
    can_rows = [
        [r["canal_macro"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), f"{r['ecart_mix_pts']:+.2f} pts"]
        for _, r in df_canal.iterrows()
    ]
    add_styled_table(
        s12, ["Canal Macro", "Volume Mois (HL)", "Poids %", "vs A-1", "Écart Mix"], can_rows,
        left=0.45, top=1.50, width=12.43, row_height=0.55,
        col_widths=[3.2, 2.5, 2.0, 2.3, 2.43],
        right_align_cols={1, 2, 3, 4}, cond_cols={3: "pct", 4: "pct"}, font_size=10.0
    )

    # 13. MODERN TRADE & CIRCUITS SPÉCIAUX
    s13 = s_add(13, "Modern Trade & Circuits Spéciaux",
                "Performance détaillée par circuit commercial (G1, S1 GMS, D32, D30, D13, D60, C3)",
                "Dynamique des circuits à forte valeur ajoutée", "Canaux/FV")
    circ_rows = [
        [r["circuit"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"]), fmt_pct(r["vs_a2_pct"])]
        for _, r in df_circ.iterrows()
    ]
    add_styled_table(
        s13, ["Circuit", "Volume Mois (HL)", "Poids %", "vs A-1", "vs A-2"], circ_rows,
        left=0.45, top=1.40, width=12.43, row_height=0.48,
        col_widths=[3.6, 2.4, 2.0, 2.2, 2.23],
        right_align_cols={1, 2, 3, 4}, cond_cols={3: "pct", 4: "pct"}, font_size=9.5
    )

    # 14. DIRECT VS INDIRECT & TYPOLOGIE PDV
    s14 = s_add(14, "Direct/Indirect & Typologie PDV",
                "Répartition Ventes Directes vs Indirectes et contribution des 9 typologies PDV",
                "Pilotage de la couverture aval", "Canaux/FV")
    tv_rows = [[r["type_vente"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"])] for _, r in df_tv.iterrows()]
    add_styled_table(
        s14, ["Type Vente", "Volume (HL)", "Poids %", "vs A-1"], tv_rows,
        left=0.45, top=1.40, width=5.6, row_height=0.52, col_widths=[1.6, 1.5, 1.2, 1.3],
        right_align_cols={1, 2, 3}, cond_cols={3: "pct"}, font_size=9.5
    )
    tp_rows = [[r["typologie_pdv"], fmt_num(r["hl_n"]), f"{r['poids_n_pct']:.1f}%", fmt_pct(r["vs_a1_pct"])] for _, r in df_typo.iterrows()]
    add_styled_table(
        s14, ["Typologie PDV", "Volume (HL)", "Poids %", "vs A-1"], tp_rows,
        left=6.35, top=1.40, width=6.53, row_height=0.45, col_widths=[1.9, 1.7, 1.4, 1.53],
        right_align_cols={1, 2, 3}, cond_cols={3: "pct"}, font_size=9.2
    )

    # 15. PERFORMANCE FORCE DE VENTE - MV & JPM
    s15 = s_add(15, "Force de Vente — MV",
                "Performance des Managers des Ventes (MV) et statut JPM sur le mois",
                "Top 12 MV classés par volume réalisé (HL)", "Canaux/FV")
    mv_rows = [
        [r["nom_complet"], r["nom_agence"], r["drv_region"], "Oui" if r["est_jpm"] else "Non",
         fmt_num(r["volume_hl"]), f"{r['ca_ar']/1e6:,.1f} M", fmt_num(r["nb_commandes"])]
        for _, r in df_mv.head(12).iterrows()
    ]
    add_styled_table(
        s15, ["Manager des Ventes", "Agence", "DRV", "JPM", "Vol (HL)", "CA (M Ar)", "Commandes"], mv_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.42,
        col_widths=[2.4, 2.5, 1.2, 0.9, 1.8, 1.8, 1.83],
        right_align_cols={4, 5, 6}, font_size=9.0
    )

    # 16. PERFORMANCE FORCE DE VENTE - CS
    s16 = s_add(16, "Force de Vente — CS",
                "Performance des Chefs de Secteur (CS) — Exécution terrain et activation références",
                "Top 12 CS classés par volume réalisé (HL)", "Canaux/FV")
    cs_rows = [
        [r["nom_complet"], r["nom_agence"], r["drv_region"], fmt_num(r["volume_hl"]),
         f"{r['ca_ar']/1e6:,.1f} M", fmt_num(r["nb_commandes"]), f"{r['nb_refs']:.1f}"]
        for _, r in df_cs.head(12).iterrows()
    ]
    add_styled_table(
        s16, ["Chef de Secteur", "Agence", "DRV", "Vol (HL)", "CA (M Ar)", "Commandes", "Réf. Moy"], cs_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.42,
        col_widths=[2.4, 2.5, 1.2, 1.8, 1.8, 1.5, 1.23],
        right_align_cols={3, 4, 5, 6}, font_size=9.0
    )

    # 17. RTM & DÉPLOIEMENT E-LEADER
    s17 = s_add(17, "Route to Market & e-Leader",
                "Digitalisation du réseau DS : progression continue des inscrits et actifs e-Leader",
                "Suivi mensuel du déploiement e-Leader sur les 280 Distributeurs STAR", "RTM & DN")
    rtm_now = kpi.fact_rtm[kpi.fact_rtm["num_mois"] == kpi.num_mois].iloc[0]
    add_kpi_cards(s17, [
        {"label": "Univers DS", "value": f"{int(rtm_now['nb_ds_total'])} DS", "delta": "Réseau national", "positive": None},
        {"label": "DS Inscrits e-Leader", "value": f"{int(rtm_now['nb_ds_eleader_inscrits'])}", "delta": f"{rtm_now['nb_ds_eleader_inscrits']/rtm_now['nb_ds_total']*100:.1f}% de couverture", "positive": True},
        {"label": "DS Actifs Mensuels", "value": f"{int(rtm_now['nb_ds_eleader_actifs'])}", "delta": f"{rtm_now['nb_ds_eleader_actifs']/rtm_now['nb_ds_eleader_inscrits']*100:.1f}% taux d'activité", "positive": True},
        {"label": "Licences Déployées", "value": f"{int(rtm_now['licences_deployees'])}", "delta": "Équipement force de vente DS", "positive": True},
    ])
    rtm_rows = [
        [r["mois"], str(r["nb_ds_total"]), str(r["nb_ds_eleader_inscrits"]), str(r["nb_ds_eleader_actifs"]),
         f"{r['nb_ds_eleader_actifs']/r['nb_ds_eleader_inscrits']*100:.1f}%", str(r["licences_deployees"])]
        for _, r in kpi.fact_rtm.tail(8).iterrows()
    ]
    add_styled_table(
        s17, ["Mois 2026", "DS Total", "Inscrits", "Actifs", "Taux Activité", "Licences"], rtm_rows,
        left=0.45, top=2.65, width=12.43, row_height=0.45,
        col_widths=[2.2, 2.0, 2.0, 2.0, 2.1, 2.13],
        right_align_cols={1, 2, 3, 4, 5}, font_size=9.5
    )

    # 18. PÉNÉTRATION DN, QA/NA & RÉGULARITÉ
    s18 = s_add(18, "DN, QA/NA & Régularité",
                f"Bilan pénétration DN à {dn['by_typo']['dn_reelle_pct'].mean():.1f}% et régularité à {dn['by_typo']['regularite_pct'].mean():.1f}%",
                "Progression hebdomadaire (S36–S48) et qualité d'achat PDV", "RTM & DN")
    img_dn_m = chart_dn_courbe_hebdo(dn["trend_hebdo"], "mens_dn.png")
    add_chart_image(s18, img_dn_m, 0.45, 1.40, 6.1, 4.9)
    img_qa_m = chart_qa_na_regularite(dn["trend_hebdo"], "mens_qa.png")
    add_chart_image(s18, img_qa_m, 6.75, 1.40, 6.1, 4.9)

    # 19. STOCKS, RUPTURES & TAUX DE SERVICE LOGISTIQUE
    s19 = s_add(19, "Supply & Stocks",
                f"Couverture cageots à {stk['couv_cageots_j']:.1f} j • Taux de rupture moyen maîtrisé à {stk['taux_rupture_moy_pct']:.2f}%",
                f"Stocks usines APY ({fmt_num(stk['stock_apy'])} HL) & DIE ({fmt_num(stk['stock_die'])} HL)", "Supply/DC")
    img_st_m = chart_stock_cageots(stk["trend_df"], "mens_cag.png")
    add_chart_image(s19, img_st_m, 0.45, 1.40, 6.4, 4.9)
    al_rows = [
        [r["nom_agence"], r["sku_nom"], f"{r['couverture_jours']:.1f} j", f"{r['rupture_pv_hl']:.0f} HL", r["statut_agence"]]
        for _, r in stk["alertes_df"].head(10).iterrows()
    ]
    add_styled_table(
        s19, ["Agence", "SKU", "Couv.", "Rupt. PV", "Statut"], al_rows,
        left=7.05, top=1.40, width=5.83, row_height=0.42,
        col_widths=[1.65, 1.55, 0.8, 0.9, 0.93], right_align_cols={2, 3}, cond_cols={4: "statut"}, font_size=8.6
    )

    # 20. CRÉDIT CLIENTS - HISTORIQUE N / N-1 / N-2
    s20 = s_add(20, "Crédit Clients (3 Ans)",
                "Amélioration structurelle de la durée moyenne de paiement sur 3 exercices",
                f"Comparatif {kpi.mois_nom} {kpi.annee-2} / {kpi.annee-1} / {kpi.annee}", "Supply/DC")
    cr_rows = [
        [str(int(r["annee"])), f"{r['encours_credit_ar']/1e9:.2f} Mds", str(int(r["nb_clients_credit"])),
         f"{r['duree_moy_paiement_j']:.1f} j", f"{r['poids_ca_pct']:.1f}%", fmt_num(r["hecto_a_credit"]), f"{r['poids_hecto_pct']:.1f}%"]
        for _, r in cred["comparatif_3ans"].iterrows()
    ]
    add_styled_table(
        s20, ["Exercice", "Encours (Ar)", "Clients Créd.", "Durée Moy.", "Poids CA", "HL à Crédit", "Poids HL"], cr_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.44,
        col_widths=[1.4, 2.0, 1.7, 1.7, 1.7, 2.0, 1.93], right_align_cols={1, 2, 3, 4, 5, 6}, font_size=9.5
    )
    img_cr_m = chart_credit_evolution(cred["trend_annee"], "mens_cred.png")
    add_chart_image(s20, img_cr_m, 0.45, 3.25, 12.43, 3.65)

    # 21. DÉCONSIGNATION - BILAN MENSUEL, YTD & 12M GLISSANTS
    s21 = s_add(21, "Déconsignation Emballages",
                "Suivi de la déconsignation 12 mois glissants vs cible 95% et plans 1=1",
                "Tendance annuelle et focus agences sous objectif", "Supply/DC")
    img_dc_m = chart_deconsignation_12m(dc["trend_12m"], "mens_dc12m.png")
    add_chart_image(s21, img_dc_m, 0.45, 1.40, 6.4, 4.9)
    dc_ag_r = [
        [r["nom_agence"], f"{r['taux_dc_pct']:.1f}%", str(int(r["nb_ds_impactants"])), r["action_1_egal_1"]]
        for _, r in dc["agences_1_egal_1"].head(9).iterrows()
    ]
    add_styled_table(
        s21, ["Agence", "DC 12M", "DS Imp.", "Action 1=1"], dc_ag_r,
        left=7.05, top=1.40, width=5.83, row_height=0.46,
        col_widths=[1.7, 0.85, 0.75, 2.53], right_align_cols={1, 2}, cond_cols={1: "dc"}, font_size=8.4
    )

    # 22. TRADE MARKETING - ANIMATIONS TERRAIN
    s22 = s_add(22, "Trade Marketing — Animations",
                "Bilan des animations terrain : surperformance sur G1, S1 GMS et D30 Resto Premium",
                f"Opérations promotionnelles et ROI volume sur {kpi.mois_nom} {kpi.annee}", "Trade & M+1")
    tr_m = kpi.fact_trade[kpi.fact_trade["num_mois"] == kpi.num_mois]
    tr_r = [
        [r["circuit"], r["operation"], str(r["nb_anim"]), f"{r['ventes_hl']:.0f}", f"{r['objectif_hl']:.0f}",
         f"{(r['ventes_hl']/r['objectif_hl']-1)*100:+.1f}%", r["commentaire"]]
        for _, r in tr_m.iterrows()
    ]
    add_styled_table(
        s22, ["Circuit", "Opération", "Anim.", "Ventes HL", "Obj. HL", "Écart", "Commentaire"], tr_r,
        left=0.45, top=1.45, width=12.43, row_height=0.62,
        col_widths=[1.8, 2.7, 0.8, 1.1, 1.1, 1.1, 3.83], right_align_cols={2, 3, 4, 5}, cond_cols={5: "pct"}, font_size=9.0
    )

    # 23. PEINTURES MURALES
    s23 = s_add(23, "Visibilité — Peintures Murales",
                "Déploiement de la visibilité points de vente par agence",
                f"PDV réalisés, surfaces peintes (m²) et pipeline travaux/BC — {kpi.mois_nom} {kpi.annee}", "Trade & M+1")
    pm_m = kpi.fact_peintures[kpi.fact_peintures["num_mois"] == kpi.num_mois].merge(
        kpi.dim_geo[["code_agence", "nom_agence", "drv_region"]], on="code_agence", how="left"
    ).sort_values("pdv_realises", ascending=False)
    pm_rows = [
        [r["nom_agence"], r["drv_region"], str(r["pdv_realises"]), f"{r['m2_realises']:.1f} m²",
         str(r["pdv_travaux_en_cours"]), str(r["pdv_bc_en_cours"])]
        for _, r in pm_m.head(13).iterrows()
    ]
    add_styled_table(
        s23, ["Agence", "DRV", "PDV Réalisés", "Surface (m²)", "Travaux En Cours", "BC En Cours"], pm_rows,
        left=0.45, top=1.35, width=12.43, row_height=0.39,
        col_widths=[3.0, 1.6, 1.8, 2.0, 2.0, 2.03], right_align_cols={2, 3, 4, 5}, font_size=9.0
    )

    # 24. PARC FROID (RAF)
    s24 = s_add(24, "Parc Froid (RAF)",
                "Pilotage du Parc Froid : placements, moteurs, remise en état et rhabillage",
                "Avancement mensuel et échéances de déploiement", "Trade & M+1")
    raf_rows = [
        [r["categorie"], fmt_num(r["realise"]), r["prochaines_etapes"], r["echeance"]]
        for _, r in kpi.fact_raf.iterrows()
    ]
    add_styled_table(
        s24, ["Catégorie RAF", "Réalisé", "Prochaines Étapes", "Échéance"], raf_rows,
        left=0.45, top=1.45, width=12.43, row_height=0.65,
        col_widths=[2.6, 1.5, 6.33, 2.0], right_align_cols={1}, font_size=9.8
    )

    # 25. LANCEMENTS PRODUITS & INNOVATIONS
    s25 = s_add(25, "Lancements & Innovations",
                "Dynamique des SKUs en lancement : FOSA 50cl CAN, XXL 35cl PET, Booster Cider, Caprice",
                "Contribution Mois & Cumul YTD des innovations produits", "Trade & M+1")
    lanc_rows = [
        [r["sku_nom"], fmt_num(r["hl_mois"]), fmt_num(r["hl_ytd"]), fmt_num(r["hl_ytd_a1"]), fmt_pct(r["vs_a1_ytd_pct"])]
        for _, r in df_lanc.iterrows()
    ]
    add_styled_table(
        s25, ["SKU Lancement", "Mois (HL)", "YTD N (HL)", "YTD A-1 (HL)", "Évol. YTD"], lanc_rows,
        left=0.45, top=1.45, width=12.43, row_height=0.62,
        col_widths=[3.4, 2.2, 2.3, 2.3, 2.23], right_align_cols={1, 2, 3, 4}, cond_cols={4: "pct"}, font_size=10.0
    )

    # 26. SYNTHÈSE RISQUES & OPPORTUNITÉS
    s26 = s_add(26, "Risques & Opportunités",
                "Matrice des leviers de croissance et points de vigilance opérationnels",
                "Arbitrages pour le dernier mois de l'exercice", "Trade & M+1")
    add_callout_box(
        s26, "Opportunités Majeures",
        [
            "Haute saison Décembre (+20% à +35% vs moyenne mensuelle) : capter la demande festive.",
            "Montée en puissance e-Leader et DN des nouveaux formats CAN/PET.",
            "Valorisation du mix via 1-BIERES Spéciales (FOSA) et 3-ENERGY (XXL).",
        ],
        left=0.45, top=1.45, width=6.05, height=4.8, accent_key="KPI_GREEN"
    )
    add_callout_box(
        s26, "Risques & Points de Vigilance",
        [
            f"Ruptures localisées sur le Sud ({stk['nb_lignes_rupture']} lignes en alerte) : sécuriser le transport.",
            "Tension sur le parc cageots en période de pic : discipline stricte sur les retours 1=1.",
            "Maîtrise de l'encours crédit DS pendant les fêtes de fin d'année.",
        ],
        left=6.83, top=1.45, width=6.05, height=4.8, accent_key="STAR_RED"
    )

    # 27. PERSPECTIVES M+1 (DÉCEMBRE 2026)
    s27 = s_add(27, "Perspectives M+1",
               f"Cap sur {MOIS_FR[12 if kpi.num_mois==11 else kpi.num_mois+1]} : Objectif S&OP et préparation haute saison",
               "Trajectoire prévisionnelle S&OP sur les 12 prochains mois", "Trade & M+1")
    img_sop_m = chart_sop_12m(df_sop, "mens_sop12.png")
    add_chart_image(s27, img_sop_m, 0.45, 1.40, 12.43, 5.0)

    # 28. PLAN D'ACTION & CLÔTURE
    s28 = s_add(28, "Plan d'Action & Clôture",
               "Feuille de route DCM M+1 — Alignement Commerce, Supply Chain & Trade Marketing",
               "Priorités d'exécution immédiates pour l'ensemble des DRV", "Trade & M+1")
    add_callout_box(
        s28, "Priorités Clés M+1",
        [
            "1. Réapprovisionnement prioritaire Sud/Est avant le 10 du mois.",
            "2. Activation commerciale maximale sur G1, S1 GMS et D30 CHR.",
            "3. Objectif Déconsignation 12M >= 95.0% sur toutes les DRV.",
            "4. Finalisation des placements RAF et peintures murales planifiés.",
        ],
        left=0.45, top=1.50, width=12.43, height=4.8, accent_key="STAR_DARK"
    )

    out_path = out_dir / f"Reporting_Mensuel_{kpi.mois_nom}_{kpi.annee}.pptx"
    prs.save(out_path)
    print(f"[OK] Reporting Mensuel généré : {out_path}")
    return out_path

# ==============================================================================
# SECTION : streamlit_app.py
# ==============================================================================

import datetime as dt
import sys
from pathlib import Path
import streamlit as st

# Assure la résolution des imports locaux (racine du dépôt ou sous-dossier star_dcm_reporting/)
_APP_DIR = Path(__file__).resolve().parent
for _candidate in (_APP_DIR, _APP_DIR / "star_dcm_reporting"):
    if (_candidate / "config.py").exists() and str(_candidate) not in sys.path:
        sys.path.insert(0, str(_candidate))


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
        value=dt.date(2026, 11, 30),
        min_value=dt.date(2024, 1, 1),
        max_value=dt.date(2026, 11, 30),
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
