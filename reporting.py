# -*- coding: utf-8 -*-
"""
STAR Madagascar — Outil Complet & Autonome de Reporting DCM (CODIR · COCOR · Mensuel)
Fichier unique tout-en-un pour GitHub & Streamlit Community Cloud.
Lancement : streamlit run app.py
"""
import os
import re
import sys
import io
import base64
import sqlite3
from datetime import datetime, timedelta
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor


# ============================================================================
# SECTION : config.py
# ============================================================================
# Configuration centrale de l'outil de reporting DCM STAR Madagascar.
# Contient la charte graphique, les référentiels métiers et les seuils KPI.

# --- Chemins ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
CHARTS_DIR = os.path.join(BASE_DIR, "charts")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
ASSETS_DIR = os.path.join(BASE_DIR, "assets")

def resolve_star_logo():
    for cand in [
        os.path.join(BASE_DIR, "STAR.png"),
        os.path.join(BASE_DIR, "star.png"),
        os.path.join(ASSETS_DIR, "STAR.png"),
        os.path.join(ASSETS_DIR, "logo_star_small.png"),
    ]:
        if os.path.exists(cand):
            return cand
    return None

LOGO_COVER_PATH = os.path.join(ASSETS_DIR, "logo_star_cover.png")
LOGO_SMALL_PATH = resolve_star_logo() or os.path.join(ASSETS_DIR, "logo_star_small.png")
UPLOADED_MEDIA_DIR = os.path.join(BASE_DIR, "uploaded_media")

# --- Dimensions Slide 16:9 Widescreen ---
SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5

# --- Charte Graphique STAR Madagascar ---
STAR_RED = RGBColor(0xE3, 0x06, 0x13)        # #E30613 Rouge STAR principal
STAR_DARK_RED = RGBColor(0xB8, 0x00, 0x0C)   # #B8000C Rouge foncé
STAR_GREEN = RGBColor(0x00, 0x84, 0x3D)      # #00843D Vert STAR
KPI_GREEN_BG = RGBColor(0x00, 0xE6, 0x00)    # #00E600 Vert vif KPI tableau
KPI_GREEN_SOFT = RGBColor(0xDC, 0xFC, 0xE7)  # #DCFCE7 Vert pastel lisible
KPI_RED_BG = RGBColor(0xFF, 0x00, 0x00)      # #FF0000 Rouge vif KPI tableau
KPI_RED_SOFT = RGBColor(0xFE, 0xE2, 0xE2)    # #FEE2E2 Rouge pastel lisible
STAR_YELLOW = RGBColor(0xFF, 0xEB, 0x3B)     # #FFEB3B Jaune alerte/focus
STAR_BLUE = RGBColor(0x1E, 0x40, 0xAF)       # #1E40AF Bleu graphique
STAR_LIGHT_BLUE = RGBColor(0x93, 0xC5, 0xFD) # #93C5FD Bleu clair encart D/C
DARK_TEXT = RGBColor(0x1E, 0x29, 0x3B)       # #1E293B Texte principal
MUTED_TEXT = RGBColor(0x64, 0x74, 0x8B)      # #64748B Texte secondaire
LIGHT_BG = RGBColor(0xF8, 0xFA, 0xFC)        # #F8FAFC Fond carte
BORDER_GRAY = RGBColor(0xCB, 0xD5, 0xE1)     # #CBD5E1 Bordure tableau
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x0F, 0x17, 0x2A)
NAVY_HEADER = RGBColor(0x33, 0x41, 0x55)

HEX_RED = "#E30613"
HEX_GREEN = "#00843D"
HEX_BLUE = "#1D4ED8"
HEX_ORANGE = "#EA580C"
HEX_PURPLE = "#7C3AED"
HEX_SLATE = "#475569"

# --- Référentiel Géographique (Agences & DRV) ---
AGENCES = [
    ("01-TNJ", "Agence Tanjombato", "Est", "Fidy"),
    ("09-TMV", "Agence Tamatave", "Est", "Fidy"),
    ("11-AND", "Agence Andranomahery", "Centre", "Robert"),
    ("12-ABE", "Agence Antsirabe", "Centre", "Robert"),
    ("18-ABJ", "Agence Ambanja", "Nord", "Alan"),
    ("03-DIE", "Agence - Usine Diego", "Nord", "Alan"),
    ("19-SBV", "Agence Sambava", "Nord", "Alan"),
    ("07-MJG", "Agence Majunga", "Nord", "Alan"),
    ("21-NSB", "Agence Nosy-Be", "Nord", "Alan"),
    ("05-FNR", "Agence Fianarantsoa", "Sud", "Tolotra"),
    ("06-IHS", "Agence Ihosy", "Sud", "Tolotra"),
    ("04-TUL", "Agence Tulear", "Sud", "Tolotra"),
    ("24-FTD", "Agence Fort-Dauphin", "Sud", "Tolotra"),
    ("23-MDV", "Agence Morondava", "Sud", "Tolotra"),
    ("08-MNK", "Agence Manakara", "Sud", "Tolotra"),
    ("00-Siege", "Siege", "Siege", "Siege"),
    ("00-Export", "Export", "Export", "Export"),
]

# Poids relatif par agence (somme = 1.0)
AGENCE_WEIGHTS = {
    "01-TNJ": 0.185,
    "11-AND": 0.184,
    "09-TMV": 0.120,
    "07-MJG": 0.082,
    "12-ABE": 0.056,
    "18-ABJ": 0.052,
    "03-DIE": 0.051,
    "04-TUL": 0.042,
    "08-MNK": 0.039,
    "19-SBV": 0.037,
    "21-NSB": 0.033,
    "05-FNR": 0.031,
    "24-FTD": 0.028,
    "06-IHS": 0.023,
    "23-MDV": 0.022,
    "00-Export": 0.008,
    "00-Siege": 0.007,
}

# --- Référentiel Produits ---
SEGMENTS = ["1-BIERES", "2-BG", "3-ENERGY", "4-EAUX", "5-ALCOMIX", "7-VIN"]

PRODUITS = [
    # (sku_id, sku_nom, marque, segment, sous_segment, format, type_emballage, facteur_hl_col, est_lancement, poids_seg)
    ("THB65", "THB 65cl VER", "4-THB", "1-BIERES", "Bières", "VER", "65 Verte", 0.078, False, 0.76),
    ("GOLD33", "Gold 33cl VER", "5-Gold", "1-BIERES", "Bières", "VER", "Verte 33", 0.0792, False, 0.11),
    ("QUEENS33", "Queen's 33cl CAN", "1-Queen's", "1-BIERES", "Bières", "CAN", "Perdu", 0.0792, False, 0.09),
    ("BEAUF50", "Beaufort 50cl VER", "6-Beaufort", "1-BIERES", "Bières", "VER", "Brune 50", 0.060, False, 0.025),
    ("FRESH33", "Fresh 33cl VER", "3-Fresh", "1-BIERES", "Bières", "VER", "Verte 33", 0.0792, False, 0.015),
    ("CAPR100", "Caprice 100cl PET", "1-Caprice", "2-BG", "Boissons Gazeuses", "PET", "Perdu", 0.090, False, 0.76),
    ("WOCO33C", "Woco 33cl CAN", "5-World Cola", "2-BG", "Boissons Gazeuses", "CAN", "Perdu", 0.0792, True, 0.21),
    ("TONIC33", "Tonic 33cl VER", "2-Tonic", "2-BG", "Boissons Gazeuses", "VER", "Verte 33", 0.0792, False, 0.03),
    ("XXL30V", "XXL 30cl VER", "1-XXL", "3-ENERGY", "Energy", "VER", "Verte 33", 0.072, False, 0.42),
    ("XXL33C", "XXL 33cl CAN", "1-XXL", "3-ENERGY", "Energy", "CAN", "Perdu", 0.0792, True, 0.25),
    ("XXL35P", "XXL 35cl PET", "1-XXL", "3-ENERGY", "Energy", "PET", "Perdu", 0.084, False, 0.21),
    ("FOSA50C", "FOSA 50cl CAN", "2-FOSA", "3-ENERGY", "Energy", "CAN", "Perdu", 0.120, True, 0.12),
    ("CRIST150", "Cristalline 150cl PET", "1-Cristalline", "4-EAUX", "Eaux Plates", "PET", "Perdu", 0.090, False, 0.66),
    ("EAUV150", "Eau Vive 150cl PET", "2-Eau vive", "4-EAUX", "Eaux Plates", "PET", "Perdu", 0.090, False, 0.325),
    ("CRISTAL100", "Cristal 100cl PET", "3-Cristal", "4-EAUX", "Eaux Gazeuses", "PET", "Perdu", 0.090, False, 0.015),
    ("BOOST33", "Booster 33cl CAN", "1-Booster", "5-ALCOMIX", "Alcomix", "CAN", "Perdu", 0.0792, False, 0.90),
    ("BBA35", "BBA 35cl CAN", "2-Alcomix Divers", "5-ALCOMIX", "Alcomix", "CAN", "Perdu", 0.084, True, 0.10),
    ("VIN75", "Vin 75cl VER", "7-VIN", "7-VIN", "Vins", "VER", "Perdu", 0.090, False, 1.00),
]

SEGMENT_WEIGHTS = {
    "1-BIERES": 0.506,
    "2-BG": 0.271,
    "4-EAUX": 0.205,
    "3-ENERGY": 0.011,
    "5-ALCOMIX": 0.0068,
    "7-VIN": 0.0002,
}

DEFAULT_COCOR_OBJ_ANNUEL = 4300000
DEFAULT_COCOR_OBJ_DEC = 450000
DEFAULT_COCOR_JOURS_DEC = 28
DEFAULT_MIX_OBJ_R2 = {
    "1-BIERES": 50.56,
    "2-BG": 28.19,
    "3-ENERGY": 0.99,
    "4-EAUX": 19.31,
    "5-ALCOMIX": 0.95,
    "7-VIN": 0.00,
}
DEC_PV_SEM_FORECAST = {
    "1-BIERES": 225852.0,
    "2-BG": 128162.0,
    "3-ENERGY": 6281.0,
    "4-EAUX": 87942.0,
    "5-ALCOMIX": 2103.0,
    "7-VIN": 0.0,
}

# Onglets de navigation du Reporting Mensuel
MENSUEL_TABS = [
    "OVERVIEW",
    "RESULTATS",
    "ACTIVITES COMMERCIALES",
    "ANALYSE CONCURRENTIELLE",
    "DEFIS ET OPPORTUNITES",
    "PERSPECTIVES",
]

# ============================================================================
# SECTION : data_generator.py
# ============================================================================
# Générateur de jeu de données synthétique cohérent pour le reporting DCM STAR Madagascar.
# Produit les 5 tables de dimensions et 8 tables de faits en CSV + SQLite (seed=42).


def ensure_dirs():
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(CHARTS_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)


def build_dim_temps():
    dates = pd.date_range("2024-01-01", "2026-12-31", freq="D")
    feries = {"2024-01-01", "2024-03-29", "2024-05-01", "2024-06-26", "2024-12-25",
              "2025-01-01", "2025-03-29", "2025-05-01", "2025-06-26", "2025-12-25",
              "2026-01-01", "2026-03-29", "2026-05-01", "2026-06-26", "2026-12-25"}
    mois_fr = {1: "Janvier", 2: "Février", 3: "Mars", 4: "Avril", 5: "Mai", 6: "Juin",
               7: "Juillet", 8: "Août", 9: "Septembre", 10: "Octobre", 11: "Novembre", 12: "Décembre"}
    jours_fr = {0: "Lundi", 1: "Mardi", 2: "Mercredi", 3: "Jeudi", 4: "Vendredi", 5: "Samedi", 6: "Dimanche"}
    df = pd.DataFrame({
        "date": dates.strftime("%Y-%m-%d"),
        "annee": dates.year,
        "num_mois": dates.month,
        "mois": [mois_fr[m] for m in dates.month],
        "semaine_iso": [f"{d.isocalendar().year}-S{d.isocalendar().week:02d}" for d in dates],
        "jour_semaine": [jours_fr[d.weekday()] for d in dates],
        "est_samedi": (dates.weekday == 5).astype(int),
        "est_dimanche": (dates.weekday == 6).astype(int),
        "est_ferie": [1 if d.strftime("%Y-%m-%d") in feries else 0 for d in dates],
    })
    # Règle STAR : Samedis travaillés, dimanches et fériés non travaillés
    df["est_jour_ouvre"] = ((df["est_dimanche"] == 0) & (df["est_ferie"] == 0)).astype(int)
    return df


def build_dim_geographie():
    rows = []
    for code, nom, drv, resp in AGENCES:
        rows.append({
            "code_agence": code,
            "nom_agence": nom,
            "drv_region": drv,
            "responsable_drv": resp,
            "poids_agence": AGENCE_WEIGHTS[code],
        })
    return pd.DataFrame(rows)


def build_dim_produit():
    cols = ["sku_id", "sku_nom", "marque", "segment", "sous_segment",
            "format", "type_emballage", "facteur_hl_par_col", "est_lancement", "poids_segment"]
    df = pd.DataFrame(PRODUITS, columns=cols)
    df["est_lancement"] = df["est_lancement"].astype(int)
    return df


def build_dim_canal_client():
    clients = [
        ("CL_TRAD_DS", "Distributeurs STAR (G1)", "Traditionnel", "G1 Distributeur STAR", "DS", "01-TNJ"),
        ("CL_GMS_SCORE", "GMS Jumbo Score / Carrefour", "Modern Trade", "S1 GMS", "GMS", "11-AND"),
        ("CL_GMS_SUPERU", "GMS Super U", "Modern Trade", "S1 GMS", "GMS", "11-AND"),
        ("CL_GMS_LP", "GMS Leader Price", "Modern Trade", "S1 GMS", "GMS", "01-TNJ"),
        ("CL_GMS_KIBO", "KIBO", "Modern Trade", "S1 GMS", "GMS", "11-AND"),
        ("CL_GMS_LIANTSOA", "GMS Shop Liantsoa", "Modern Trade", "S1 GMS", "GMS", "01-TNJ"),
        ("CL_GMS_MAKI", "GMS Super Maki", "Modern Trade", "S1 GMS", "GMS", "01-TNJ"),
        ("CL_SS_JOVENA", "Station Jovena", "Modern Trade", "D60 Station Service", "SS", "11-AND"),
        ("CL_SS_GALANA", "Station Galana", "Modern Trade", "D60 Station Service", "SS", "09-TMV"),
        ("CL_SS_SHELL", "Station Shell", "Modern Trade", "D60 Station Service", "SS", "11-AND"),
        ("CL_SS_TOTAL", "Station Total", "Modern Trade", "D60 Station Service", "SS", "11-AND"),
        ("CL_CHR_SOREDIM", "SOREDIM", "Modern Trade", "D32 CHR Distributeur", "CHR", "11-AND"),
        ("CL_CHR_DOOKANY", "DOOKANY", "Modern Trade", "D32 CHR Distributeur", "CHR", "11-AND"),
        ("CL_CHR_GRAPA", "GRAPA", "Modern Trade", "D32 CHR Distributeur", "CHR", "21-NSB"),
        ("CL_EXP_CASTEL", "CASTEL LA REUNION", "Export", "Export", "DS", "00-Export"),
        ("CL_EXP_COMORES", "MAHORAISE / COMORES", "Export", "Export", "DS", "00-Export"),
        ("CL_ALT_NEWREST", "NEWREST / MADAGASCAR AIRLINES", "Alternatif", "C3 Collectivité", "Collectivité", "11-AND"),
        ("CL_ALT_SELECTIF", "Circuit Sélectif (Blueberry / Pharmacies)", "Alternatif", "D13 Circuit Sélectif", "Kiosque", "11-AND"),
    ]
    return pd.DataFrame(clients, columns=["client_id", "nom_client_enseigne", "canal_macro", "circuit", "typologie_pdv", "code_agence"])


def build_dim_force_vente():
    fv = [
        ("PATR0527", "RAFIDIARISON Patrick Novi", "MV", 1, "01-TNJ"),
        ("HERI3146", "ANDRIANASOLO Herihanja", "MV", 1, "11-AND"),
        ("HAJA0347", "RAKOTOMALALA Hajanantenaina", "MV", 1, "12-ABE"),
        ("JUST3340", "RAVELOARISON Justin Jean", "MV", 0, "03-DIE"),
        ("ANDR0317", "ANDRY Herinaivo Emmanuel", "MV", 0, "06-IHS"),
        ("FRAN0398", "RAKOTOTIANARISON Franco", "MV", 0, "09-TMV"),
        ("MANI1992", "RABENASOLO Manitra Tsinjo", "MV", 0, "08-MNK"),
        ("MOSA0013", "MOSA Robert Mamy", "MV", 0, "03-DIE"),
        ("CS_000203", "ANDRIANTSITOHA Maminirina", "CS", 0, "01-TNJ"),
        ("CS_001554", "ANDRIAMBOLATSITOHAINA F.", "CS", 0, "11-AND"),
        ("CS_001644", "RANDRIAMAHANDRISON Mamy", "CS", 0, "09-TMV"),
        ("CS_001716", "RAKOTOARIMANANA Andry T.", "CS", 0, "12-ABE"),
        ("CS_001865", "RADANIELSON Ricky", "CS", 0, "07-MJG"),
        ("CS_001900", "RAKOTOARIMANANA Sandra", "CS", 0, "19-SBV"),
    ]
    return pd.DataFrame(fv, columns=["matricule", "nom_complet", "role", "est_jpm", "code_agence"])


def build_fact_ventes_et_objectifs(dim_temps, dim_geo, dim_prod, dim_client, dim_fv):
    rng = np.random.default_rng(42)
    # Saisonnalité mensuelle Madagascar (pic Nov-Déc, creux Juin-Juil-Août)
    seasonality = {
        1: 0.074, 2: 0.062, 3: 0.078, 4: 0.081, 5: 0.079, 6: 0.072,
        7: 0.070, 8: 0.076, 9: 0.084, 10: 0.098, 11: 0.107, 12: 0.119
    }
    annual_targets = {2024: 4050000, 2025: 3780000, 2026: 4300000}

    # Calcul des objectifs S&OP par année, mois, agence, segment
    obj_rows = []
    for annee in [2024, 2025, 2026, 2027]:
        base_yr = annual_targets.get(annee, 4560000)
        for m in range(1, 13):
            vol_m = base_yr * seasonality[m]
            for ag, w_ag in AGENCE_WEIGHTS.items():
                for seg, w_seg in SEGMENT_WEIGHTS.items():
                    bu_r0 = round(vol_m * w_ag * w_seg, 2)
                    r2 = round(bu_r0 * rng.uniform(0.97, 1.04), 2)
                    sop = round(r2 * rng.uniform(0.99, 1.05), 2)
                    obj_rows.append({
                        "annee": annee, "num_mois": m, "code_agence": ag, "segment": seg,
                        "budget_r0_hl": bu_r0, "objectif_r2_hl": r2, "demand_plan_sop_hl": sop,
                        "prix_moyen_cible_ar_hl": 395000 if seg == "1-BIERES" else 340000
                    })
    fact_obj = pd.DataFrame(obj_rows)

    # Ventes journalières agrégées (date x agence x sku) pour performance et précision
    # On associe chaque ligne à un client représentatif et un MV pour permettre le drill-down canal & MV
    temps_ouvres = dim_temps[dim_temps["est_jour_ouvre"] == 1].copy()
    ag_list = [a[0] for a in AGENCES]
    ag_w = np.array([AGENCE_WEIGHTS[a] for a in ag_list])

    sku_ids = dim_prod["sku_id"].tolist()
    sku_weights = []
    for _, r in dim_prod.iterrows():
        sku_weights.append(SEGMENT_WEIGHTS[r["segment"]] * r["poids_segment"])
    sku_weights = np.array(sku_weights)
    sku_weights /= sku_weights.sum()

    # Pré-calcul de la matrice agence x sku (vectorisé globalement pour démarrage rapide)
    ag_arr = np.array(ag_list)
    sku_arr = np.array(sku_ids)
    facteurs_all = dim_prod["facteur_hl_par_col"].values
    client_arr = np.array(dim_client["client_id"].tolist())
    # 94.8% Traditionnel (DS), 5.2% Modern Trade / autres
    client_probs = np.array([0.948] + [0.052 / (len(client_arr) - 1)] * (len(client_arr) - 1))
    mv_arr = np.array(dim_fv[dim_fv["role"] == "MV"]["matricule"].tolist())

    # Volume journalier par année/mois
    jours_par_mois = temps_ouvres.groupby(["annee", "num_mois"])["date"].count().to_dict()

    dates_chunks, ag_chunks, sku_chunks, vols_chunks = [], [], [], []
    n_ag, n_sku = len(ag_w), len(sku_weights)
    for yr, mo, dt in zip(temps_ouvres["annee"].values, temps_ouvres["num_mois"].values, temps_ouvres["date"].values):
        nb_j = jours_par_mois[(int(yr), int(mo))]
        target_m = annual_targets[int(yr)] * seasonality[int(mo)]
        perf_factor = 1.03 if (yr == 2026 and mo in (7, 11)) else (0.98 if yr == 2026 else 1.0)
        vol_jour = (target_m / nb_j) * perf_factor * rng.uniform(0.86, 1.16)

        w_ag_j = ag_w * rng.uniform(0.92, 1.08, size=n_ag)
        w_ag_j /= w_ag_j.sum()
        w_sku_j = sku_weights * rng.uniform(0.90, 1.10, size=n_sku)
        w_sku_j /= w_sku_j.sum()

        mat = vol_jour * np.outer(w_ag_j, w_sku_j)
        ag_idx, sku_idx = np.nonzero(mat > 0.01)
        vols = np.round(mat[ag_idx, sku_idx], 3)
        dates_chunks.append(np.full(len(vols), dt, dtype=object))
        ag_chunks.append(ag_idx)
        sku_chunks.append(sku_idx)
        vols_chunks.append(vols)

    all_dates = np.concatenate(dates_chunks)
    all_ag_idx = np.concatenate(ag_chunks)
    all_sku_idx = np.concatenate(sku_chunks)
    all_vols = np.concatenate(vols_chunks)
    total_n = len(all_vols)

    c_chosen = rng.choice(client_arr, size=total_n, p=client_probs)
    mv_chosen = rng.choice(mv_arr, size=total_n)
    cols_vol = np.round(all_vols / facteurs_all[all_sku_idx], 1)
    ca = np.round(all_vols * rng.uniform(375000, 415000, size=total_n), 0)

    fact_ventes = pd.DataFrame({
        "date": all_dates,
        "code_agence": ag_arr[all_ag_idx],
        "sku_id": sku_arr[all_sku_idx],
        "client_id": c_chosen,
        "matricule_fv": mv_chosen,
        "volume_hl": all_vols,
        "volume_cols": cols_vol,
        "ca_ar": ca,
        "nb_commandes": rng.integers(1, 18, size=total_n),
        "nb_references_activees": rng.integers(8, 21, size=total_n),
        "type_vente": np.where(c_chosen == "CL_TRAD_DS", "Direct", "Indirect"),
    })
    return fact_ventes, fact_obj


def build_fact_historique_mensuel():
    rng = np.random.default_rng(42)
    annees = list(range(1993, 2027))
    # Courbe réaliste STAR Novembre 1993 -> 2026 (51 808 -> 461 149 hl)
    base_nov = [
        51808, 52400, 55159, 66581, 81977, 95445, 115200, 121160, 133392, 106948,
        129603, 109714, 123278, 136287, 158859, 141071, 173645, 203661, 244418, 216521,
        220100, 236958, 265761, 309371, 327727, 321500, 332514, 244335, 325483, 340153,
        401153, 461533, 380978, 461149
    ]
    rows = []
    for yr, val in zip(annees, base_nov):
        rows.append({"annee": yr, "num_mois": 11, "volume_total_hl": val})
        # On ajoute aussi Juillet et Décembre pour cohérence multi-mois
        rows.append({"annee": yr, "num_mois": 7, "volume_total_hl": int(val * rng.uniform(0.56, 0.62))})
        rows.append({"annee": yr, "num_mois": 12, "volume_total_hl": int(val * rng.uniform(1.05, 1.12))})
    return pd.DataFrame(rows)


def build_fact_deconsignation():
    rng = np.random.default_rng(42)
    rows = []
    dates_sit = ["2026-07-25", "2026-11-24", "2026-11-30", "2026-12-09"]
    emballages = ["Global", "Brune 50", "Verte 33", "65 Verte"]
    periodes = ["MOIS", "CUMUL_ANNEE", "12_MOIS_GLISSANT"]
    actions = {
        "Global": "Suivi hebdomadaire conformité retours vs facturation",
        "Brune 50": "Action 1=1 en national sur Brune 50",
        "Verte 33": "Action 1=1 sur AG01 et AG11 (Verte 33)",
        "65 Verte": "Action 1=1 sur TMV + rééchelonnement 5 DS (65 Verte)",
    }
    for dt in dates_sit:
        for emb in emballages:
            for per in periodes:
                for code, _, _, _ in AGENCES:
                    if code == "00-Export":
                        continue
                    base_tx = 98.5 if per == "12_MOIS_GLISSANT" else (99.0 if per == "CUMUL_ANNEE" else 104.0)
                    if emb == "65 Verte":
                        base_tx -= 7.0
                    elif emb == "Verte 33":
                        base_tx -= 4.0
                    elif emb == "Brune 50":
                        base_tx -= 2.5
                    if code == "00-Siege" and per != "MOIS":
                        tx = round(rng.uniform(8.5, 9.5), 1)
                    else:
                        tx = round(base_tx + rng.uniform(-12.0, 14.0), 1)
                    ecart_btls = int((tx - 100.0) * rng.integers(8000, 35000))
                    rows.append({
                        "date_situation": dt,
                        "code_agence": code,
                        "type_emballage": emb,
                        "periode_type": per,
                        "taux_dc_pct": tx,
                        "ecart_dc_btls": ecart_btls,
                        "ecart_dc_cols": int(ecart_btls / 24),
                        "nb_ds_impactants": int(rng.integers(0, 6)) if tx < 98 else 0,
                        "action_1_egal_1": actions[emb],
                    })
    return pd.DataFrame(rows)


def build_fact_stocks_ruptures():
    rng = np.random.default_rng(42)
    rows = []
    skus_focus = ["FOSA50C", "XXL33C", "XXL35P", "XXL30V", "THB65", "BBA35", "QUEENS33"]
    dates = pd.date_range("2026-11-01", "2026-12-10", freq="D").strftime("%Y-%m-%d").tolist() + ["2026-07-25"]
    for dt in dates:
        for code, _, _, _ in AGENCES[:15]:
            for sku in skus_focus:
                couv = round(rng.uniform(0.5, 22.0), 1)
                if couv < 2.0:
                    statut = "Rupture"
                    stock_ag = 0
                elif couv < 6.0:
                    statut = "Critique"
                    stock_ag = int(rng.integers(60, 750))
                else:
                    statut = "OK"
                    stock_ag = int(rng.integers(1200, 38000))
                rows.append({
                    "date": dt,
                    "code_agence": code,
                    "sku_id": sku,
                    "stock_restant_ag": stock_ag,
                    "en_cours": int(rng.choice([0, 2184, 4368, 6540], p=[0.6, 0.15, 0.15, 0.10])),
                    "couverture_jours": couv,
                    "prevision_arrivee_jours": int(rng.integers(2, 16)) if statut != "OK" else 0,
                    "statut_agence": statut,
                    "rupture_pv_hl": round(rng.uniform(15.0, 2200.0), 1) if statut == "Rupture" else 0.0,
                    "taux_rupture_hecto_pct": round(rng.uniform(3.0, 11.5), 1) if statut == "Rupture" else 0.0,
                    "stock_usine_apy": int(rng.integers(150, 440000)),
                    "stock_usine_die": int(rng.integers(30, 5000)),
                    "stock_cageots": int(rng.integers(750, 3200)),
                    "couverture_cageots_j": int(rng.integers(1, 6)),
                })
    return pd.DataFrame(rows)


def build_fact_credit_clients():
    data = [
        {"annee": 2026, "mois": 7, "encours_credit_ar": 11809909178, "nb_clients_credit": 246, "univers_clients": 587, "duree_moy_paiement_j": 6, "valeur_moy_credit_ar": 3442119, "poids_ca_pct": 13.0, "hecto_a_credit": 34388, "poids_hecto_pct": 14.0, "nb_ds_credit_ouvert": 186},
        {"annee": 2025, "mois": 7, "encours_credit_ar": 23911199491, "nb_clients_credit": 250, "univers_clients": 601, "duree_moy_paiement_j": 25, "valeur_moy_credit_ar": 5602437, "poids_ca_pct": 16.0, "hecto_a_credit": 46433, "poids_hecto_pct": 17.0, "nb_ds_credit_ouvert": 190},
        {"annee": 2024, "mois": 7, "encours_credit_ar": 74098101488, "nb_clients_credit": 432, "univers_clients": 635, "duree_moy_paiement_j": 32, "valeur_moy_credit_ar": 13135632, "poids_ca_pct": 26.0, "hecto_a_credit": 85495, "poids_hecto_pct": 27.0, "nb_ds_credit_ouvert": 210},
        {"annee": 2026, "mois": 11, "encours_credit_ar": 13450200000, "nb_clients_credit": 258, "univers_clients": 590, "duree_moy_paiement_j": 7, "valeur_moy_credit_ar": 3610000, "poids_ca_pct": 12.5, "hecto_a_credit": 38900, "poids_hecto_pct": 13.5, "nb_ds_credit_ouvert": 186},
        {"annee": 2025, "mois": 11, "encours_credit_ar": 22100500000, "nb_clients_credit": 260, "univers_clients": 600, "duree_moy_paiement_j": 22, "valeur_moy_credit_ar": 5100000, "poids_ca_pct": 15.5, "hecto_a_credit": 44200, "poids_hecto_pct": 16.5, "nb_ds_credit_ouvert": 188},
        {"annee": 2024, "mois": 11, "encours_credit_ar": 68500000000, "nb_clients_credit": 415, "univers_clients": 630, "duree_moy_paiement_j": 30, "valeur_moy_credit_ar": 12400000, "poids_ca_pct": 24.5, "hecto_a_credit": 81200, "poids_hecto_pct": 25.5, "nb_ds_credit_ouvert": 205},
    ]
    return pd.DataFrame(data)


def build_fact_dn_penetration():
    rng = np.random.default_rng(42)
    semaines = [f"2026-S{w:02d}" for w in range(36, 50)]
    skus = ["FOSA50C", "XXL33C", "XXL30V", "XXL35P", "WOCO33C", "BBA35"]
    typos = [("Epi-bar", 6259, 90.0), ("Epicerie", 10924, 90.0), ("PPN", 11127, 90.0),
             ("Gargotte", 1828, 90.0), ("DS", 324, 100.0), ("GMS", 110, 100.0)]
    rows = []
    for sku in skus:
        for typo, univ, cible in typos:
            cumul = 0
            for idx, sem in enumerate(semaines):
                # Progression sigmoïde réaliste de la DN sur 14 semaines
                step_gain = int(univ * rng.uniform(0.03, 0.11) * (1.0 - cumul / max(univ, 1)))
                cumul = min(univ, cumul + max(1, step_gain))
                if typo in ["DS", "GMS"]:
                    cumul = int(univ * rng.uniform(0.88, 1.0))
                actifs_sem = int(univ * rng.uniform(0.12, 0.28))
                vol_cols = int(actifs_sem * rng.uniform(5.0, 18.0))
                vol_hl = round(vol_cols * 0.08, 2)
                rows.append({
                    "semaine_iso": sem,
                    "sku_id": sku,
                    "typologie_pdv": typo,
                    "univers_total": univ,
                    "nb_clients_actifs_sem": actifs_sem,
                    "cumul_clients_distincts": cumul,
                    "dn_reelle_pct": round(100.0 * cumul / univ, 1),
                    "cible_dn_pct": cible,
                    "volume_cols": vol_cols,
                    "volume_hl": vol_hl,
                    "qa_na_cols": round(vol_cols / max(actifs_sem, 1), 2),
                    "qa_na_hecto": round(vol_hl / max(actifs_sem, 1), 2),
                    "taux_regularite_reachat_pct": round(rng.uniform(28.0, 74.0), 1),
                    "freq_achat_hebdo": round(rng.uniform(0.25, 1.90), 2),
                    "vol_moy_commande": round(rng.uniform(35.0, 360.0), 2),
                    "vol_hebdo_moy_client": round(rng.uniform(12.0, 420.0), 2),
                })
    return pd.DataFrame(rows)


def build_fact_activites_terrain():
    # 1. RTM & e-Leader
    eleader = pd.DataFrame([
        {"mois": f"2026-{m:02d}", "nb_ds_total": 323, "nb_ds_eleader_inscrits": 120 + m * 2,
         "nb_ds_eleader_actifs": v, "licences_deployees": 13 if m == 11 else 0}
        for m, v in enumerate([27, 48, 43, 60, 69, 67, 62, 75, 80, 87, 105, 110], start=1)
    ])
    # 2. Animations Trade
    anim = pd.DataFrame([
        {"mois": "2026-11", "circuit": "GMS", "operation": "Caprice Noël", "nb_anim": 12, "ventes_hl": 11849, "objectif_hl": 18144, "commentaire": "Lancement Caprice Noël, focus formats verre · Photobooth KIBO"},
        {"mois": "2026-11", "circuit": "SS", "operation": "Caprice Noël", "nb_anim": 8, "ventes_hl": 7602, "objectif_hl": 12096, "commentaire": "Focus formats verre · argument consommation sur place"},
        {"mois": "2026-11", "circuit": "CHR", "operation": "Beaufort, THB", "nb_anim": 6, "ventes_hl": 1129, "objectif_hl": 1293, "commentaire": "Ouverture OZONE VVIP Tamatave · animations extérieur AG01"},
        {"mois": "2026-07", "circuit": "GMS", "operation": "TF THB / Beaufort", "nb_anim": 18, "ventes_hl": 9420, "objectif_hl": 9800, "commentaire": "Campagne Foot ny Fiarahana & Beaufort Lager"},
    ])
    # 3. Peintures Murales
    peintures = pd.DataFrame([
        {"mois": "2026-11", "code_agence": "01-TNJ", "pdv_realises": 2, "m2_realises": 500, "pdv_travaux_en_cours": 18, "pdv_bc_en_cours": 45},
        {"mois": "2026-11", "code_agence": "09-TMV", "pdv_realises": 16, "m2_realises": 2530, "pdv_travaux_en_cours": 22, "pdv_bc_en_cours": 30},
        {"mois": "2026-11", "code_agence": "11-AND", "pdv_realises": 32, "m2_realises": 3116, "pdv_travaux_en_cours": 35, "pdv_bc_en_cours": 60},
        {"mois": "2026-11", "code_agence": "18-ABJ", "pdv_realises": 6, "m2_realises": 505, "pdv_travaux_en_cours": 14, "pdv_bc_en_cours": 42},
        {"mois": "2026-11", "code_agence": "19-SBV", "pdv_realises": 5, "m2_realises": 733, "pdv_travaux_en_cours": 12, "pdv_bc_en_cours": 25},
        {"mois": "2026-11", "code_agence": "21-NSB", "pdv_realises": 10, "m2_realises": 1075, "pdv_travaux_en_cours": 28, "pdv_bc_en_cours": 65},
    ])
    # 4. Parc Froid (RAF)
    raf = pd.DataFrame([
        {"mois": "2026-11", "categorie": "RAF placés", "realise": "2 RAF placés sur AG21", "prochaines_etapes": "14 RAF en bon état en attente de placement", "echeance": "Décembre"},
        {"mois": "2026-11", "categorie": "Nouveaux RAF", "realise": "109 RAF réceptionnés", "prochaines_etapes": "Placement prioritaire en GMS ; liste en cours", "echeance": "S49"},
        {"mois": "2026-11", "categorie": "Moteurs (200 reçus)", "realise": "10 remplacements sur Tanà", "prochaines_etapes": "60 remplacements à planifier", "echeance": "Déc. - Janv."},
        {"mois": "2026-11", "categorie": "Diagnostic et remise en état", "realise": "51 RAF rapatriés au magasin", "prochaines_etapes": "Diagnostic et remise en état des 51 RAF", "echeance": "Décembre"},
        {"mois": "2026-11", "categorie": "Rhabillage", "realise": "27 RAF rhabillés sur 56 prévus", "prochaines_etapes": "Rhabiller les 29 restants ; AO en cours", "echeance": "Décembre"},
    ])
    return eleader, anim, peintures, raf


def generate_all():
    ensure_dirs()
    print("Génération des tables de dimensions...")
    dim_temps = build_dim_temps()
    dim_geo = build_dim_geographie()
    dim_prod = build_dim_produit()
    dim_client = build_dim_canal_client()
    dim_fv = build_dim_force_vente()

    print("Génération des tables de faits (ventes journalières, S&OP, stocks, D/C, crédit, DN, terrain)...")
    fact_ventes, fact_obj = build_fact_ventes_et_objectifs(dim_temps, dim_geo, dim_prod, dim_client, dim_fv)
    fact_hist = build_fact_historique_mensuel()
    fact_dc = build_fact_deconsignation()
    fact_stocks = build_fact_stocks_ruptures()
    fact_credit = build_fact_credit_clients()
    fact_dn = build_fact_dn_penetration()
    fact_eleader, fact_anim, fact_peintures, fact_raf = build_fact_activites_terrain()

    tables = {
        "dim_temps": dim_temps,
        "dim_geographie": dim_geo,
        "dim_produit": dim_prod,
        "dim_canal_client": dim_client,
        "dim_force_vente": dim_fv,
        "fact_ventes_journalieres": fact_ventes,
        "fact_objectifs_sop": fact_obj,
        "fact_historique_mensuel": fact_hist,
        "fact_deconsignation": fact_dc,
        "fact_stocks_ruptures": fact_stocks,
        "fact_credit_clients": fact_credit,
        "fact_dn_penetration": fact_dn,
        "fact_activites_eleader": fact_eleader,
        "fact_activites_animations": fact_anim,
        "fact_activites_peintures": fact_peintures,
        "fact_activites_parc_froid": fact_raf,
    }

    db_path = os.path.join(DATA_DIR, "dcm_warehouse.db")
    conn = sqlite3.connect(db_path)
    for name, df in tables.items():
        csv_path = os.path.join(DATA_DIR, f"{name}.csv")
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        df.to_sql(name, conn, if_exists="replace", index=False)
        print(f"  [OK] {name}: {len(df):,} lignes")
    conn.close()
    print(f"Base SQLite et CSV générés avec succès dans {DATA_DIR}")



# ============================================================================
# SECTION : kpi_engine.py
# ============================================================================
# Moteur de calcul KPI (Data Science & Analytics) pour les 3 rapports DCM STAR.
# Calcule toutes les métriques à partir du Data Warehouse SQLite/CSV.


class KPIEngine:
    def __init__(self, ref_date="2026-11-30"):
        self.ref_date = pd.to_datetime(ref_date)
        self.yr = self.ref_date.year
        self.mo = self.ref_date.month
        self.ref_str = self.ref_date.strftime("%Y-%m-%d")
        self.conn = sqlite3.connect(os.path.join(DATA_DIR, "dcm_warehouse.db"))
        self._load_tables()

    def _load_tables(self):
        self.dim_temps = pd.read_sql("SELECT * FROM dim_temps", self.conn)
        self.dim_geo = pd.read_sql("SELECT * FROM dim_geographie", self.conn)
        self.dim_prod = pd.read_sql("SELECT * FROM dim_produit", self.conn)
        self.dim_client = pd.read_sql("SELECT * FROM dim_canal_client", self.conn)
        self.dim_fv = pd.read_sql("SELECT * FROM dim_force_vente", self.conn)
        self.ventes = pd.read_sql("SELECT * FROM fact_ventes_journalieres", self.conn)
        self.obj = pd.read_sql("SELECT * FROM fact_objectifs_sop", self.conn)
        self.hist = pd.read_sql("SELECT * FROM fact_historique_mensuel", self.conn)
        self.dc = pd.read_sql("SELECT * FROM fact_deconsignation", self.conn)
        self.stocks = pd.read_sql("SELECT * FROM fact_stocks_ruptures", self.conn)
        self.credit = pd.read_sql("SELECT * FROM fact_credit_clients", self.conn)
        self.dn = pd.read_sql("SELECT * FROM fact_dn_penetration", self.conn)
        self.eleader = pd.read_sql("SELECT * FROM fact_activites_eleader", self.conn)
        self.anim = pd.read_sql("SELECT * FROM fact_activites_animations", self.conn)
        self.peintures = pd.read_sql("SELECT * FROM fact_activites_peintures", self.conn)
        self.raf = pd.read_sql("SELECT * FROM fact_activites_parc_froid", self.conn)
        try:
            self.real_a_date = pd.read_sql("SELECT * FROM fact_real_a_date", self.conn)
        except Exception:
            self.real_a_date = pd.DataFrame(columns=["date", "segment", "volume_hl"])
        try:
            self.decons_daily = pd.read_sql("SELECT * FROM fact_deconsignation_daily", self.conn)
        except Exception:
            self.decons_daily = pd.DataFrame(columns=["date", "emballage", "agence", "cons_btl", "decons_btl"])
        self.conn.close()

        # Enrichissement ventes rapide par mapping dictionnaire (évite 4 merges lourds)
        v = self.ventes
        t_idx = self.dim_temps.drop_duplicates("date").set_index("date")
        for col in ("annee", "num_mois", "semaine_iso", "est_jour_ouvre"):
            v[col] = v["date"].map(t_idx[col].to_dict())
        p_idx = self.dim_prod.drop_duplicates("sku_id").set_index("sku_id")
        for col in ("sku_nom", "marque", "segment", "sous_segment", "format"):
            v[col] = v["sku_id"].map(p_idx[col].to_dict())
        g_idx = self.dim_geo.drop_duplicates("code_agence").set_index("code_agence")
        for col in ("nom_agence", "drv_region", "responsable_drv"):
            v[col] = v["code_agence"].map(g_idx[col].to_dict())
        c_idx = self.dim_client.drop_duplicates("client_id").set_index("client_id")
        for col in ("nom_client_enseigne", "canal_macro", "circuit", "typologie_pdv"):
            v[col] = v["client_id"].map(c_idx[col].to_dict())

    def _safe_pct(self, num, den):
        return np.where(den > 0, (num - den) / den, 0.0)

    def get_working_days_info(self, yr=None, mo=None, up_to_day=None):
        yr = yr or self.yr
        mo = mo or self.mo
        sub = self.dim_temps[(self.dim_temps["annee"] == yr) & (self.dim_temps["num_mois"] == mo)]
        total_ouvres = int(sub["est_jour_ouvre"].sum())
        if up_to_day is None:
            up_to_day = self.ref_str
        trav = int(sub[(sub["date"] <= up_to_day) & (sub["est_jour_ouvre"] == 1)]["est_jour_ouvre"].sum())
        trav = max(trav, 1)
        reste = max(total_ouvres - trav, 0)
        return trav, total_ouvres, reste

    # =========================================================================
    # 1. KPIs CODIR / REVUE HEBDO
    # =========================================================================
    def get_codir_kpis(self):
        trav, total_j, reste_j = self.get_working_days_info()
        extrap_coef = total_j / trav

        # Filtre mois courant jusqu'à ref_date vs A-1 même mois complet vs A-2
        v_m = self.ventes[(self.ventes["annee"] == self.yr) & (self.ventes["num_mois"] == self.mo) & (self.ventes["date"] <= self.ref_str)]
        v_a1 = self.ventes[(self.ventes["annee"] == self.yr - 1) & (self.ventes["num_mois"] == self.mo)]
        v_a2 = self.ventes[(self.ventes["annee"] == self.yr - 2) & (self.ventes["num_mois"] == self.mo)]
        o_m = self.obj[(self.obj["annee"] == self.yr) & (self.obj["num_mois"] == self.mo)]

        real_total = v_m["volume_hl"].sum()
        ca_total = v_m["ca_ar"].sum()
        prix_moy = ca_total / real_total if real_total > 0 else 395000
        a1_total = v_a1["volume_hl"].sum()
        a2_total = v_a2["volume_hl"].sum()
        bu_total = o_m["budget_r0_hl"].sum()

        extrap_total = real_total * extrap_coef
        pdr_jour = bu_total / total_j if total_j > 0 else 0
        real_jour = real_total / trav
        pct_pdr_j = (real_jour - pdr_jour) / pdr_jour if pdr_jour > 0 else 0

        # Tableau Segment
        seg_m = v_m.groupby("segment")["volume_hl"].sum()
        seg_a1 = v_a1.groupby("segment")["volume_hl"].sum()
        seg_a2 = v_a2.groupby("segment")["volume_hl"].sum()
        seg_bu = o_m.groupby("segment")["budget_r0_hl"].sum()
        df_seg = pd.DataFrame({"Réalisation": seg_m, "A-1": seg_a1, "A-2": seg_a2, "BU R0": seg_bu}).fillna(0)
        df_seg["poids"] = df_seg["Réalisation"] / real_total
        df_seg["vs BU R0"] = (df_seg["Réalisation"] * extrap_coef - df_seg["BU R0"]) / df_seg["BU R0"].replace(0, np.nan)
        df_seg["vs A-1"] = (df_seg["Réalisation"] * extrap_coef - df_seg["A-1"]) / df_seg["A-1"].replace(0, np.nan)
        df_seg["vs A-2"] = (df_seg["Réalisation"] * extrap_coef - df_seg["A-2"]) / df_seg["A-2"].replace(0, np.nan)

        # Tableau Agence
        ag_m = v_m.groupby("code_agence")["volume_hl"].sum()
        ag_a1 = v_a1.groupby("code_agence")["volume_hl"].sum()
        ag_a2 = v_a2.groupby("code_agence")["volume_hl"].sum()
        ag_bu = o_m.groupby("code_agence")["budget_r0_hl"].sum()
        df_ag = pd.DataFrame({"Réal M": ag_m, "A-1": ag_a1, "A-2": ag_a2, "BU R0": ag_bu}).fillna(0)
        df_ag["Extrap PDR"] = df_ag["Réal M"] * extrap_coef
        df_ag["vs A-1"] = (df_ag["Extrap PDR"] - df_ag["A-1"]) / df_ag["A-1"].replace(0, np.nan)
        df_ag["vs A-2"] = (df_ag["Extrap PDR"] - df_ag["A-2"]) / df_ag["A-2"].replace(0, np.nan)
        df_ag["% BU"] = (df_ag["Extrap PDR"] - df_ag["BU R0"]) / df_ag["BU R0"].replace(0, np.nan)

        # Tableau DRV
        df_drv = df_ag.reset_index().merge(self.dim_geo[["code_agence", "drv_region", "responsable_drv"]], on="code_agence")
        df_drv["DRV"] = np.where(df_drv["drv_region"].isin(["Export", "Siege"]), df_drv["drv_region"],
                                 df_drv["responsable_drv"] + " (" + df_drv["drv_region"] + ")")
        drv_grp = df_drv.groupby("DRV")[["Réal M", "A-1", "A-2", "BU R0", "Extrap PDR"]].sum()
        drv_grp["vs A-1"] = (drv_grp["Extrap PDR"] - drv_grp["A-1"]) / drv_grp["A-1"].replace(0, np.nan)
        drv_grp["vs A-2"] = (drv_grp["Extrap PDR"] - drv_grp["A-2"]) / drv_grp["A-2"].replace(0, np.nan)
        drv_grp["% BU"] = (drv_grp["Extrap PDR"] - drv_grp["BU R0"]) / drv_grp["BU R0"].replace(0, np.nan)

        # Emballages D/C (priorité à fact_deconsignation_daily si uploadé, sous-totaux & filtre année Power BI : décons° / cons°)
        if hasattr(self, "decons_daily") and not self.decons_daily.empty:
            dc_df_d = self.decons_daily.copy()
            dc_df_d["dt"] = pd.to_datetime(dc_df_d["date"])
            # Préférence aux sous-totaux globaux Power BI (agence="__TOTAL__", emballage="__TOTAL__")
            dc_dt_tot = dc_df_d[(dc_df_d["agence"] == "__TOTAL__") & (dc_df_d["emballage"] == "__TOTAL__")]
            dc_src = dc_dt_tot if not dc_dt_tot.empty else dc_df_d[(dc_df_d["agence"] != "__TOTAL__") & (dc_df_d["emballage"] != "__TOTAL__")]
            max_dc_dt = dc_src["dt"].max()
            dt_end_dc = min(self.ref_date + pd.offsets.MonthEnd(0), max_dc_dt)
            yr_start_dc = dt_end_dc.replace(month=1, day=1)
            dc_summary = {}
            for per_k, dt_start_dc in [
                ("MOIS", dt_end_dc.replace(day=1)),
                ("CUMUL_ANNEE", yr_start_dc),
                ("12_MOIS_GLISSANT", (dt_end_dc - pd.DateOffset(months=11)).replace(day=1)),
            ]:
                sub_dc = dc_src[(dc_src["dt"] >= dt_start_dc) & (dc_src["dt"] <= dt_end_dc)]
                tot_c = float(sub_dc["cons_btl"].sum())
                tot_d = float(sub_dc["decons_btl"].sum())
                dc_summary[per_k] = {
                    "taux_dc_pct": (tot_d / tot_c * 100.0) if tot_c > 0 else 0.0,
                    "ecart_dc_btls": int(round(tot_d - tot_c)),
                }
        else:
            dc_dt = self.dc[self.dc["date_situation"] <= self.ref_str]["date_situation"].max()
            dc_sub = self.dc[(self.dc["date_situation"] == dc_dt) & (self.dc["type_emballage"] == "Global")]
            dc_summary = dc_sub.groupby("periode_type").agg({"taux_dc_pct": "mean", "ecart_dc_btls": "sum"}).to_dict("index")

        # Ruptures
        st_dt = self.stocks[self.stocks["date"] <= self.ref_str]["date"].max()
        st_rup = self.stocks[(self.stocks["date"] == st_dt) & (self.stocks["statut_agence"] == "Rupture")]
        rup_ag = st_rup.groupby("code_agence").agg({"rupture_pv_hl": "sum", "taux_rupture_hecto_pct": "mean"}).reset_index().head(6)
        rup_sku = st_rup.groupby("sku_id").agg({"taux_rupture_hecto_pct": "mean"}).reset_index().head(5)

        # Crédit
        cred_sub = self.credit[self.credit["mois"] == (7 if self.mo <= 8 else 11)].sort_values("annee", ascending=False)

        return {
            "header": {
                "real_total": real_total, "bu_total": bu_total, "extrap_total": extrap_total,
                "vs_a1": (extrap_total - a1_total) / a1_total if a1_total else 0,
                "vs_a2": (extrap_total - a2_total) / a2_total if a2_total else 0,
                "vs_bu": (extrap_total - bu_total) / bu_total if bu_total else 0,
                "prix_moy": prix_moy, "trav": trav, "total_j": total_j, "reste_j": reste_j,
                "real_jour": real_jour, "pdr_jour": pdr_jour, "pct_pdr_j": pct_pdr_j,
            },
            "df_seg": df_seg.fillna(0),
            "df_ag": df_ag.fillna(0),
            "df_drv": drv_grp.fillna(0),
            "dc_summary": dc_summary,
            "rup_ag": rup_ag,
            "rup_sku": rup_sku,
            "credit": cred_sub,
        }

    # =========================================================================
    # 2. KPIs COCOR
    # =========================================================================
    def _compute_decons_slides_data(self, dc_dates):
        d1, d2, d3 = dc_dates
        has_daily = hasattr(self, "decons_daily") and not self.decons_daily.empty

        def _agg_period(df_sub):
            if df_sub.empty:
                return 0.0, 0, pd.DataFrame(columns=["agence", "taux_dc_pct", "ecart_dc_btls"])
            g = df_sub.groupby("agence", as_index=False)[["cons_btl", "decons_btl"]].sum()
            g["ecart_dc_btls"] = (g["decons_btl"] - g["cons_btl"]).round(0).astype(int)
            g["taux_dc_pct"] = np.where(g["cons_btl"] > 0, (g["decons_btl"] / g["cons_btl"]) * 100.0, 0.0)
            g = g.sort_values("taux_dc_pct", ascending=True).reset_index(drop=True)
            tot_c = float(df_sub["cons_btl"].sum())
            tot_d = float(df_sub["decons_btl"].sum())
            tot_tx = (tot_d / tot_c * 100.0) if tot_c > 0 else 0.0
            tot_ec = int(round(tot_d - tot_c))
            return tot_tx, tot_ec, g[["agence", "taux_dc_pct", "ecart_dc_btls"]]

        if has_daily:
            df = self.decons_daily.copy()
            df["dt"] = pd.to_datetime(df["date"])
            df_leaf = df[(df["agence"] != "__TOTAL__") & (df["emballage"] != "__TOTAL__")]
            df_ag_tot = df[(df["agence"] != "__TOTAL__") & (df["emballage"] == "__TOTAL__")]
            df_dt_tot = df[(df["agence"] == "__TOTAL__") & (df["emballage"] == "__TOTAL__")]

            def _win(df_src, dt_str, mode, df_tot_override=None):
                dt_end = pd.to_datetime(dt_str)
                yr_start = dt_end.replace(month=1, day=1)
                if mode == "MOIS":
                    dt_start = dt_end.replace(day=1)
                elif mode == "CUMUL_ANNEE":
                    dt_start = yr_start
                else:
                    # Exactement 12 mois calendaires (logique Power BI : nov. 2026 -> déc. 2025 à nov. 2026 ; déc. 2026 -> janv. à déc. 2026)
                    dt_start = (dt_end - pd.DateOffset(months=11)).replace(day=1)
                tx, ec, g = _agg_period(df_src[(df_src["dt"] >= dt_start) & (df_src["dt"] <= dt_end)])
                if df_tot_override is not None and not df_tot_override.empty:
                    sub_t = df_tot_override[(df_tot_override["dt"] >= dt_start) & (df_tot_override["dt"] <= dt_end)]
                    if not sub_t.empty:
                        tc = float(sub_t["cons_btl"].sum())
                        td = float(sub_t["decons_btl"].sum())
                        tx = (td / tc * 100.0) if tc > 0 else 0.0
                        ec = int(round(td - tc))
                return tx, ec, g

            df_global_ag = df_ag_tot if not df_ag_tot.empty else df_leaf
            df_global_tot = df_dt_tot if not df_dt_tot.empty else None
            global_ref = min(self.ref_date + pd.offsets.MonthEnd(0), df_global_ag["dt"].max()).strftime("%Y-%m-%d")
            global_periods = {
                "MOIS": _win(df_global_ag, global_ref, "MOIS", df_tot_override=df_global_tot),
                "CUMUL_ANNEE": _win(df_global_ag, global_ref, "CUMUL_ANNEE", df_tot_override=df_global_tot),
                "12_MOIS_GLISSANT": _win(df_global_ag, global_ref, "12_MOIS_GLISSANT", df_tot_override=df_global_tot),
            }
            emb_defs = [
                ("Brune 50", df_leaf[df_leaf["emballage"] == "50 CL BRUNE"]),
                ("Verte 33", df_leaf[df_leaf["emballage"].isin(["33CL STD VERTE", "33CL BREMER VERTE"])]),
                ("65 Verte", df_leaf[df_leaf["emballage"] == "65 VERTE"]),
            ]
            emb_slides = {}
            for emb_name, df_e in emb_defs:
                _, mois_ec, _ = _win(df_e, d3, "MOIS")
                emb_slides[emb_name] = {
                    "mois_ecart": mois_ec,
                    "dates": {dt_s: _win(df_e, dt_s, "12_MOIS_GLISSANT") for dt_s in dc_dates},
                }
            return {"source": "daily", "global_ref_date": global_ref, "min_date": df["dt"].min().strftime("%Y-%m-%d"), "max_date": df["dt"].max().strftime("%Y-%m-%d"), "dc_dates": dc_dates, "global": global_periods, "emballages": emb_slides}

        # Fallback synthétique si data decons.xlsx non encore uploadé
        geo_map = self.dim_geo.set_index("code_agence")["nom_agence"].to_dict()
        dc_df = self.dc.copy()
        dc_df["agence"] = dc_df["code_agence"].map(geo_map).fillna(dc_df["code_agence"])
        avail_dts = sorted(dc_df["date_situation"].unique())
        last_dt = avail_dts[-1] if avail_dts else d3

        def _synth_block(emb_lbl, per_lbl, dt_target):
            dt_use = dt_target if dt_target in avail_dts else last_dt
            sub = dc_df[(dc_df["type_emballage"] == emb_lbl) & (dc_df["periode_type"] == per_lbl) & (dc_df["date_situation"] == dt_use)]
            sub = sub.sort_values("taux_dc_pct", ascending=True).reset_index(drop=True)
            tx = float(sub["taux_dc_pct"].mean()) if len(sub) else 0.0
            ec = int(sub["ecart_dc_btls"].sum()) if len(sub) else 0
            return tx, ec, sub[["agence", "taux_dc_pct", "ecart_dc_btls"]]

        global_ref = self.ref_str
        global_periods = {
            "MOIS": _synth_block("Global", "MOIS", global_ref),
            "CUMUL_ANNEE": _synth_block("Global", "CUMUL_ANNEE", global_ref),
            "12_MOIS_GLISSANT": _synth_block("Global", "12_MOIS_GLISSANT", global_ref),
        }
        emb_slides = {}
        for emb_name in ["Brune 50", "Verte 33", "65 Verte"]:
            _, mois_ec, _ = _synth_block(emb_name, "MOIS", d3)
            emb_slides[emb_name] = {
                "mois_ecart": mois_ec,
                "dates": {dt_s: _synth_block(emb_name, "12_MOIS_GLISSANT", dt_s) for dt_s in dc_dates},
            }
        return {"source": "synth", "global_ref_date": global_ref, "dc_dates": dc_dates, "global": global_periods, "emballages": emb_slides}

    def get_cocor_kpis(self, cocor_params=None):
        p = cocor_params or {}
        obj_annuel = float(p.get("obj_annuel", DEFAULT_COCOR_OBJ_ANNUEL))
        obj_dec = float(p.get("obj_dec", DEFAULT_COCOR_OBJ_DEC))
        total_j = int(p.get("total_j_dec", DEFAULT_COCOR_JOURS_DEC))
        mix_obj_dict = p.get("mix_obj_dict", DEFAULT_MIX_OBJ_R2)
        dc_dates = list(p.get("dc_dates", ["2026-11-24", "2026-11-30", "2026-12-09"]))

        # S&OP 12 mois glissants
        sop_26 = self.obj[self.obj["annee"] == 2026].groupby(["num_mois", "segment"])["demand_plan_sop_hl"].sum().unstack(0)
        sop_27 = self.obj[self.obj["annee"] == 2027].groupby(["num_mois", "segment"])["demand_plan_sop_hl"].sum().unstack(0)

        # Source Réalisé à Date (priorité à fact_real_a_date si uploadé)
        cocor_ref_str = self.ref_str
        if hasattr(self, "real_a_date") and not self.real_a_date.empty:
            max_rad_dt = str(self.real_a_date["date"].max())
            if max_rad_dt > cocor_ref_str:
                cocor_ref_str = max_rad_dt
            rad = self.real_a_date[self.real_a_date["date"] <= cocor_ref_str].copy()
            rad["dt"] = pd.to_datetime(rad["date"])
            cocor_dt = pd.to_datetime(cocor_ref_str)
            real_ytd = rad[rad["dt"].dt.year == cocor_dt.year].groupby("segment")["volume_hl"].sum()
            dec_real_seg = rad[(rad["dt"].dt.year == cocor_dt.year) & (rad["dt"].dt.month == cocor_dt.month)].groupby("segment")["volume_hl"].sum()
        else:
            cocor_dt = self.ref_date
            v_ytd = self.ventes[(self.ventes["annee"] == self.yr) & (self.ventes["date"] <= self.ref_str)]
            v_m = v_ytd[v_ytd["num_mois"] == self.mo]
            real_ytd = v_ytd.groupby("segment")["volume_hl"].sum()
            dec_real_seg = v_m.groupby("segment")["volume_hl"].sum()

        # Jours travaillés en Décembre (sur base 28 jours prévus par défaut)
        m_start = cocor_dt.replace(day=1)
        all_days_so_far = pd.date_range(m_start, cocor_dt, freq="D")
        trav_calc = sum(1 for d in all_days_so_far if d.weekday() < 6)
        trav = min(trav_calc, total_j)
        reste_j = max(0, total_j - trav)

        cumul_real = float(real_ytd.reindex(SEGMENTS).fillna(0).sum())
        real_mois = float(dec_real_seg.reindex(SEGMENTS).fillna(0).sum())
        prior_year_real = max(0.0, cumul_real - real_mois)
        reste_annuel = max(0.0, obj_annuel - cumul_real)
        reste_mois = max(0.0, obj_dec - real_mois)

        cadence_req = reste_annuel / max(reste_j, 1)
        cadence_mois_req = reste_mois / max(reste_j, 1)
        moy_mois = real_mois / max(trav, 1)
        pace_diff = moy_mois - cadence_req
        atterrissage = prior_year_real + obj_dec

        # Mix / Segment (Réalisé Cumul + Obj R2 26 + Projeté Fin d'Année)
        mix_rows = []
        active_mix_sum = sum(float(mix_obj_dict.get(s, 0.0)) for s in SEGMENTS if s != "7-VIN")
        mix_scale = (100.0 / active_mix_sum) if active_mix_sum > 100.0 else 1.0

        for seg in SEGMENTS:
            stopped = (seg == "7-VIN")
            act = float(real_ytd.get(seg, 0.0))
            dec_act = 0.0 if stopped else float(dec_real_seg.get(seg, 0.0))
            mix_real_pct = (act / cumul_real) if cumul_real > 0 else 0.0
            raw_m = 0.0 if stopped else float(mix_obj_dict.get(seg, 0.0))
            mix_obj_pct = (raw_m * mix_scale / 100.0) if not stopped else 0.0
            ecart_pts = (mix_real_pct - mix_obj_pct) * 100.0

            obj_ann_r2 = act if stopped else (obj_annuel * mix_obj_pct)
            rem_ann_r2 = 0.0 if stopped else max(0.0, obj_ann_r2 - act)
            prior_seg = max(0.0, act - dec_act)
            cible_dec_r2 = 0.0 if stopped else max(0.0, obj_ann_r2 - prior_seg)
            rem_dec_r2 = 0.0 if stopped else max(0.0, cible_dec_r2 - dec_act)
            cad_dec = 0.0 if stopped else (rem_dec_r2 / max(reste_j, 1))

            pv_sem_dec = 0.0 if stopped else float(DEC_PV_SEM_FORECAST.get(seg, 0.0))
            proj_fin_annee = act if stopped else (prior_seg + pv_sem_dec)

            mix_rows.append({
                "Segment": seg,
                "Réalisé Cumul": act,
                "Mix Réel %": mix_real_pct,
                "Mix Obj R2 %": mix_obj_pct,
                "Écart Mix (pts)": ecart_pts,
                "Obj Annuel R2": obj_ann_r2,
                "Reste Annuel": rem_ann_r2,
                "Réalisé Déc": dec_act,
                "Cible Déc R2": cible_dec_r2,
                "Reste Déc": rem_dec_r2,
                "Cadence (HL/j)": cad_dec,
                "Proj Fin Année": proj_fin_annee,
                "stopped": stopped,
            })

        df_mix = pd.DataFrame(mix_rows).set_index("Segment")
        tot_proj = df_mix["Proj Fin Année"].sum()
        df_mix["Mix Projeté %"] = (df_mix["Proj Fin Année"] / tot_proj) if tot_proj > 0 else 0.0

        # Energy Pénétration (dernière semaine disponible)
        last_sem = self.dn["semaine_iso"].max()
        dn_energy = self.dn[(self.dn["semaine_iso"] == last_sem) & (self.dn["sku_id"].isin(["FOSA50C", "XXL33C", "XXL30V", "XXL35P"]))]
        dn_energy = dn_energy.merge(self.dim_prod[["sku_id", "marque", "format"]], on="sku_id")

        # Stock Energy
        st_dt = self.stocks["date"].max()
        st_en = self.stocks[(self.stocks["date"] == st_dt) & (self.stocks["sku_id"].isin(["FOSA50C", "XXL33C", "XXL35P", "XXL30V"]))]

        # Déconsignation 4 slides COCOR
        dc_slides = self._compute_decons_slides_data(dc_dates)
        dc_all = self.dc[self.dc["periode_type"] == "12_MOIS_GLISSANT"]

        return {
            "sop_26": sop_26, "sop_27": sop_27, "real_ytd": real_ytd,
            "countdown": {
                "obj_annuel": obj_annuel, "cumul_real": cumul_real, "reste_annuel": reste_annuel,
                "pct_annuel": cumul_real / obj_annuel if obj_annuel else 0,
                "obj_mois": obj_dec, "real_mois": real_mois, "reste_mois": reste_mois,
                "pct_mois": real_mois / obj_dec if obj_dec else 0,
                "trav": trav, "total_j": total_j, "reste_j": reste_j,
                "moy_mois": moy_mois, "cadence_req": cadence_req, "cadence_mois_req": cadence_mois_req,
                "pace_diff": pace_diff, "atterrissage": atterrissage, "proj_fin_annee": tot_proj,
                "cocor_ref_date": cocor_ref_str,
            },
            "df_mix": df_mix,
            "dn_energy": dn_energy,
            "dn_all": self.dn,
            "st_en": st_en,
            "dc_all": dc_all,
            "dc_slides": dc_slides,
        }

    # =========================================================================
    # 3. KPIs REPORTING MENSUEL
    # =========================================================================
    def get_mensuel_kpis(self):
        v_m = self.ventes[(self.ventes["annee"] == self.yr) & (self.ventes["num_mois"] == self.mo)]
        v_a1 = self.ventes[(self.ventes["annee"] == self.yr - 1) & (self.ventes["num_mois"] == self.mo)]
        v_a2 = self.ventes[(self.ventes["annee"] == self.yr - 2) & (self.ventes["num_mois"] == self.mo)]
        o_m = self.obj[(self.obj["annee"] == self.yr) & (self.obj["num_mois"] == self.mo)]

        v_ytd = self.ventes[(self.ventes["annee"] == self.yr) & (self.ventes["num_mois"] <= self.mo)]
        v_ytd_a1 = self.ventes[(self.ventes["annee"] == self.yr - 1) & (self.ventes["num_mois"] <= self.mo)]
        v_ytd_a2 = self.ventes[(self.ventes["annee"] == self.yr - 2) & (self.ventes["num_mois"] <= self.mo)]
        o_ytd = self.obj[(self.obj["annee"] == self.yr) & (self.obj["num_mois"] <= self.mo)]

        # Segment Mois & Cumul
        def build_comp(grp_col):
            df = pd.DataFrame({
                "Réel": v_m.groupby(grp_col)["volume_hl"].sum(),
                "A-1": v_a1.groupby(grp_col)["volume_hl"].sum(),
                "A-2": v_a2.groupby(grp_col)["volume_hl"].sum(),
                "Budget": o_m.groupby(grp_col)["budget_r0_hl"].sum() if grp_col in o_m.columns else 0,
            }).fillna(0)
            df["Ecart A-1"] = df["Réel"] - df["A-1"]
            df["% A-1"] = df["Ecart A-1"] / df["A-1"].replace(0, np.nan)
            df["Ecart Bud"] = df["Réel"] - df["Budget"]
            df["% Bud"] = df["Ecart Bud"] / df["Budget"].replace(0, np.nan)
            df["Ecart A-2"] = df["Réel"] - df["A-2"]
            df["% A-2"] = df["Ecart A-2"] / df["A-2"].replace(0, np.nan)
            return df.fillna(0)

        seg_mois = build_comp("segment")
        seg_ytd = pd.DataFrame({
            "Réel": v_ytd.groupby("segment")["volume_hl"].sum(),
            "A-1": v_ytd_a1.groupby("segment")["volume_hl"].sum(),
            "Budget": o_ytd.groupby("segment")["budget_r0_hl"].sum(),
        }).fillna(0)
        seg_ytd["% A-1"] = (seg_ytd["Réel"] - seg_ytd["A-1"]) / seg_ytd["A-1"].replace(0, np.nan)
        seg_ytd["% Bud"] = (seg_ytd["Réel"] - seg_ytd["Budget"]) / seg_ytd["Budget"].replace(0, np.nan)

        marque_mois = pd.DataFrame({
            "Réel": v_m.groupby(["segment", "marque"])["volume_hl"].sum(),
            "A-1": v_a1.groupby(["segment", "marque"])["volume_hl"].sum(),
            "A-2": v_a2.groupby(["segment", "marque"])["volume_hl"].sum(),
        }).fillna(0)
        marque_mois["Ecart A-1"] = marque_mois["Réel"] - marque_mois["A-1"]
        marque_mois["% A-1"] = marque_mois["Ecart A-1"] / marque_mois["A-1"].replace(0, np.nan)

        ag_mois = build_comp("code_agence")

        # Canaux & Enseignes (GMS, SS, CHR, Export, Alternatif)
        canal_m = pd.DataFrame({
            "HL N": v_m.groupby(["canal_macro", "circuit", "nom_client_enseigne"])["volume_hl"].sum(),
            "HL N-1": v_a1.groupby(["canal_macro", "circuit", "nom_client_enseigne"])["volume_hl"].sum(),
            "HL N-2": v_a2.groupby(["canal_macro", "circuit", "nom_client_enseigne"])["volume_hl"].sum(),
            "Cols N": v_m.groupby(["canal_macro", "circuit", "nom_client_enseigne"])["volume_cols"].sum(),
        }).fillna(0)
        canal_m["Evol N-1"] = (canal_m["HL N"] - canal_m["HL N-1"]) / canal_m["HL N-1"].replace(0, np.nan)
        canal_m["Evol N-2"] = (canal_m["HL N"] - canal_m["HL N-2"]) / canal_m["HL N-2"].replace(0, np.nan)

        # MV Performance
        mv_perf = v_m.groupby(["matricule_fv", "segment"])["volume_hl"].sum().unstack(fill_value=0)
        mv_a1 = v_a1.groupby(["matricule_fv", "segment"])["volume_hl"].sum().unstack(fill_value=0)
        mv_ecart = (mv_perf - mv_a1).merge(self.dim_fv[["matricule", "nom_complet", "est_jpm", "code_agence"]],
                                           left_index=True, right_on="matricule")

        # Ventes journalières du mois
        v_daily = v_m.groupby("date")["volume_hl"].sum().reset_index().sort_values("date")

        # Stock cageots journalier du mois
        st_cage = self.stocks[self.stocks["date"].str.startswith(f"{self.yr}-{self.mo:02d}")].groupby("date").agg({
            "stock_cageots": "mean", "couverture_cageots_j": "mean"
        }).reset_index()

        # Historique 1993-2026
        hist_m = self.hist[self.hist["num_mois"] == self.mo].sort_values("annee")

        return {
            "hist_m": hist_m,
            "seg_mois": seg_mois,
            "seg_ytd": seg_ytd.fillna(0),
            "marque_mois": marque_mois.fillna(0),
            "ag_mois": ag_mois,
            "canal_m": canal_m.fillna(0),
            "mv_ecart": mv_ecart,
            "v_daily": v_daily,
            "st_cage": st_cage,
            "eleader": self.eleader,
            "anim": self.anim[self.anim["mois"] == f"{self.yr}-{self.mo:02d}"],
            "peintures": self.peintures,
            "raf": self.raf,
            "dn_all": self.dn,
        }

# ============================================================================
# SECTION : charts_factory.py
# ============================================================================
# Générateur de graphiques haute résolution (matplotlib) pour les 3 rapports DCM STAR.

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
})


def _save(fig, filename):
    path = os.path.join(CHARTS_DIR, filename)
    fig.savefig(path, dpi=220, bbox_inches="tight", pad_inches=0.1, transparent=True)
    plt.close(fig)
    return path


def _style_chart_axes(axes, dark_mode=False):
    if not dark_mode:
        return
    txt = "#FFFFFF"
    spine_c = "#2B6156"
    if not isinstance(axes, (list, tuple, np.ndarray)):
        axes = [axes]
    for ax in np.ravel(axes):
        ax.tick_params(colors=txt, which="both")
        ax.xaxis.label.set_color(txt)
        ax.yaxis.label.set_color(txt)
        ax.title.set_color(txt)
        for sp in ax.spines.values():
            sp.set_edgecolor(spine_c)
        leg = ax.get_legend()
        if leg is not None:
            for t in leg.get_texts():
                t.set_color(txt)


def plot_historique_1993_2026(df_hist, filename="hist_1993_2026.png", dark_mode=False):
    fig, ax = plt.subplots(figsize=(11.5, 4.2))
    x = df_hist["annee"].values
    y = df_hist["volume_total_hl"].values
    ax.fill_between(x, y, color="#38BDF8" if dark_mode else "#93C5FD", alpha=0.35 if dark_mode else 0.45)
    ax.plot(x, y, color="#60A5FA" if dark_mode else "#2563EB", linewidth=2.2, marker="o", markersize=4.5)
    max_y = y.max()
    ax.axhline(max_y, color=HEX_RED, linewidth=2.0)
    ann_fc = "#0B2B26" if dark_mode else "white"
    ann_ec = "#2B6156" if dark_mode else "#CBD5E1"
    ann_tc = "#FFFFFF" if dark_mode else "#0F172A"
    for xi, yi in zip(x, y):
        if xi in [1993, 1998, 2001, 2007, 2011, 2016, 2020, 2023, 2024, 2025, 2026]:
            ax.annotate(f"{yi:,.0f}".replace(",", " "), (xi, yi),
                        textcoords="offset points", xytext=(0, 8), ha="center",
                        fontsize=8.5, fontweight="bold", color=ann_tc,
                        bbox=dict(boxstyle="round,pad=0.15", fc=ann_fc, ec=ann_ec, alpha=0.92))
    ax.set_xticks(x[::2])
    ax.set_xticklabels([str(yr) for yr in x[::2]], fontsize=9)
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f"{int(v):,}".replace(",", " ")))
    ax.grid(axis="y", linestyle="--", alpha=0.30 if dark_mode else 0.4, color="#6EE7B7" if dark_mode else "#CBD5E1")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    _style_chart_axes(ax, dark_mode)
    return _save(fig, filename)


def plot_ventes_journalieres(df_daily, filename="ventes_daily.png", dark_mode=False):
    fig, ax = plt.subplots(figsize=(5.8, 3.3))
    x = np.arange(len(df_daily))
    y = df_daily["volume_hl"].values
    line_c = "#38BDF8" if dark_mode else "#1E3A8A"
    fill_c = "#0EA5E9" if dark_mode else "#DBEAFE"
    title_c = "#FFFFFF" if dark_mode else "#1E293B"
    ax.plot(x, y, color=line_c, linewidth=2.0, marker="o", markersize=3.5)
    ax.fill_between(x, y, color=fill_c, alpha=0.28 if dark_mode else 0.35)
    step = max(1, len(x) // 5)
    ax.set_xticks(x[::step])
    ax.set_xticklabels([d[5:] for d in df_daily["date"].values[::step]], fontsize=8.5)
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f"{int(v/1000)}K" if v >= 1000 else str(int(v))))
    ax.set_title("Évolution Ventes Journalières (HL)", fontsize=10.5, fontweight="bold", color=title_c)
    ax.grid(axis="y", linestyle="--", alpha=0.30 if dark_mode else 0.4, color="#6EE7B7" if dark_mode else "#CBD5E1")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    _style_chart_axes(ax, dark_mode)
    return _save(fig, filename)


def plot_mix_bars(df_mix, filename="mix_bars.png", dark_mode=False):
    fig, ax = plt.subplots(figsize=(9.2, 3.0))
    segs = df_mix.index.tolist()
    colors = ["#2563EB", "#0EA5E9", "#F59E0B", "#10B981", "#8B5CF6", "#94A3B8"]

    vals_proj = (df_mix["Mix Projeté %"].values * 100) if "Mix Projeté %" in df_mix.columns else (df_mix["Mix Réel %"].values * 100)
    vals_obj = df_mix["Mix Obj R2 %"].values * 100
    vals_real = df_mix["Mix Réel %"].values * 100

    tot_real_hl = df_mix["Réalisé Cumul"].sum()
    tot_proj_hl = df_mix["Proj Fin Année"].sum() if "Proj Fin Année" in df_mix.columns else tot_real_hl

    y_labels = [
        "Mix Projeté Fin d'Année",
        "Mix Objectif R2 26 (Cible)",
        "Mix Réalisé à Date (Cumul)",
    ]
    right_labels = [
        f"{int(round(tot_proj_hl)):,} HL".replace(",", " "),
        f"{vals_obj.sum():.2f}%",
        f"{int(round(tot_real_hl)):,} HL".replace(",", " "),
    ]

    for row_idx, vals in enumerate([vals_proj, vals_obj, vals_real]):
        left = 0.0
        for s_idx, v in enumerate(vals):
            ax.barh(row_idx, v, left=left, height=0.52, color=colors[s_idx % len(colors)], edgecolor="white", linewidth=0.7)
            if v >= 4.5:
                ax.text(left + v / 2, row_idx, f"{v:.1f}%", va="center", ha="center", color="white", fontsize=8.5, fontweight="bold")
            left += v
        txt_c = "#FFFFFF" if dark_mode else "#0F172A"
        ax.text(101.2, row_idx, right_labels[row_idx], va="center", ha="left", fontsize=8.5, fontweight="bold", color=txt_c)

    ax.set_yticks([0, 1, 2])
    ax.set_yticklabels(y_labels, fontsize=9, fontweight="bold")
    ax.set_xlim(0, 118)
    ax.set_xticks([])
    for s in ["top", "right", "bottom", "left"]:
        ax.spines[s].set_visible(False)

    patches = [mpatches.Patch(color=colors[i % len(colors)], label=segs[i]) for i in range(len(segs))]
    ax.legend(handles=patches, loc="upper center", bbox_to_anchor=(0.45, -0.05), ncol=6, frameon=False, fontsize=8)
    _style_chart_axes(ax, dark_mode)
    return _save(fig, filename)


def plot_dn_combo(df_sub, title_label, filename, dark_mode=False):
    fig, ax1 = plt.subplots(figsize=(5.6, 3.1))
    x = np.arange(len(df_sub))
    sems = [s.replace("2026-", "") for s in df_sub["semaine_iso"].values]
    vols = df_sub["volume_cols"].values
    dn_pct = df_sub["dn_reelle_pct"].values

    ax1.bar(x, vols, color="#84CC16", alpha=0.88, width=0.6, label="Volume (cols)")
    ax1.set_ylabel("Volume (cols)", fontsize=9, color="#BEF264" if dark_mode else "#3F6212")
    ax1.set_xticks(x)
    ax1.set_xticklabels(sems, rotation=35, fontsize=8)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    dn_c = "#C084FC" if dark_mode else "#6B21A8"
    ax2.plot(x, dn_pct, color=dn_c, linestyle="--", marker="o", markersize=4, linewidth=2, label="DN Cumul (%)")
    ax2.set_ylabel("DN (%)", fontsize=9, color=dn_c)
    ax2.set_ylim(0, 110)
    ax2.spines["top"].set_visible(False)
    ax1.set_title(title_label, fontsize=10, fontweight="bold")
    _style_chart_axes([ax1, ax2], dark_mode)
    return _save(fig, filename)


def plot_qana_line(df_sub, title_label, filename, dark_mode=False):
    fig, ax = plt.subplots(figsize=(5.4, 3.1))
    x = np.arange(len(df_sub))
    sems = [s.replace("2026-", "") for s in df_sub["semaine_iso"].values]
    y = df_sub["qa_na_cols"].values
    ax.plot(x, y, color="#38BDF8" if dark_mode else "#0284C7", marker="o", linewidth=2.2, markersize=5)
    ax.set_xticks(x)
    ax.set_xticklabels(sems, rotation=35, fontsize=8)
    ax.set_ylabel("QA / NA (cols)", fontsize=9)
    ax.set_title(title_label, fontsize=10, fontweight="bold")
    ax.grid(axis="y", linestyle="--", alpha=0.30 if dark_mode else 0.4, color="#6EE7B7" if dark_mode else "#CBD5E1")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    _style_chart_axes(ax, dark_mode)
    return _save(fig, filename)


def plot_vol_vs_regularite(df_dn, filename="vol_vs_reg.png", dark_mode=False):
    sems = sorted(df_dn["semaine_iso"].unique())[-8:]
    fig, axes = plt.subplots(1, 2, figsize=(11.2, 3.8))
    all_ax = []
    for ax, typo, title in zip(axes, ["DS", "GMS"], ["Distributeur STAR", "GMS"]):
        sub = df_dn[(df_dn["typologie_pdv"] == typo) & (df_dn["semaine_iso"].isin(sems))].groupby("semaine_iso").agg({
            "vol_moy_commande": "mean", "vol_hebdo_moy_client": "mean", "taux_regularite_reachat_pct": "mean"
        }).reindex(sems)
        x = np.arange(len(sems))
        w = 0.35
        ax.bar(x - w / 2, sub["vol_moy_commande"], width=w, color="#2563EB", label="Vol Moy / Cmd")
        ax.bar(x + w / 2, sub["vol_hebdo_moy_client"], width=w, color="#93C5FD", label="Vol Hebdo Moy")
        ax2 = ax.twinx()
        ax2.plot(x, sub["taux_regularite_reachat_pct"], color="#0EA5E9", marker="o", linewidth=2, label="Régularité (%)")
        ax2.set_ylim(0, 100)
        ax.set_xticks(x)
        ax.set_xticklabels([s.replace("2026-", "") for s in sems], fontsize=8)
        ax.set_title(title, fontsize=10.5, fontweight="bold")
        ax.spines["top"].set_visible(False)
        ax2.spines["top"].set_visible(False)
        all_ax.extend([ax, ax2])
    axes[0].legend(loc="upper left", fontsize=8, frameon=False)
    _style_chart_axes(all_ax, dark_mode)
    return _save(fig, filename)


def plot_stock_cageots(df_cage, filename="stock_cageots.png", dark_mode=False):
    fig, ax1 = plt.subplots(figsize=(11.2, 3.6))
    x = np.arange(len(df_cage))
    ax1.bar(x, df_cage["stock_cageots"], color="#0EA5E9", alpha=0.85, label="Stock moyen cageots")
    ax1.axhline(3000, color=HEX_RED, linestyle="--", linewidth=1.5, label="Standard (3 000)")
    ax2 = ax1.twinx()
    ax2.plot(x, df_cage["couverture_cageots_j"], color="#BEF264" if dark_mode else "#1E3A8A", marker="o", linewidth=2, label="Couverture (j)")
    step = max(1, len(x) // 8)
    ax1.set_xticks(x[::step])
    ax1.set_xticklabels([d[5:] for d in df_cage["date"].values[::step]], fontsize=8.5)
    ax1.legend(loc="upper left", fontsize=8.5, frameon=False)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    _style_chart_axes([ax1, ax2], dark_mode)
    return _save(fig, filename)


def plot_peintures_murales(df_peint, filename="peintures_murales.png", dark_mode=False):
    fig, ax = plt.subplots(figsize=(6.2, 2.8))
    x = np.arange(len(df_peint))
    bars = ax.bar(x, df_peint["pdv_realises"], color=HEX_RED, width=0.55)
    txt_c = "#FFFFFF" if dark_mode else "#0F172A"
    for b, val in zip(bars, df_peint["pdv_realises"]):
        ax.text(b.get_x() + b.get_width() / 2, val + 0.8, str(int(val)), ha="center", fontsize=9.5, fontweight="bold", color=txt_c)
    ax.set_xticks(x)
    ax.set_xticklabels(df_peint["code_agence"].values, fontsize=9)
    ax.set_ylim(0, df_peint["pdv_realises"].max() * 1.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.set_yticks([])
    _style_chart_axes(ax, dark_mode)
    return _save(fig, filename)


def plot_eleader_tendance(df_el, filename="eleader_tendance.png", dark_mode=False):
    fig, ax = plt.subplots(figsize=(10.0, 3.2))
    x = np.arange(len(df_el))
    y = df_el["nb_ds_eleader_actifs"].values
    ax.plot(x, y, color="#38BDF8" if dark_mode else "#2563EB", marker="o", linewidth=2.4, markersize=5)
    txt_c = "#FFFFFF" if dark_mode else "#0F172A"
    for xi, yi in zip(x, y):
        ax.text(xi, yi + 3, str(int(yi)), ha="center", fontsize=8.5, fontweight="bold", color=txt_c)
    ax.set_xticks(x)
    ax.set_xticklabels(df_el["mois"].values, fontsize=8.5)
    ax.set_ylabel("DS actifs / mois", fontsize=9.5)
    ax.grid(axis="y", linestyle="--", alpha=0.30 if dark_mode else 0.4, color="#6EE7B7" if dark_mode else "#CBD5E1")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    _style_chart_axes(ax, dark_mode)
    return _save(fig, filename)

# ============================================================================
# SECTION : ppt_helpers.py
# ============================================================================
# Utilitaires python-pptx pour la mise en page STAR Madagascar (16:9 widescreen).


def new_presentation():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    return prs


def add_star_cover(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Moitié gauche blanche + moitié droite Rouge STAR
    bg_l = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0),
                                  Inches(SLIDE_WIDTH_IN / 2), Inches(SLIDE_HEIGHT_IN))
    bg_l.fill.solid()
    bg_l.fill.fore_color.rgb = WHITE
    bg_l.line.fill.background()

    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(SLIDE_WIDTH_IN / 2), Inches(0),
                                Inches(SLIDE_WIDTH_IN / 2), Inches(SLIDE_HEIGHT_IN))
    bg.fill.solid()
    bg.fill.fore_color.rgb = STAR_RED
    bg.line.fill.background()

    logo_path = resolve_star_logo()
    if logo_path and os.path.exists(logo_path):
        slide.shapes.add_picture(logo_path, Inches(0.85), Inches(2.1), width=Inches(4.8))
    tb_sl = slide.shapes.add_textbox(Inches(0.85), Inches(5.05), Inches(5.0), Inches(0.9))
    tf_sl = tb_sl.text_frame
    tf_sl.word_wrap = True
    p_sl = tf_sl.paragraphs[0]
    p_sl.text = "FIÈREMENT MALAGASY\nDEPUIS 1953"
    p_sl.font.name = "Calibri"
    p_sl.font.size = Pt(18)
    p_sl.font.color.rgb = DARK_TEXT

    tb = slide.shapes.add_textbox(Inches(7.0), Inches(2.6), Inches(5.8), Inches(2.5))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = WHITE

    p2 = tf.add_paragraph()
    p2.text = subtitle
    p2.font.name = "Calibri"
    p2.font.size = Pt(18)
    p2.font.color.rgb = WHITE
    p2.space_before = Pt(12)
    return slide


def add_star_header(slide, title, subtitle=None, active_tab=None):
    # Logo STAR en haut à gauche + www.star.mg en haut à droite
    _logo = resolve_star_logo()
    if _logo and os.path.exists(_logo):
        slide.shapes.add_picture(_logo, Inches(0.25), Inches(0.12), height=Inches(0.42))
    tb_web = slide.shapes.add_textbox(Inches(11.9), Inches(0.14), Inches(1.2), Inches(0.28))
    p_web = tb_web.text_frame.paragraphs[0]
    p_web.text = "www.star.mg"
    p_web.alignment = PP_ALIGN.RIGHT
    p_web.font.size = Pt(8.5)
    p_web.font.bold = True
    p_web.font.color.rgb = DARK_TEXT

    # Barre de navigation 6 onglets pour le Reporting Mensuel
    top_title = 0.55 if active_tab else 0.22
    if active_tab:
        tabs = MENSUEL_TABS
        start_x = 1.65
        tab_w = 1.72
        for i, tab in enumerate(tabs):
            shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(start_x + i * (tab_w + 0.04)),
                                         Inches(0.12), Inches(tab_w), Inches(0.32))
            shp.fill.solid()
            shp.fill.fore_color.rgb = STAR_RED if tab == active_tab else RGBColor(0xD1, 0xD5, 0xDB)
            shp.line.fill.background()
            tf = shp.text_frame
            tf.word_wrap = False
            p = tf.paragraphs[0]
            p.text = tab
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(8)
            p.font.bold = True
            p.font.color.rgb = WHITE

    # Titre principal
    title_x = 0.35 if active_tab else 1.50
    title_w = 12.2 if active_tab else 11.4
    tb = slide.shapes.add_textbox(Inches(title_x), Inches(top_title), Inches(title_w), Inches(0.55))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = STAR_RED

    if subtitle:
        p2 = tf.add_paragraph()
        p2.text = subtitle
        p2.font.name = "Calibri"
        p2.font.size = Pt(12)
        p2.font.color.rgb = DARK_TEXT

    # Pied de page STAR (ligne rouge gauche + pavé rouge droite)
    line_l = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.35), Inches(7.18), Inches(1.4), Inches(0.03))
    line_l.fill.solid()
    line_l.fill.fore_color.rgb = STAR_RED
    line_l.line.fill.background()

    blk_r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(11.7), Inches(7.05), Inches(1.633), Inches(0.45))
    blk_r.fill.solid()
    blk_r.fill.fore_color.rgb = STAR_RED
    blk_r.line.fill.background()


def add_kpi_card(slide, left, top, width, height, label, value, detail="", bg_color=None, border_color=None, label_size=9.5, value_size=16, detail_size=9):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.fill.solid()
    card.fill.fore_color.rgb = bg_color or LIGHT_BG
    if border_color:
        card.line.color.rgb = border_color
        card.line.width = Pt(1.5)
    else:
        card.line.color.rgb = BORDER_GRAY
        card.line.width = Pt(0.75)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p1 = tf.paragraphs[0]
    p1.text = label
    p1.alignment = PP_ALIGN.CENTER
    p1.font.size = Pt(label_size)
    p1.font.bold = True
    p1.font.color.rgb = MUTED_TEXT

    p2 = tf.add_paragraph()
    p2.text = value
    p2.alignment = PP_ALIGN.CENTER
    p2.font.size = Pt(value_size)
    p2.font.bold = True
    p2.font.color.rgb = DARK_TEXT

    if detail:
        p3 = tf.add_paragraph()
        p3.text = detail
        p3.alignment = PP_ALIGN.CENTER
        p3.font.size = Pt(detail_size)
        p3.font.color.rgb = STAR_GREEN if "+" in detail else (STAR_RED if "-" in detail else MUTED_TEXT)
    return card


def add_styled_table(slide, left, top, width, height, headers, rows, col_widths=None,
                     font_size=9.0, pct_cols=None, header_bg=None):
    pct_cols = pct_cols or set()
    n_rows = len(rows) + 1
    n_cols = len(headers)
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = table_shape.table

    if col_widths:
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = Inches(w)

    # En-tête
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_bg or NAVY_HEADER
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = str(h)
        p.alignment = PP_ALIGN.CENTER
        p.font.name = "Calibri"
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = WHITE

    # Lignes
    for i, row in enumerate(rows):
        is_total = str(row[0]).strip().lower().startswith("total") or str(row[0]).strip().lower() == "mada"
        for j, val in enumerate(row):
            cell = tbl.cell(i + 1, j)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = str(val)
            p.font.name = "Calibri"
            p.font.size = Pt(font_size)
            p.font.bold = is_total or (j == 0)
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT

            # Coloration conditionnelle
            cell.fill.solid()
            if j in pct_cols and isinstance(val, str) and ("%" in val or "pts" in val or val.startswith("+") or val.startswith("-")):
                try:
                    num = float(val.replace("%", "").replace("pts", "").replace("+", "").replace(" ", "").replace(",", "."))
                    if num > 0:
                        cell.fill.fore_color.rgb = KPI_GREEN_SOFT
                        p.font.color.rgb = STAR_GREEN
                        p.font.bold = True
                    elif num < 0:
                        cell.fill.fore_color.rgb = KPI_RED_SOFT
                        p.font.color.rgb = STAR_RED
                        p.font.bold = True
                    else:
                        cell.fill.fore_color.rgb = WHITE
                        p.font.color.rgb = DARK_TEXT
                except ValueError:
                    cell.fill.fore_color.rgb = WHITE
                    p.font.color.rgb = DARK_TEXT
            else:
                cell.fill.fore_color.rgb = RGBColor(0xE2, 0xE8, 0xF0) if is_total else (LIGHT_BG if i % 2 == 1 else WHITE)
                p.font.color.rgb = DARK_TEXT
    return table_shape

# ============================================================================
# SECTION : generate_codir_hebdo.py
# ============================================================================
# Générateur du rapport CODIR / Revue Hebdo DCM (7 slides).


def fmt_int(v):
    return f"{int(round(v)):,}".replace(",", " ")


def fmt_pct(v):
    sign = "+" if v > 0 else ""
    return f"{sign}{v*100:.0f}%"


def build_codir(kpis, ref_date="2026-11-30", out_path=None):
    prs = new_presentation()
    h = kpis["header"]
    mois_label = ref_date[:7]

    # --- SLIDE 1 : Couverture ---
    add_star_cover(prs, "DIRECTION\nCOMMERCIALE", f"Rapport d'activités — Situation au {ref_date}")

    # --- SLIDE 2 : Synthèse Ventes & Pilotage Commercial ---
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    statut_txt = "Ts les KPIs au vert" if h["vs_bu"] >= 0 else "Rattrapage requis vs Budget"
    add_star_header(s2, f"{fmt_int(h['real_total'])} hls -> {statut_txt}",
                    f"Prix moyen : {fmt_int(h['prix_moy'])} Ar/hl | Réalisés au {ref_date} ({h['trav']}/{h['total_j']}j, reste {h['reste_j']}j)")

    # Cartes KPI haut gauche
    add_kpi_card(s2, 0.35, 1.15, 1.45, 0.95, "Réel / PDR j", f"{fmt_int(h['real_jour'])}", f"vs {fmt_int(h['pdr_jour'])} hl/j")
    add_kpi_card(s2, 1.88, 1.15, 1.25, 0.95, "% PDR j", fmt_pct(h["pct_pdr_j"]), "Cadence j")
    add_kpi_card(s2, 3.21, 1.15, 1.55, 0.95, "Extrap° Ventes", f"{fmt_int(h['extrap_total'])} hl", f"vs A-1: {fmt_pct(h['vs_a1'])}")
    add_kpi_card(s2, 4.84, 1.15, 1.45, 0.95, "Budget R0", f"{fmt_int(h['bu_total'])} hl", f"Extrap vs R0: {fmt_pct(h['vs_bu'])}")

    # Tableau Segment (bas gauche)
    df_seg = kpis["df_seg"]
    seg_rows = []
    for seg, r in df_seg.iterrows():
        seg_rows.append([seg, f"{fmt_int(r['Réalisation'])} hl", f"{r['poids']*100:.0f}%",
                         fmt_pct(r["vs BU R0"]), fmt_pct(r["vs A-1"]), fmt_pct(r["vs A-2"])])
    seg_rows.append(["Total", f"{fmt_int(h['real_total'])} hl", "100%",
                     fmt_pct(h["vs_bu"]), fmt_pct(h["vs_a1"]), fmt_pct(h["vs_a2"])])
    add_styled_table(s2, 0.35, 2.30, 5.95, 2.50,
                     ["Segment", "Réalisation", "Poids", "vs BU R0", "vs A-1", "vs A-2"],
                     seg_rows, col_widths=[1.45, 1.15, 0.70, 0.90, 0.88, 0.87],
                     font_size=9.5, pct_cols={3, 4, 5})

    # Tableau DRV (bas gauche sous Segment)
    df_drv = kpis["df_drv"]
    drv_rows = []
    for drv, r in df_drv.iterrows():
        drv_rows.append([drv, f"{fmt_int(r['Réal M'])} hl", fmt_pct(r["vs A-1"]),
                         fmt_pct(r["vs A-2"]), fmt_int(r["BU R0"]), fmt_pct(r["% BU"]), fmt_int(r["Extrap PDR"])])
    drv_rows.append(["Total", f"{fmt_int(h['real_total'])} hl", fmt_pct(h["vs_a1"]),
                     fmt_pct(h["vs_a2"]), fmt_int(h["bu_total"]), fmt_pct(h["vs_bu"]), fmt_int(h["extrap_total"])])
    add_styled_table(s2, 0.35, 4.95, 5.95, 2.05,
                     ["DRV", "Réal M", "vs A-1", "vs A-2", "BU R0", "% BU", "Extrap°M"],
                     drv_rows, col_widths=[1.50, 0.95, 0.65, 0.65, 0.80, 0.60, 0.80],
                     font_size=8.5, pct_cols={2, 3, 5})

    # Tableau Agences (droite)
    df_ag = kpis["df_ag"]
    ag_rows = []
    for ag, r in df_ag.iterrows():
        ag_rows.append([ag, f"{fmt_int(r['Réal M'])}", fmt_pct(r["vs A-1"]),
                        fmt_pct(r["vs A-2"]), fmt_int(r["BU R0"]), fmt_pct(r["% BU"]), fmt_int(r["Extrap PDR"])])
    ag_rows.append(["Total", f"{fmt_int(h['real_total'])}", fmt_pct(h["vs_a1"]),
                    fmt_pct(h["vs_a2"]), fmt_int(h["bu_total"]), fmt_pct(h["vs_bu"]), fmt_int(h["extrap_total"])])
    add_styled_table(s2, 6.50, 1.15, 6.50, 5.80,
                     ["AG", "Réal M (hl)", "vs A-1", "vs A-2", "BU R0", "% BU", "Extrap PDR"],
                     ag_rows, col_widths=[1.20, 1.00, 0.80, 0.80, 0.95, 0.75, 1.00],
                     font_size=8.5, pct_cols={2, 3, 5})

    # --- SLIDE 3 : Suivi Emballages / Ruptures / Crédit ---
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s3, "Suivi Opérationnel : Emballages, Ruptures & Crédit",
                    "Point de vigilance sur les ruptures agences et maîtrise du poste crédit")

    # Colonne 1 : Suivi Emballages
    dc = kpis["dc_summary"]
    for idx, (per, lbl) in enumerate([("MOIS", "Taux déc° bouteille MOIS"),
                                      ("CUMUL_ANNEE", "Taux déc° CUMUL ANNEE"),
                                      ("12_MOIS_GLISSANT", "Taux déc° 12 MOIS GLISSANT")]):
        d = dc.get(per, {"taux_dc_pct": 99.0, "ecart_dc_btls": -500000})
        add_kpi_card(s3, 0.45, 1.35 + idx * 1.70, 3.6, 1.35, lbl,
                     f"{d['taux_dc_pct']:.0f}%", f"Écart D/C : {fmt_int(d['ecart_dc_btls'])} btls",
                     bg_color=STAR_LIGHT_BLUE)

    # Colonne 2 : Suivi Ruptures
    rup_ag = kpis["rup_ag"]
    rup_rows = [[r["code_agence"], f"{r['rupture_pv_hl']:,.1f}".replace(",", " "), f"{r['taux_rupture_hecto_pct']:.1f}%"]
                for _, r in rup_ag.iterrows()]
    add_styled_table(s3, 4.45, 1.35, 4.0, 3.1,
                     ["Agence Rupture", "Rupture PV (hl)", "% Rup Hecto"],
                     rup_rows, col_widths=[1.5, 1.3, 1.2], font_size=9.5)

    rup_sku = kpis["rup_sku"]
    sku_txt = "SKUs en tension :\n" + "\n".join([f"• {r['sku_id']} : {r['taux_rupture_hecto_pct']:.1f}% rupture" for _, r in rup_sku.iterrows()])
    tb_sku = s3.shapes.add_textbox(Inches(4.45), Inches(4.75), Inches(4.0), Inches(1.9))
    tf_s = tb_sku.text_frame
    tf_s.word_wrap = True
    p = tf_s.paragraphs[0]
    p.text = sku_txt
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = STAR_RED

    # Colonne 3 : Suivi Crédit
    cred = kpis["credit"]
    cred_headers = ["Indicateur Crédit"] + [str(int(a)) for a in cred["annee"].tolist()]
    cred_rows = [
        ["Encours Crédit (Ar)"] + [fmt_int(v) for v in cred["encours_credit_ar"]],
        ["Nb Clients Crédit"] + [f"{int(r['nb_clients_credit'])}/{int(r['univers_clients'])}" for _, r in cred.iterrows()],
        ["Durée moy. paiement"] + [f"{int(v)} j" for v in cred["duree_moy_paiement_j"]],
        ["Valeur moy. crédit"] + [fmt_int(v) for v in cred["valeur_moy_credit_ar"]],
        ["% Poids CA"] + [f"{v:.0f}%" for v in cred["poids_ca_pct"]],
        ["Hecto à crédit"] + [fmt_int(v) for v in cred["hecto_a_credit"]],
        ["% Poids Hecto"] + [f"{v:.0f}%" for v in cred["poids_hecto_pct"]],
    ]
    add_styled_table(s3, 8.75, 1.35, 4.25, 4.8, cred_headers, cred_rows,
                     col_widths=[1.65, 0.87, 0.87, 0.86], font_size=8.5)

    # --- SLIDE 4 : TF Marketing – Trade Marketing ---
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s4, "TF Marketing – Trade Marketing", f"Campagnes & Visibilité marques — {mois_label}")
    tf_slots = [
        ("tf_thb", "TF THB", "Activation Foot ny Fiarahana • Visibilité CHR & Épi-bars"),
        ("tf_woco", "TF WOCO / BOOSTER", "Campagne digitale & PLV points de vente Modern Trade"),
        ("tf_beaufort", "TF BEAUFORT", "Bannières & animations dégustation CHR premium"),
    ]
    for i, (key, brand, desc) in enumerate(tf_slots):
        img_p = get_uploaded_media(key)
        if img_p:
            s4.shapes.add_picture(img_p[0], Inches(0.55 + i * 4.2), Inches(1.55), width=Inches(3.8), height=Inches(4.1))
            tb_b = s4.shapes.add_textbox(Inches(0.55 + i * 4.2), Inches(5.75), Inches(3.8), Inches(0.45))
            pb = tb_b.text_frame.paragraphs[0]
            pb.text = brand
            pb.alignment = PP_ALIGN.CENTER
            pb.font.size = Pt(13)
            pb.font.bold = True
            pb.font.color.rgb = DARK_TEXT
        else:
            add_kpi_card(s4, 0.55 + i * 4.2, 1.8, 3.8, 4.2, brand, "CAMPAGNE ACTIVE", desc, border_color=STAR_RED)

    # --- SLIDE 5 : Événements semaine passée ---
    s5 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s5, "Événements semaine passée", "Synthèse des activations terrain & événements partenaires")
    ev_imgs = get_uploaded_media("events")
    if ev_imgs:
        for idx, p_img in enumerate(ev_imgs[:4]):
            col_i, row_i = idx % 2, idx // 2
            s5.shapes.add_picture(p_img, Inches(0.55 + col_i * 6.2), Inches(1.35 + row_i * 2.8), width=Inches(5.9), height=Inches(2.6))
    else:
        add_kpi_card(s5, 0.6, 1.6, 5.8, 4.5, "ÉVÉNEMENTS GRAND PUBLIC", "Animations Régionales",
                     "Déploiement podiums & sonorisation sur axes stratégiques (Tanà, Tamatave, Majunga).", border_color=STAR_GREEN)
        add_kpi_card(s5, 6.8, 1.6, 5.8, 4.5, "ACTIVATIONS RÉSEAU", "Tournées Mixtes MV / CS",
                     "Accompagnement terrain sur l'ouverture de nouveaux PDV et récupération emballages.", border_color=STAR_BLUE)

    # --- SLIDE 6 : DIVERS ---
    s6 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s6, "DIVERS & Points d'attention", "Suivi transversal Export, Lancements & Congés Équipes")
    tb_div = s6.shapes.add_textbox(Inches(0.6), Inches(1.4), Inches(11.8), Inches(5.2))
    tf_d = tb_div.text_frame
    tf_d.word_wrap = True
    items_div = [
        "Export : Suivi conformité QSHSSE & expéditions fûts vers La Réunion / Comores",
        "Lancements : Caprice Citron & formats CAN — suivi disponibilité stock agences Sud",
        "Congés & Intérims DRV / Managers : Planning validé sans rupture d'encadrement terrain",
        "e-Leader : Poursuite du déploiement des licences sur les DS actifs",
    ]
    for idx, txt in enumerate(items_div):
        p = tf_d.paragraphs[0] if idx == 0 else tf_d.add_paragraph()
        p.text = f"•  {txt}"
        p.font.size = Pt(15)
        p.font.color.rgb = DARK_TEXT
        p.space_after = Pt(14)

    # --- SLIDE 7 : Perspectives M+1 ---
    s7 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s7, "Perspectives & Objectifs Mois Suivant", "Priorités d'exécution commerciale et cibles volume")
    add_kpi_card(s7, 0.7, 1.8, 3.7, 2.5, "TARGET VOLUME M+1", f"{fmt_int(h['bu_total'] * 1.08)} hl", "Objectif commercial consolidé")
    add_kpi_card(s7, 4.8, 1.8, 3.7, 2.5, "CADENCE REQUISE", f"{fmt_int(h['pdr_jour'] * 1.08)} hl/j", "Base jours ouvrés M+1")
    add_kpi_card(s7, 8.9, 1.8, 3.7, 2.5, "FOCUS DÉCONSIGNATION", "100% D/C", "Poursuite plan d'action 1=1")

    if not out_path:
        out_path = os.path.join(OUTPUT_DIR, f"CODIR_Revue_Hebdo_{ref_date}.pptx")
    prs.save(out_path)
    return out_path

# ============================================================================
# SECTION : generate_cocor.py
# ============================================================================
# Générateur du rapport COCOR DCM (17 slides).


def fmt_int(v):
    return f"{int(round(v)):,}".replace(",", " ")


def _add_dc_styled_table(slide, left, top, width, height, df_dc, font_size=7.5):
    headers = ["Agence", "Taux D/C", "Ecart D/C"]
    rows = []
    for _, r in df_dc.head(16).iterrows():
        rows.append([
            str(r["agence"]),
            f"{float(r['taux_dc_pct']):.1f}%",
            f"{int(round(r['ecart_dc_btls'])):+,}".replace(",", " "),
        ])
    if not rows:
        rows = [["Aucune donnée", "-", "-"]]

    tbl_shape = slide.shapes.add_table(len(rows) + 1, 3, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = tbl_shape.table
    col_w = [width * 0.50, width * 0.23, width * 0.27]
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)

    for ci, h_txt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = STAR_RED
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = h_txt
        p.font.name = "Calibri"
        p.font.size = Pt(font_size + 0.5)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.RIGHT

    for ri, r_vals in enumerate(rows, start=1):
        try:
            tx_val = float(r_vals[1].replace("%", "").replace(",", "."))
        except Exception:
            tx_val = 100.0
        is_ok = tx_val >= 98.0
        for ci, val in enumerate(r_vals):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            if ci == 1:
                cell.fill.fore_color.rgb = KPI_GREEN_SOFT if is_ok else KPI_RED_SOFT
            else:
                cell.fill.fore_color.rgb = WHITE if ri % 2 == 1 else LIGHT_BG
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.name = "Calibri"
            p.font.size = Pt(font_size)
            p.font.bold = (ci == 1)
            if ci == 1:
                p.font.color.rgb = STAR_GREEN if is_ok else STAR_DARK_RED
            elif ci == 2 and val.startswith("-"):
                p.font.color.rgb = STAR_DARK_RED
            else:
                p.font.color.rgb = DARK_TEXT
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.RIGHT


def build_cocor(kpis, ref_date="2026-12-05", out_path=None):
    prs = new_presentation()
    cd = kpis["countdown"]
    cocor_dt = cd.get("cocor_ref_date", ref_date)

    # --- SLIDE 1 : Couverture (Titre + Logo STAR) ---
    add_star_cover(prs, "COCOR\nDIRECTION COMMERCIALE", f"{cocor_dt}")

    # --- SLIDE 2 : Situation Vente (Compte à Rebours Volume — design CODIR STAR) ---
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(
        s1,
        f"Situation Vente : Compte à Rebours Volume — Objectif {fmt_int(cd['obj_annuel'])} HL",
        f"Cumul réalisé au {cocor_dt} | Cap Décembre : {fmt_int(cd['obj_mois'])} HL | Base {cd['total_j']} jours prévus",
    )
    add_kpi_card(
        s1, 0.4, 1.35, 2.95, 2.35,
        "COMPTE À REBOURS",
        f"{cd['reste_j']} j. à travailler",
        f"{cd['trav']} / {cd['total_j']} j travaillés en Décembre",
        border_color=STAR_BLUE,
        label_size=11.5, value_size=24, detail_size=11,
    )
    add_kpi_card(
        s1, 3.55, 1.35, 3.05, 2.35,
        f"CUMUL RÉALISÉ À DATE ({cd['pct_annuel']*100:.2f}%)",
        f"{fmt_int(cd['cumul_real'])} HL",
        f"Reste à faire (Annuel) : {fmt_int(cd['reste_annuel'])} HL",
        border_color=STAR_GREEN,
        label_size=11.5, value_size=24, detail_size=11,
    )
    ecart_cad = cd.get("pace_diff", cd["moy_mois"] - cd.get("cadence_req", cd["cadence_mois_req"]))
    add_kpi_card(
        s1, 6.80, 1.35, 3.05, 2.35,
        f"CADENCE REQUISE (vs {cd['obj_annuel']/1e6:.1f} MHL)",
        f"{fmt_int(cd.get('cadence_req', cd['cadence_mois_req']))} HL/j",
        f"Moyenne Déc. ({cd['trav']} j.) : {fmt_int(cd['moy_mois'])} HL/j ({ecart_cad:+,.0f} HL/j)".replace(",", " "),
        border_color=STAR_RED,
        label_size=11.5, value_size=24, detail_size=11,
    )
    add_kpi_card(
        s1, 10.05, 1.35, 2.90, 2.35,
        f"CAP DÉCEMBRE ({cd['pct_mois']*100:.2f}%)",
        f"{fmt_int(cd['real_mois'])} HL",
        f"Cible : {fmt_int(cd['obj_mois'])} HL | Req : {fmt_int(cd['cadence_mois_req'])} HL/j",
        border_color=STAR_BLUE,
        label_size=11.5, value_size=24, detail_size=11,
    )

    add_kpi_card(
        s1, 0.4, 4.10, 6.15, 2.55,
        "ATTERRISSAGE PROJETÉ (CAP DÉCEMBRE)",
        f"{fmt_int(cd['atterrissage'])} HL",
        f"Écart vs Objectif R2 ({fmt_int(cd['obj_annuel'])} HL) : {cd['atterrissage'] - cd['obj_annuel']:+,.0f} HL".replace(",", " "),
        bg_color=KPI_GREEN_SOFT if cd["atterrissage"] >= cd["obj_annuel"] else KPI_RED_SOFT,
        border_color=STAR_GREEN if cd["atterrissage"] >= cd["obj_annuel"] else STAR_RED,
        label_size=13, value_size=28, detail_size=12.5,
    )
    add_kpi_card(
        s1, 6.80, 4.10, 6.15, 2.55,
        "ATTERRISSAGE PV SEM (PROJETÉ FIN D'ANNÉE)",
        f"{fmt_int(cd.get('proj_fin_annee', cd['atterrissage']))} HL",
        f"Reste Décembre : {fmt_int(cd['reste_mois'])} HL sur {cd['reste_j']} j. à travailler",
        bg_color=LIGHT_BG,
        border_color=STAR_BLUE,
        label_size=13, value_size=28, detail_size=12.5,
    )

    # --- SLIDE 2 : Situation MIX / Segment (3 barres + tableau + commentaire) ---
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(
        s2,
        "Situation MIX / Segment : Réel à Date vs Mix Objectif R2 26",
        "Mix Réalisé à Date (Cumul), Mix Objectif R2 26 (Cible) et Mix Projeté Fin d'Année",
    )
    df_mix = kpis["df_mix"]
    mix_img = plot_mix_bars(df_mix, filename="cocor_mix_bars.png")
    s2.shapes.add_picture(mix_img, Inches(0.35), Inches(1.12), width=Inches(8.55))

    # Encart commentaire dynamique à droite du graphique
    cad_r2_tot = df_mix["Cadence (HL/j)"].sum()
    add_kpi_card(
        s2, 9.05, 1.18, 3.90, 2.45,
        "LECTURE EXÉCUTIVE MIX & CADENCE",
        f"{fmt_int(cd.get('proj_fin_annee', cd['atterrissage']))} HL proj.",
        f"Priorité sur les {cd['reste_j']} derniers jours ouvrés : tenir {fmt_int(cad_r2_tot)} HL/j (R2) et {fmt_int(cd['cadence_mois_req'])} HL/j (Cap Déc.) sur Bières & BG.",
        bg_color=LIGHT_BG,
        border_color=STAR_RED,
    )

    mix_rows = []
    for seg, r in df_mix.iterrows():
        mix_rows.append([
            seg,
            fmt_int(r["Réalisé Cumul"]),
            f"{r['Mix Réel %']*100:.2f}%",
            f"{r['Mix Obj R2 %']*100:.2f}%",
            f"{r['Écart Mix (pts)']:+.2f}",
            fmt_int(r["Obj Annuel R2"]),
            fmt_int(r["Reste Annuel"]),
            fmt_int(r["Réalisé Déc"]) if "Réalisé Déc" in r else "-",
            fmt_int(r["Cible Déc R2"]) if "Cible Déc R2" in r else "-",
            fmt_int(r["Reste Déc"]) if "Reste Déc" in r else "-",
            f"{r['Cadence (HL/j)']:,.1f}".replace(",", " "),
        ])
    mix_rows.append([
        "Total",
        fmt_int(df_mix["Réalisé Cumul"].sum()),
        "100.00%",
        f"{df_mix['Mix Obj R2 %'].sum()*100:.2f}%",
        "—",
        fmt_int(df_mix["Obj Annuel R2"].sum()),
        fmt_int(df_mix["Reste Annuel"].sum()),
        fmt_int(df_mix["Réalisé Déc"].sum()) if "Réalisé Déc" in df_mix.columns else "-",
        fmt_int(df_mix["Cible Déc R2"].sum()) if "Cible Déc R2" in df_mix.columns else "-",
        fmt_int(df_mix["Reste Déc"].sum()) if "Reste Déc" in df_mix.columns else "-",
        f"{cad_r2_tot:,.1f}".replace(",", " "),
    ])
    add_styled_table(
        s2, 0.35, 3.82, 12.60, 3.05,
        ["Segment", "Réal Cumul", "Mix Réel", "Mix R2", "Écart pts", "Obj Ann. R2", "Reste Ann.", "Réal Déc.", "Cible Déc.", "Reste Déc.", "Cad. HL/j"],
        mix_rows,
        col_widths=[1.25, 1.15, 0.95, 0.95, 0.90, 1.20, 1.15, 1.10, 1.15, 1.15, 1.65],
        font_size=8.0,
        pct_cols={4},
    )

    # --- SLIDES 14 à 17 : 4 dernières slides Déconsignation (Design CODIR STAR) ---
    dc_slides = kpis["dc_slides"]
    dc_dates = dc_slides["dc_dates"]
    d3 = dc_dates[-1]

    # Slide 14 : Global (MOIS | CUMUL ANNEE | 12 MOIS GLISSANT à date_sit_3)
    sl14 = prs.slides.add_slide(prs.slide_layouts[6])
    g_12m_tx, _, _ = dc_slides["global"]["12_MOIS_GLISSANT"]
    add_star_header(
        sl14,
        f"Déconsignation 12 mois glissant : Tendance à {g_12m_tx:.0f}% sur la semaine",
        f"Situation arrêtée au {dc_slides.get('global_ref_date', ref_date)} — MOIS vs CUMUL ANNÉE vs 12 MOIS GLISSANT",
    )
    for col_i, (per_k, per_lbl) in enumerate([("MOIS", "MOIS"), ("CUMUL_ANNEE", "CUMUL ANNÉE"), ("12_MOIS_GLISSANT", "12 MOIS GLISSANT")]):
        tx, ec, df_tbl = dc_slides["global"][per_k]
        x_left = 0.35 + col_i * 4.25
        add_kpi_card(
            sl14, x_left, 1.20, 4.05, 1.05,
            f"TAUX DÉC° BOUTEILLE {per_lbl}",
            f"{tx:.1f}%",
            f"Écart D/C : {ec:+,} btls".replace(",", " "),
            bg_color=KPI_GREEN_SOFT if tx >= 98 else KPI_RED_SOFT,
            border_color=STAR_GREEN if tx >= 98 else STAR_RED,
        )
        _add_dc_styled_table(sl14, x_left, 2.35, 4.05, 4.45, df_tbl, font_size=7.5)

    # Slides 15 à 17 : Brunes 50, Verte 33, 65 Verte sur les 3 dates configurées
    emb_specs = [
        ("Brune 50", "Déconsignation : Brunes 50", "Action 1=1 en national"),
        ("Verte 33", "Déconsignation : Verte 33", "Action 1=1 sur AG01 et AG11"),
        ("65 Verte", "Déconsignation : 65 Verte", "Action 1=1 sur TMV"),
    ]
    for emb_key, emb_title, emb_action in emb_specs:
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        info = dc_slides["emballages"][emb_key]
        mois_ec = info["mois_ecart"]
        add_star_header(
            sl,
            f"{emb_title} : {mois_ec:+,} btls en écart sur ce mois".replace(",", " "),
            f"{emb_action} | Comparatif 12 mois glissants aux {dc_dates[0]}, {dc_dates[1]} et {dc_dates[2]}",
        )
        for col_i, dt_s in enumerate(dc_dates):
            tx, ec, df_tbl = info["dates"][dt_s]
            x_left = 0.35 + col_i * 4.25
            add_kpi_card(
                sl, x_left, 1.20, 4.05, 1.05,
                f"SITUATION AU {dt_s} (12M GLISSANT)",
                f"{tx:.1f}%",
                f"Écart D/C : {ec:+,} btls".replace(",", " "),
                bg_color=KPI_GREEN_SOFT if tx >= 98 else KPI_RED_SOFT,
                border_color=STAR_GREEN if tx >= 98 else STAR_RED,
            )
            _add_dc_styled_table(sl, x_left, 2.35, 4.05, 4.45, df_tbl, font_size=7.5)

    if not out_path:
        out_path = os.path.join(OUTPUT_DIR, f"COCOR_DCM_{ref_date}.pptx")
    prs.save(out_path)
    return out_path

# ============================================================================
# SECTION : generate_mensuel.py
# ============================================================================
# Générateur du rapport Reporting DCM Mensuel (28 slides).


def fmt_int(v):
    return f"{int(round(v)):,}".replace(",", " ")


def fmt_pct(v):
    sign = "+" if v > 0 else ""
    return f"{sign}{v*100:.0f}%"


def build_mensuel(kpis_m, kpis_codir, ref_date="2026-11-30", out_path=None):
    prs = new_presentation()
    mois_str = ref_date[:7]

    # --- SLIDE 1 : Couverture ---
    add_star_cover(prs, "DIRECTION\nCOMMERCIALE", f"Rapport d'activités — {mois_str}")

    # --- SLIDE 2 : Historique Long Terme (1993-2026) ---
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    last_val = kpis_m["hist_m"]["volume_total_hl"].iloc[-1]
    add_star_header(s2, f"{mois_str} : {fmt_int(last_val)} hl", active_tab="RESULTATS")
    img_h = plot_historique_1993_2026(kpis_m["hist_m"])
    s2.shapes.add_picture(img_h, Inches(0.4), Inches(1.15), width=Inches(12.4))
    tb = s2.shapes.add_textbox(Inches(0.5), Inches(5.75), Inches(12.2), Inches(1.2))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, txt in enumerate([
        "• Belle résistance face à un mois exigeant, avec un Target commercial proche du record historique.",
        "• Cap sur l'objectif annuel consolidé (4 300 000 hl) pleinement à portée.",
        "• Cadence des Managers de Ventes en progression : potentiel à exploiter sur les référencements journaliers."
    ]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = txt
        p.font.size = Pt(11)

    # --- SLIDE 3 : Vue Globale Mois & Cumul Année par Segment ---
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    seg_m = kpis_m["seg_mois"]
    tot_m = seg_m["Réel"].sum()
    add_star_header(s3, f"Mois à {fmt_int(tot_m)} hl", active_tab="OVERVIEW")
    rows_s3 = []
    for seg, r in seg_m.iterrows():
        rows_s3.append([seg, fmt_int(r["Réel"]), fmt_int(r["A-1"]), fmt_pct(r["% A-1"]),
                        fmt_int(r["Budget"]), fmt_pct(r["% Bud"]), fmt_int(r["A-2"]), fmt_pct(r["% A-2"])])
    rows_s3.append(["TOTAL", fmt_int(tot_m), fmt_int(seg_m["A-1"].sum()),
                    fmt_pct((tot_m - seg_m["A-1"].sum()) / max(seg_m["A-1"].sum(), 1)),
                    fmt_int(seg_m["Budget"].sum()), fmt_pct((tot_m - seg_m["Budget"].sum()) / max(seg_m["Budget"].sum(), 1)),
                    fmt_int(seg_m["A-2"].sum()), fmt_pct((tot_m - seg_m["A-2"].sum()) / max(seg_m["A-2"].sum(), 1))])
    add_styled_table(s3, 0.35, 1.25, 6.7, 3.2,
                     ["Segment (Mois)", "Réel", "A-1", "% A-1", "Budget", "% Bud", "A-2", "% A-2"],
                     rows_s3, col_widths=[1.2, 0.85, 0.85, 0.65, 0.85, 0.65, 0.85, 0.80], font_size=8.5, pct_cols={3, 5, 7})

    seg_y = kpis_m["seg_ytd"]
    rows_y = [[seg, fmt_int(r["Réel"]), fmt_int(r["A-1"]), fmt_pct(r["% A-1"]),
               fmt_int(r["Budget"]), fmt_pct(r["% Bud"])] for seg, r in seg_y.iterrows()]
    add_styled_table(s3, 0.35, 4.65, 6.7, 2.3,
                     ["Segment (Cumul YTD)", "Réel YTD", "A-1 YTD", "% A-1", "Budget YTD", "% Bud"],
                     rows_y, col_widths=[1.5, 1.15, 1.15, 0.85, 1.15, 0.90], font_size=8.5, pct_cols={3, 5})

    img_d = plot_ventes_journalieres(kpis_m["v_daily"])
    s3.shapes.add_picture(img_d, Inches(7.2), Inches(1.4), width=Inches(5.8))

    # --- SLIDE 4 : Performance par Marques & Segments ---
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s4, "Marques : Performance détaillée par Segment", active_tab="OVERVIEW")
    mq = kpis_m["marque_mois"].reset_index()
    rows_s4 = [[r["segment"], r["marque"], fmt_int(r["Réel"]), fmt_int(r["A-1"]),
                fmt_int(r["Ecart A-1"]), fmt_pct(r["% A-1"]), fmt_int(r["A-2"])]
               for _, r in mq.head(15).iterrows()]
    add_styled_table(s4, 0.35, 1.2, 9.2, 5.7,
                     ["Segment", "Marque", "Réel", "A-1", "Écart A-1", "% A-1", "A-2"],
                     rows_s4, col_widths=[1.5, 1.8, 1.2, 1.2, 1.2, 1.0, 1.3], font_size=8.5, pct_cols={5})
    add_kpi_card(s4, 9.75, 1.5, 3.2, 4.5, "FAITS MARQUANTS MARQUES", "THB & Caprice",
                 "• Progression portée par THB et Cristalline\n• Reprise solide sur Eau Vive\n• Alcomix Divers & Vin en retrait", border_color=STAR_RED)

    # --- SLIDE 5 : Écart Mensuel Glissant ---
    s5 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s5, "Avance portée par THB, Caprice & Cristalline", active_tab="RESULTATS")
    rows_s5 = [[r["segment"], r["marque"], fmt_int(r["Ecart A-1"]), fmt_pct(r["% A-1"])] for _, r in mq.iterrows()]
    add_styled_table(s5, 0.4, 1.25, 12.5, 5.6,
                     ["Segment", "Marque", "Écart vs A-1 (hl)", "Évolution % A-1"],
                     rows_s5[:16], col_widths=[2.5, 3.5, 3.2, 3.3], font_size=9.0, pct_cols={3})

    # --- SLIDE 6 : Performance par Agences & Régions ---
    s6 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s6, "Performance par Agences & Régions (DRV)", active_tab="OVERVIEW")
    ag_m = kpis_m["ag_mois"]
    rows_s6 = [[ag, fmt_int(r["Réel"]), fmt_int(r["A-1"]), fmt_int(r["Ecart A-1"]),
                fmt_pct(r["% A-1"]), fmt_int(r["Budget"]), fmt_pct(r["% Bud"])]
               for ag, r in ag_m.iterrows()]
    add_styled_table(s6, 0.35, 1.2, 9.2, 5.7,
                     ["Agence", "Réel", "A-1", "Écart A-1", "% A-1", "Budget", "% Bud"],
                     rows_s6, col_widths=[1.4, 1.3, 1.3, 1.3, 1.1, 1.4, 1.4], font_size=8.0, pct_cols={4, 6})
    add_kpi_card(s6, 9.75, 1.5, 3.2, 4.5, "TOP AGENCES", "Ihosy / Fianar / Ambanja",
                 "Forte dynamique sur les régions Sud et Nord ce mois-ci.", border_color=STAR_GREEN)

    # --- SLIDE 7 : Modern Trade & Canaux Spéciaux ---
    s7 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s7, "Modern Trade & Canaux Spéciaux", active_tab="RESULTATS")
    can = kpis_m["canal_m"].reset_index()
    rows_s7 = [[r["canal_macro"], r["nom_client_enseigne"], fmt_int(r["HL N"]), fmt_int(r["Cols N"]),
                fmt_int(r["HL N-1"]), fmt_pct(r["Evol N-1"]), fmt_pct(r["Evol N-2"])]
               for _, r in can[can["canal_macro"] != "Traditionnel"].head(15).iterrows()]
    add_styled_table(s7, 0.35, 1.25, 12.6, 5.6,
                     ["Canal", "Enseigne / Client", "HL N", "Cols N", "HL N-1", "Evol N-1", "Evol N-2"],
                     rows_s7, col_widths=[1.6, 3.5, 1.4, 1.6, 1.4, 1.5, 1.6], font_size=8.5, pct_cols={5, 6})

    # --- SLIDE 8 : Performance Managers des Ventes (MV) ---
    s8 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s8, "Performance des Managers des Ventes (MV)", active_tab="OVERVIEW")
    mv = kpis_m["mv_ecart"]
    mv_rows = [[r["matricule"], r["nom_complet"], "JpM" if r["est_jpm"] else "Non JpM",
                r["code_agence"], fmt_int(r.get("1-BIERES", 0)), fmt_int(r.get("2-BG", 0)), fmt_int(r.get("4-EAUX", 0))]
               for _, r in mv.iterrows()]
    add_styled_table(s8, 0.4, 1.3, 12.5, 5.4,
                     ["Matricule", "Manager", "Statut", "Agence", "Écart Bières", "Écart BG", "Écart Eaux"],
                     mv_rows, col_widths=[1.5, 3.2, 1.2, 1.4, 1.7, 1.7, 1.8], font_size=9.5)

    # --- SLIDE 9 : Route to Market ---
    s9 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s9, "ROUTE TO MARKET — Les chiffres du mois", active_tab="ACTIVITES COMMERCIALES")
    add_kpi_card(s9, 0.4, 1.3, 2.9, 1.7, "VOLUME GLOBAL", f"{fmt_int(tot_m)} hl", "Volume total du mois")
    add_kpi_card(s9, 3.55, 1.3, 2.9, 1.7, "DISTRIBUTION NUMÉRIQUE", "100%", "305 / 305 distributeurs")
    add_kpi_card(s9, 6.70, 1.3, 2.9, 1.7, "DÉCONSIGNATION MOIS", "98%", "Plan d'action 1=1 actif")
    add_kpi_card(s9, 9.85, 1.3, 2.9, 1.7, "RÉPARTITION CANAL", "94,8% Trad", "5,2% Modern Trade")
    add_kpi_card(s9, 0.4, 3.4, 6.0, 1.8, "CADENCE AMONT (MV)", "7 DS × 18 réf × 83 hl", "Standard : 6 DS × 20 réf × 50 hl")
    add_kpi_card(s9, 6.75, 3.4, 6.0, 1.8, "CADENCE AVAL (CS)", "20 Mag × 13 réf × 210 cols", "Standard : 25 Mag × 10 réf × 150 cols")
    add_kpi_card(s9, 0.4, 5.45, 12.35, 1.3, "ACTIVATION e-Leader", "105 DS actifs sur e-Leader / 144 inscrits", "13 nouvelles licences déployées ce mois")

    # --- SLIDE 10 : Déconsignation Focus ---
    s10 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s10, "Déconsignation : Focus Brune 50, 65 Verte & 33 Verte", active_tab="RESULTATS")
    dc_s = kpis_codir["dc_summary"]
    for idx, (per, lbl) in enumerate([("MOIS", "Taux D/C MOIS"), ("CUMUL_ANNEE", "Taux D/C CUMUL"), ("12_MOIS_GLISSANT", "Taux D/C 12M GLISSANTS")]):
        d = dc_s.get(per, {"taux_dc_pct": 98.0, "ecart_dc_btls": -500000})
        add_kpi_card(s10, 0.5 + idx * 4.2, 1.5, 3.8, 2.2, lbl, f"{d['taux_dc_pct']:.1f}%",
                     f"Écart : {fmt_int(d['ecart_dc_btls'])} btls", bg_color=STAR_LIGHT_BLUE)
    add_kpi_card(s10, 0.5, 4.1, 12.2, 2.4, "PLAN D'ACTION 1=1", "Suivi systématique de conformité",
                 "• 1=1 en national sur Brune 50\n• 1=1 à TMV sur la 33 Verte\n• 1=1 en AG11 et AG01 sur 65 Verte\n• Ouverture des crédits sur 186 DS")

    # --- SLIDES 11 & 12 : Performance MV & CS ---
    for sl_idx, (titre, desc) in enumerate([
        ("Performance des Managers des Ventes (Courbes)", "Réalisation/j par MV : 7 DS × 18 références × 83 hl (Standard : 6 DS × 20 réf × 50 hl)"),
        ("Performance des Chefs de Secteur (CS)", "Discipline opérationnelle : 26 PDV × 13 références × 210 cols (Objectif : 25 Mag × 12 réf × 208 cols)"),
    ], start=11):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        add_star_header(sl, titre, desc, active_tab="RESULTATS")
        add_kpi_card(sl, 0.5, 1.8, 3.8, 4.2, "CLIENTS ACTIFS / VENDEUR", "7 DS/j" if sl_idx == 11 else "26 PDV/j", "Suivi journalier couverture")
        add_kpi_card(sl, 4.7, 1.8, 3.8, 4.2, "RÉFÉRENCES ACTIVÉES", "18 réf" if sl_idx == 11 else "13 réf", "Moyenne par client activé")
        add_kpi_card(sl, 8.9, 1.8, 3.8, 4.2, "VOLUME MOYEN (QA/NA)", "83 hl" if sl_idx == 11 else "210 cols", "Surperformance vs standard")

    # --- SLIDE 13 : Stock Moyen Cageots ---
    s13 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s13, "Stock Moyen Cageots & Couverture", active_tab="RESULTATS")
    img_cg = plot_stock_cageots(kpis_m["st_cage"])
    s13.shapes.add_picture(img_cg, Inches(0.5), Inches(1.4), width=Inches(12.2))
    add_kpi_card(s13, 0.5, 5.4, 12.2, 1.3, "ANALYSE STOCK CAGEOTS",
                 f"Stock moyen : {fmt_int(kpis_m['st_cage']['stock_cageots'].mean())} cageots",
                 "Standard cible : 3 000 cageots — Vigilance sur la rotation en fin de mois")

    # --- SLIDE 14 : Activations et Animations Circuit Moderne ---
    s14 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s14, "100% des animations prévues réalisées — Circuit Moderne", active_tab="ACTIVITES COMMERCIALES")
    anim = kpis_m["anim"]
    anim_rows = [[r["circuit"], r["operation"], str(int(r["nb_anim"])), fmt_int(r["ventes_hl"]),
                  fmt_int(r["objectif_hl"]), f"{r['ventes_hl']/max(r['objectif_hl'],1)*100:.0f}%", r["commentaire"]]
                 for _, r in anim.iterrows()]
    anim_imgs = get_uploaded_media("anim_photos")
    if anim_imgs:
        add_styled_table(s14, 0.4, 1.3, 8.6, 4.5,
                     ["Circuit", "Opération", "Anim", "Ventes", "Objectif", "Taux", "Commentaires"],
                     anim_rows, col_widths=[1.0, 1.8, 0.8, 1.2, 1.2, 0.9, 5.6], font_size=9.0)

    # --- SLIDE 15 : Peintures Murales ---
    s15 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s15, f"Peintures Murales : +{int(kpis_m['peintures']['pdv_realises'].sum())} PDV réalisés", active_tab="ACTIVITES COMMERCIALES")
    img_pm = plot_peintures_murales(kpis_m["peintures"])
    s15.shapes.add_picture(img_pm, Inches(0.4), Inches(1.4), width=Inches(7.0))
    p_rows = [[r["code_agence"], str(int(r["pdv_realises"])), fmt_int(r["m2_realises"]),
               str(int(r["pdv_travaux_en_cours"])), str(int(r["pdv_bc_en_cours"]))]
              for _, r in kpis_m["peintures"].iterrows()]
    pm_imgs = get_uploaded_media("peintures_photos")
    if pm_imgs:
        for idx, p_img in enumerate(pm_imgs[:2]):
            s15.shapes.add_picture(p_img, Inches(7.6 + idx * 2.7), Inches(4.65), width=Inches(2.55), height=Inches(2.15))
    add_styled_table(s15, 7.6, 1.4, 5.3, 3.0,
                     ["Agence", "PDV", "m²", "Travaux", "BC en cours"],
                     p_rows, col_widths=[1.2, 0.9, 1.1, 1.0, 1.1], font_size=9.0)

    # --- SLIDE 16 : Gestion Parc Froid (RAF) ---
    s16 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s16, "Gestion Parc Froid (RAF) — Situation & Déploiement", active_tab="ACTIVITES COMMERCIALES")
    raf_rows = [[r["categorie"], r["realise"], r["prochaines_etapes"], r["echeance"]]
                for _, r in kpis_m["raf"].iterrows()]
    raf_imgs = get_uploaded_media("raf_photos")
    if raf_imgs:
        add_styled_table(s16, 0.4, 1.4, 8.6, 4.8,
                     ["Sujet", "Réalisé", "Prochaines étapes", "Échéance"],
                     raf_rows, col_widths=[2.5, 3.5, 4.7, 1.8], font_size=9.5)

    # --- SLIDES 17 à 19 : Lancements Produits (XXL Can, Woco Can, BBA Can) ---
    dn_all = kpis_m["dn_all"]
    for sku, label in [("XXL33C", "LANCEMENT : XXL Can"), ("WOCO33C", "LANCEMENT : Woco Can"), ("BBA35", "LANCEMENT : BBA Can")]:
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        add_star_header(sl, label, "Suivi DN par typologie et évolution hebdomadaire QA/NA", active_tab="ACTIVITES COMMERCIALES")
        sub = dn_all[dn_all["sku_id"] == sku]
        last_s = sub["semaine_iso"].max()
        sub_l = sub[sub["semaine_iso"] == last_s]
        l_rows = [[r["typologie_pdv"], fmt_int(r["univers_total"]), fmt_int(r["cumul_clients_distincts"]),
                   f"{r['dn_reelle_pct']:.0f}%", f"{r['taux_regularite_reachat_pct']:.0f}%", fmt_int(r["volume_hl"])]
                  for _, r in sub_l.iterrows()]
        add_styled_table(sl, 0.4, 1.4, 12.5, 4.8,
                         ["Typologie", "Univers", "Clients Actifs", "DN %", "Tx Réachat", "Volume (HL)"],
                         l_rows, col_widths=[2.5, 2.0, 2.0, 2.0, 2.0, 2.0], font_size=9.5)

    # --- SLIDE 20 : Croissance par Circuit & Agence ---
    s20 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s20, "Croissance par Circuit & Agence (Trad vs Modern)", active_tab="ACTIVITES COMMERCIALES")
    add_styled_table(s20, 0.4, 1.4, 12.5, 5.2,
                     ["Agence", "Réel (hl)", "A-1", "Écart A-1", "% A-1", "Budget", "% Budget"],
                     rows_s6[:14], col_widths=[1.9, 1.8, 1.8, 1.8, 1.6, 1.8, 1.8], font_size=9.0, pct_cols={4, 6})

    # --- SLIDE 21 : Tendance Utilisation e-Leader ---
    s21 = prs.slides.add_slide(prs.slide_layouts[6])
    add_star_header(s21, "Tendance utilisation e-Leader par les Distributeurs", active_tab="ACTIVITES COMMERCIALES")
    img_el = plot_eleader_tendance(kpis_m["eleader"])
    s21.shapes.add_picture(img_el, Inches(0.5), Inches(1.4), width=Inches(12.2))
    add_kpi_card(s21, 0.5, 5.3, 12.2, 1.3, "PLAN D'ACTION e-LEADER",
                 f"{int(kpis_m['eleader']['nb_ds_eleader_actifs'].iloc[-1])} DS actifs",
                 "Suivi hebdomadaire et relance d'utilisation sur les licences nouvellement déployées")

    # --- SLIDES 22 à 27 : Focus Canaux (GMS, CHR, SS, Collectivités, Export, Alternatif) ---
    canaux_focus = [
        ("GMS", "S1 GMS", "Focus Canal GMS : Toutes les enseignes en dynamique solide"),
        ("CHR", "D32 CHR Distributeur", "Performance des Distributeurs CHR"),
        ("Stations Services", "D60 Station Service", "Performance Stations Services (Jovena, Shell, Galana, Total)"),
        ("Collectivités", "C3 Collectivité", "Canal Collectivités"),
        ("Export", "Export", "Canal Export (La Réunion & Comores)"),
        ("Alternatif", "D13 Circuit Sélectif", "Canal Alternatif & Circuit Sélectif"),
    ]
    for titre_court, circ, titre_long in canaux_focus:
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        add_star_header(sl, titre_long, active_tab="ACTIVITES COMMERCIALES")
        sub_c = can[can["circuit"] == circ]
        c_rows = [[r["nom_client_enseigne"], fmt_int(r["HL N"]), fmt_int(r["HL N-1"]),
                   fmt_int(r["HL N"] - r["HL N-1"]), fmt_pct(r["Evol N-1"])]
                  for _, r in sub_c.iterrows()]
        if not c_rows:
            c_rows = [[titre_court, "0", "0", "0", "0%"]]
        add_styled_table(sl, 0.5, 1.5, 12.2, 4.5,
                         ["Client / Enseigne", "Ventes HL N", "Ventes HL N-1", "Écart", "Evol %"],
                         c_rows, col_widths=[4.2, 2.0, 2.0, 2.0, 2.0], font_size=10.0, pct_cols={4})

    # --- SLIDE 28 : Perspectives Mois Suivant ---
    s28 = prs.slides.add_slide(prs.slide_layouts[6])
    h = kpis_codir["header"]
    add_star_header(s28, "Perspectives Mois Suivant : Pilotage & Cibles", active_tab="PERSPECTIVES")
    add_kpi_card(s28, 0.5, 1.6, 3.8, 2.2, "EXTRAPOLATION FIN DE MOIS", f"{fmt_int(h['extrap_total'])} hl", f"vs A-1 : {fmt_pct(h['vs_a1'])}")
    add_kpi_card(s28, 4.7, 1.6, 3.8, 2.2, "BUDGET R0", f"{fmt_int(h['bu_total'])} hl", f"Extrap vs R0 : {fmt_pct(h['vs_bu'])}")
    add_kpi_card(s28, 8.9, 1.6, 3.8, 2.2, "PRIX MOYEN", f"{fmt_int(h['prix_moy'])} Ar/hl", "Consolidé toutes agences")
    add_kpi_card(s28, 0.5, 4.2, 12.2, 2.2, "FEUILLE DE ROUTE M+1", "Accélération Cadence & Maîtrise Ruptures",
                 "• Sécuriser les stocks Energy & Bières sur les agences Sud/Nord\n• Poursuivre le plan 1=1 déconsignation\n• Maximiser l'activation des nouveaux PDV")

    if not out_path:
        out_path = os.path.join(OUTPUT_DIR, f"Reporting_Mensuel_{mois_str}.pptx")
    prs.save(out_path)
    return out_path

# ============================================================================
# SECTION : STREAMLIT APP
# ============================================================================
# Application Streamlit — Cockpit & Générateur Automatisé de Reporting DCM STAR Madagascar.
# Lancement local : streamlit run app.py



st.set_page_config(
    page_title="STAR Madagascar — Reporting DCM",
    page_icon="⭐",
    layout="wide",
    initial_sidebar_state="expanded",
)


def ensure_data():
    db_path = os.path.join(DATA_DIR, "dcm_warehouse.db")
    if not os.path.exists(db_path):
        with st.spinner("Initialisation du Data Warehouse DCM (génération des données)..."):
            generate_all()


@st.cache_data(show_spinner=False)
def load_all_kpis(ref_date_str, cocor_key=None):
    cocor_params = None
    if cocor_key is not None:
        obj_ann, obj_dec, tot_j, mix_items, dc_dates = cocor_key[1:6]
        cocor_params = {
            "obj_annuel": obj_ann,
            "obj_dec": obj_dec,
            "total_j_dec": tot_j,
            "mix_obj_dict": dict(mix_items),
            "dc_dates": list(dc_dates),
        }
    engine = KPIEngine(ref_date=ref_date_str)
    return {
        "codir": engine.get_codir_kpis(),
        "cocor": engine.get_cocor_kpis(cocor_params=cocor_params),
        "mensuel": engine.get_mensuel_kpis(),
    }


def _read_png_bytes(path):
    with open(path, "rb") as f:
        return f.read()


@st.cache_data(show_spinner=False)
def load_cached_dashboard_charts(ref_date_str, cocor_key=None):
    kpis = load_all_kpis(ref_date_str, cocor_key=cocor_key)
    m = kpis["mensuel"]
    return {
        "st_mix": _read_png_bytes(plot_mix_bars(kpis["cocor"]["df_mix"], filename="st_mix.png", dark_mode=True)),
        "st_hist": _read_png_bytes(plot_historique_1993_2026(m["hist_m"], "st_hist.png", dark_mode=True)),
        "st_daily": _read_png_bytes(plot_ventes_journalieres(m["v_daily"], "st_daily.png", dark_mode=True)),
        "st_cage": _read_png_bytes(plot_stock_cageots(m["st_cage"], "st_cage.png", dark_mode=True)),
        "st_el": _read_png_bytes(plot_eleader_tendance(m["eleader"], "st_el.png", dark_mode=True)),
        "st_pm": _read_png_bytes(plot_peintures_murales(m["peintures"], "st_pm.png", dark_mode=True)),
    }


@st.cache_data(show_spinner=False)
def load_cached_dn_charts(ref_date_str, sel_sku, sel_typo, cocor_key=None):
    kpis = load_all_kpis(ref_date_str, cocor_key=cocor_key)
    dn_all = kpis["cocor"]["dn_all"]
    sub_dn = dn_all[(dn_all["sku_id"] == sel_sku) & (dn_all["typologie_pdv"] == sel_typo)].sort_values("semaine_iso")
    p_dn = plot_dn_combo(sub_dn, f"Volume & DN (%) — {sel_sku} ({sel_typo})", "st_dn.png", dark_mode=True)
    p_qa = plot_qana_line(sub_dn, f"QA / NA (cols) — {sel_sku} ({sel_typo})", "st_qana.png", dark_mode=True)
    return _read_png_bytes(p_dn), _read_png_bytes(p_qa)


def style_pct_df(df, pct_cols):
    def color_cell(val):
        if isinstance(val, (int, float)):
            if val > 0:
                return "background-color: rgba(16, 185, 129, 0.22); color: #4ADE80; font-weight: bold;"
            elif val < 0:
                return "background-color: rgba(227, 6, 19, 0.24); color: #F87171; font-weight: bold;"
        return ""
    fmt_dict = {c: "{:+.1%}" for c in pct_cols if c in df.columns}
    styler = df.style.format(fmt_dict, na_rep="-")
    for c in pct_cols:
        if c in df.columns:
            styler = styler.map(color_cell, subset=[c])
    return styler



ALL_TABLES = [
    "dim_temps", "dim_geographie", "dim_produit", "dim_canal_client", "dim_force_vente",
    "fact_ventes_journalieres", "fact_objectifs_sop", "fact_historique_mensuel",
    "fact_deconsignation", "fact_stocks_ruptures", "fact_credit_clients",
    "fact_dn_penetration", "fact_activites_eleader", "fact_activites_animations",
    "fact_activites_peintures", "fact_activites_parc_froid",
]


def get_uploaded_media(slot_key):
    """Retourne la liste des chemins d'images uploadées pour un slot donné."""
    slot_dir = os.path.join(UPLOADED_MEDIA_DIR, slot_key)
    if not os.path.exists(slot_dir):
        return []
    files = sorted([
        os.path.join(slot_dir, f) for f in os.listdir(slot_dir)
        if f.lower().endswith((".png", ".jpg", ".jpeg", ".webp"))
    ])
    return files


def save_uploaded_media(slot_key, uploaded_files):
    """Enregistre les images uploadées dans uploaded_media/<slot_key>/."""
    slot_dir = os.path.join(UPLOADED_MEDIA_DIR, slot_key)
    os.makedirs(slot_dir, exist_ok=True)
    for old in os.listdir(slot_dir):
        os.remove(os.path.join(slot_dir, old))
    saved = []
    for idx, uf in enumerate(uploaded_files):
        ext = os.path.splitext(uf.name)[1].lower() or ".png"
        dest = os.path.join(slot_dir, f"{slot_key}_{idx+1}{ext}")
        with open(dest, "wb") as f:
            f.write(uf.getbuffer())
        saved.append(dest)
    return saved


@st.cache_data(show_spinner=False)
def build_excel_template_bytes():
    """Exporte un classeur Excel multi-onglets contenant les 16 tables avec les colonnes exactes."""
    ensure_data()
    buf = io.BytesIO()
    conn = sqlite3.connect(os.path.join(DATA_DIR, "dcm_warehouse.db"))
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for tbl in ALL_TABLES:
            df = pd.read_sql(f"SELECT * FROM {tbl}", conn)
            if tbl == "fact_ventes_journalieres" and len(df) > 5000:
                df = df.tail(5000)
            df.to_excel(writer, sheet_name=tbl[:31], index=False)
    conn.close()
    buf.seek(0)
    return buf.getvalue()


def _extract_hl_per_col(article_name: str) -> float:
    s = str(article_name).upper().replace(",", ".")
    m_cl = re.search(r"(\d+(?:\.\d+)?)\s*CL\b", s)
    if m_cl:
        return float(m_cl.group(1)) / 10000.0
    m_ml = re.search(r"(\d+(?:\.\d+)?)\s*ML\b", s)
    if m_ml:
        return float(m_ml.group(1)) / 100000.0
    m_l = re.search(r"(\d+(?:\.\d+)?)\s*L\b", s)
    if m_l:
        return float(m_l.group(1)) / 100.0
    return 0.005


def _try_parse_real_a_date_export(df_raw: pd.DataFrame):
    """Détecte et normalise l'export Power BI Réal à date (Date, Segments, Vente hl direct)."""
    cols_lower = [str(c).strip().lower() for c in df_raw.columns]
    if {"date", "segments", "vente hl direct"}.issubset(set(cols_lower)):
        df = df_raw.copy()
    else:
        header_idx = None
        for idx in range(min(5, len(df_raw))):
            row_vals = [str(v).strip().lower() for v in df_raw.iloc[idx].tolist()]
            if {"date", "segments", "vente hl direct"}.issubset(set(row_vals)):
                header_idx = idx
                break
        if header_idx is None:
            return None
        df = df_raw.iloc[header_idx + 1:].copy()
        df.columns = [str(v).strip() for v in df_raw.iloc[header_idx].tolist()]

    df = df.loc[:, ~pd.Index([str(c).strip() for c in df.columns]).duplicated(keep="first")].copy()
    col_lookup = {str(c).strip().lower(): c for c in df.columns}
    if "agences" in col_lookup or "articles" in col_lookup:
        return None
    if not {"date", "segments", "vente hl direct"}.issubset(col_lookup.keys()):
        return None

    c_date, c_seg, c_hl = col_lookup["date"], col_lookup["segments"], col_lookup["vente hl direct"]
    mask = (
        df[c_date].notna()
        & (df[c_date].astype(str).str.strip() != "Total")
        & (~df[c_date].astype(str).str.strip().str.startswith("Filtres"))
        & df[c_seg].notna() & (df[c_seg].astype(str).str.strip() != "Total")
    )
    leaf = df.loc[mask].copy()
    if leaf.empty:
        return None
    leaf["date"] = pd.to_datetime(leaf[c_date], errors="coerce").dt.strftime("%Y-%m-%d")
    leaf = leaf[leaf["date"].notna()].copy()
    return pd.DataFrame({
        "date": leaf["date"].values,
        "segment": leaf[c_seg].astype(str).str.strip().values,
        "volume_hl": pd.to_numeric(leaf[c_hl], errors="coerce").fillna(0.0).values,
    })


def _try_parse_decons_export(df_raw: pd.DataFrame):
    """Détecte et normalise l'export Power BI Déconsignation (Date, Emballage, agence, cons° btl, décons° btl)."""
    cols_lower = [str(c).strip().lower() for c in df_raw.columns]
    if {"date", "emballage", "agence"}.issubset(set(cols_lower)):
        df = df_raw.copy()
    else:
        header_idx = None
        for idx in range(min(5, len(df_raw))):
            row_vals = [str(v).strip().lower() for v in df_raw.iloc[idx].tolist()]
            if {"date", "emballage", "agence"}.issubset(set(row_vals)):
                header_idx = idx
                break
        if header_idx is None:
            return None
        df = df_raw.iloc[header_idx + 1:].copy()
        df.columns = [str(v).strip() for v in df_raw.iloc[header_idx].tolist()]

    df = df.loc[:, ~pd.Index([str(c).strip() for c in df.columns]).duplicated(keep="first")].copy()
    col_lookup = {str(c).strip().lower(): c for c in df.columns}
    if not {"date", "emballage", "agence", "cons° btl", "décons° btl"}.issubset(col_lookup.keys()):
        return None

    c_date = col_lookup["date"]
    c_emb = col_lookup["emballage"]
    c_ag = col_lookup["agence"]
    c_cons = col_lookup["cons° btl"]
    c_dec = col_lookup["décons° btl"]

    s_date = df[c_date].astype(str).str.strip()
    s_emb = df[c_emb].astype(str).str.strip()
    s_ag = df[c_ag].astype(str).str.strip()
    valid_date = (
        df[c_date].notna()
        & (s_date != "Total")
        & (~s_date.str.startswith("Filtres"))
    )
    mask_leaf = (
        valid_date
        & df[c_emb].notna() & (s_emb != "Total") & (s_emb != "")
        & df[c_ag].notna() & (s_ag != "Total") & (s_ag != "")
    )
    # Sous-totaux Power BI par agence (Emballage == "Total")
    mask_ag_tot = (
        valid_date
        & df[c_ag].notna() & (s_ag != "Total") & (s_ag != "")
        & (s_emb == "Total")
    )
    # Sous-totaux Power BI globaux par date (agence == "Total")
    mask_dt_tot = (
        valid_date
        & (s_ag == "Total")
        & (df[c_emb].isna() | (s_emb == "Total") | (s_emb == "") | (s_emb.str.lower() == "nan"))
    )

    parts = []
    for m, emb_override, ag_override in [
        (mask_leaf, None, None),
        (mask_ag_tot, "__TOTAL__", None),
        (mask_dt_tot, "__TOTAL__", "__TOTAL__"),
    ]:
        sub = df.loc[m].copy()
        if sub.empty:
            continue
        sub["date"] = pd.to_datetime(sub[c_date], errors="coerce").dt.strftime("%Y-%m-%d")
        sub = sub[sub["date"].notna()].copy()
        if sub.empty:
            continue
        parts.append(pd.DataFrame({
            "date": sub["date"].values,
            "emballage": emb_override if emb_override is not None else sub[c_emb].astype(str).str.strip().values,
            "agence": ag_override if ag_override is not None else sub[c_ag].astype(str).str.strip().values,
            "cons_btl": pd.to_numeric(sub[c_cons], errors="coerce").fillna(0.0).values,
            "decons_btl": pd.to_numeric(sub[c_dec], errors="coerce").fillna(0.0).values,
        }))
    if not parts:
        return None
    return pd.concat(parts, ignore_index=True)


def _try_parse_powerbi_export(df_raw: pd.DataFrame):
    """Détecte et normalise un export matrice Power BI (onglet Export : Date, Agences, Articles, Segments, Marque, Typologie 1)."""
    # Cherche la ligne d'en-tête réelle (ligne 0 des colonnes ou première ligne de données)
    cols_lower = [str(c).strip().lower() for c in df_raw.columns]
    if {"date", "agences", "articles", "typologie 1"}.issubset(set(cols_lower)):
        df = df_raw.copy()
    else:
        header_idx = None
        for idx in range(min(5, len(df_raw))):
            row_vals = [str(v).strip().lower() for v in df_raw.iloc[idx].tolist()]
            if {"date", "agences", "articles", "typologie 1"}.issubset(set(row_vals)):
                header_idx = idx
                break
        if header_idx is None:
            return None
        df = df_raw.iloc[header_idx + 1:].copy()
        df.columns = [str(v).strip() for v in df_raw.iloc[header_idx].tolist()]

    # Supprime les colonnes dupliquées (ex: Vente hl indirect, vente cols direct, CA/hl répétés)
    df = df.loc[:, ~pd.Index([str(c).strip() for c in df.columns]).duplicated(keep="first")].copy()

    req = ["Date", "Agences", "Articles", "Segments", "Marque", "Typologie 1"]
    col_lookup = {str(c).strip().lower(): c for c in df.columns}
    if not all(r.lower() in col_lookup for r in req):
        return None

    c_date = col_lookup["date"]
    c_ag = col_lookup["agences"]
    c_art = col_lookup["articles"]
    c_seg = col_lookup["segments"]
    c_mrq = col_lookup["marque"]
    c_typ = col_lookup["typologie 1"]

    # Filtre les sous-totaux Power BI et le pied de page "Filtres appliqués"
    mask = (
        df[c_date].notna()
        & (df[c_date].astype(str).str.strip() != "Total")
        & (~df[c_date].astype(str).str.strip().str.startswith("Filtres"))
        & df[c_ag].notna() & (df[c_ag].astype(str).str.strip() != "Total")
        & df[c_art].notna() & (df[c_art].astype(str).str.strip() != "Total")
        & df[c_seg].notna() & (df[c_seg].astype(str).str.strip() != "Total")
        & df[c_mrq].notna() & (df[c_mrq].astype(str).str.strip() != "Total")
        & df[c_typ].notna() & (df[c_typ].astype(str).str.strip() != "Total")
    )
    leaf = df.loc[mask].copy()
    if leaf.empty:
        return None

    leaf["date"] = pd.to_datetime(leaf[c_date], errors="coerce").dt.strftime("%Y-%m-%d")
    leaf = leaf[leaf["date"].notna()].copy()

    # Mapping agences par préfixe à 2 chiffres vers dim_geographie
    prefix_to_code = {a[0].split("-")[0]: a[0] for a in AGENCES if not a[0].startswith("00-")}
    ag_raw = leaf[c_ag].astype(str).str.strip()
    typ_raw = leaf[c_typ].astype(str).str.strip()
    ag_prefix = ag_raw.str.slice(0, 2)
    leaf["code_agence"] = ag_prefix.map(prefix_to_code)
    leaf.loc[ag_prefix == "00", "code_agence"] = np.where(
        typ_raw.loc[ag_prefix == "00"].str.lower() == "export", "00-Export", "00-Siege"
    )
    leaf["code_agence"] = leaf["code_agence"].fillna("00-Siege")

    # Mapping articles & contenance (hl/col)
    art_raw = leaf[c_art].astype(str).str.strip()
    unique_arts = sorted(art_raw.unique())
    hl_map = {a: _extract_hl_per_col(a) for a in unique_arts}
    sku_map = {a: "BI_" + re.sub(r"[^A-Z0-9]+", "_", a.upper()).strip("_")[:24] for a in unique_arts}
    leaf["sku_id"] = art_raw.map(sku_map)
    facteur_hl = art_raw.map(hl_map).astype(float).values

    # Mesures Direct (cols) + Indirect (hl)
    c_hl_ind = col_lookup.get("vente hl indirect")
    c_cols_dir = col_lookup.get("vente cols direct")
    c_ca_hl = col_lookup.get("ca/hl")

    hl_ind = pd.to_numeric(leaf[c_hl_ind], errors="coerce").fillna(0.0).values if c_hl_ind else np.zeros(len(leaf))
    cols_dir = pd.to_numeric(leaf[c_cols_dir], errors="coerce").fillna(0.0).values if c_cols_dir else np.zeros(len(leaf))
    hl_dir = cols_dir * facteur_hl
    vol_hl = np.round(hl_ind + hl_dir, 4)
    vol_cols = np.where(cols_dir > 0, cols_dir, np.round(hl_ind / np.where(facteur_hl > 0, facteur_hl, 0.005), 1))
    ca_hl = pd.to_numeric(leaf[c_ca_hl], errors="coerce").fillna(395000.0).values if c_ca_hl else np.full(len(leaf), 395000.0)
    ca_ar = np.round(vol_hl * ca_hl, 0)

    # Règle métier STAR : ventes directes = Distributeur STAR, Station service, GMS
    direct_typos = {"distributeur star", "distributeur", "station service", "gms"}
    is_direct = typ_raw.str.lower().isin(direct_typos)
    type_vente = np.where(is_direct, "Direct", "Indirect")

    # Mapping client_id par Typologie 1
    client_id_map = {
        "Distributeur STAR": "CL_TRAD_DS",
        "GMS": "CL_GMS_SCORE",
        "Station service": "CL_SS_JOVENA",
        "CHR": "CL_CHR_SOREDIM",
        "Export": "CL_EXP_CASTEL",
        "Collectivite": "CL_ALT_NEWREST",
        "Circuit selectif": "CL_ALT_SELECTIF",
    }
    leaf["client_id"] = typ_raw.map(client_id_map).fillna(
        "CL_BI_" + typ_raw.str.upper().str.replace(r"[^A-Z0-9]+", "_", regex=True).str.strip("_")
    )

    df_ventes_bi = pd.DataFrame({
        "date": leaf["date"].values,
        "code_agence": leaf["code_agence"].values,
        "sku_id": leaf["sku_id"].values,
        "client_id": leaf["client_id"].values,
        "matricule_fv": "BI_EXPORT",
        "volume_hl": vol_hl,
        "volume_cols": np.round(vol_cols, 1),
        "ca_ar": ca_ar,
        "nb_commandes": 1,
        "nb_references_activees": 1,
        "type_vente": type_vente,
    })

    # Métadonnées produits & clients pour upsert dans dim_produit / dim_canal_client
    seg_raw = leaf[c_seg].astype(str).str.strip()
    mrq_raw = leaf[c_mrq].astype(str).str.strip()
    df_prod_bi = pd.DataFrame({
        "sku_id": leaf["sku_id"].values,
        "sku_nom": art_raw.values,
        "marque": mrq_raw.values,
        "segment": seg_raw.values,
        "sous_segment": seg_raw.values,
        "format": art_raw.str.extract(r"(\d+(?:[.,]\d+)?\s*(?:cl|CL|ml|ML|L)\b)", expand=False).fillna("Std").values,
        "type_emballage": np.where(art_raw.str.upper().str.contains("CAN"), "CAN",
                           np.where(art_raw.str.upper().str.contains("PET"), "PET",
                           np.where(art_raw.str.upper().str.contains("FUT"), "FUT", "VER"))),
        "facteur_hl_par_col": facteur_hl,
        "est_lancement": 0,
        "poids_segment": 0.05,
    }).drop_duplicates("sku_id")

    df_client_bi = pd.DataFrame({
        "client_id": leaf["client_id"].values,
        "nom_client_enseigne": typ_raw.values,
        "canal_macro": np.where(is_direct, "Direct", "Traditionnel"),
        "circuit": typ_raw.values,
        "typologie_pdv": typ_raw.values,
        "code_agence": leaf["code_agence"].values,
    }).drop_duplicates("client_id")

    return df_ventes_bi, df_prod_bi, df_client_bi


def _merge_powerbi_into_db(parsed_tuple, conn):
    df_ventes_bi, df_prod_bi, df_client_bi = parsed_tuple
    bi_dates = sorted(df_ventes_bi["date"].unique())

    # Fusion incrémentale par date dans fact_ventes_journalieres (préserve YTD + A-1/A-2)
    try:
        df_old_v = pd.read_sql("SELECT * FROM fact_ventes_journalieres", conn)
        df_kept = df_old_v[~df_old_v["date"].isin(bi_dates)]
        df_ventes_all = pd.concat([df_kept, df_ventes_bi], ignore_index=True)
    except Exception:
        df_ventes_all = df_ventes_bi
    df_ventes_all.to_csv(os.path.join(DATA_DIR, "fact_ventes_journalieres.csv"), index=False, encoding="utf-8-sig")
    df_ventes_all.to_sql("fact_ventes_journalieres", conn, if_exists="replace", index=False)

    # Upsert dim_produit
    try:
        df_old_p = pd.read_sql("SELECT * FROM dim_produit", conn)
        df_prod_all = pd.concat([df_old_p[~df_old_p["sku_id"].isin(df_prod_bi["sku_id"])], df_prod_bi], ignore_index=True)
    except Exception:
        df_prod_all = df_prod_bi
    df_prod_all.to_csv(os.path.join(DATA_DIR, "dim_produit.csv"), index=False, encoding="utf-8-sig")
    df_prod_all.to_sql("dim_produit", conn, if_exists="replace", index=False)

    # Upsert dim_canal_client (ajoute uniquement les typologies absentes)
    try:
        df_old_c = pd.read_sql("SELECT * FROM dim_canal_client", conn)
        new_c = df_client_bi[~df_client_bi["client_id"].isin(df_old_c["client_id"])]
        df_client_all = pd.concat([df_old_c, new_c], ignore_index=True)
    except Exception:
        df_client_all = df_client_bi
    df_client_all.to_csv(os.path.join(DATA_DIR, "dim_canal_client.csv"), index=False, encoding="utf-8-sig")
    df_client_all.to_sql("dim_canal_client", conn, if_exists="replace", index=False)

    return f"fact_ventes_journalieres (Power BI : {len(df_ventes_bi):,} lignes, {bi_dates[0]} → {bi_dates[-1]})"


def ingest_uploaded_files(uploaded_files):
    """Importe des fichiers Excel (.xlsx/.xls) ou CSV (modèle STAR ou export Power BI) et met à jour data/*.csv + dcm_warehouse.db."""
    ensure_data()
    sheet_map = {t[:31].lower(): t for t in ALL_TABLES}
    name_map = {t.lower(): t for t in ALL_TABLES}
    conn = sqlite3.connect(os.path.join(DATA_DIR, "dcm_warehouse.db"))
    updated = []

    for uf in uploaded_files:
        fname = uf.name.lower()
        stem = os.path.splitext(fname)[0]
        if fname.endswith(".csv"):
            target = name_map.get(stem)
            df_new = pd.read_csv(uf)
            if target:
                if "date" in df_new.columns:
                    df_new["date"] = pd.to_datetime(df_new["date"]).dt.strftime("%Y-%m-%d")
                if "date_situation" in df_new.columns:
                    df_new["date_situation"] = pd.to_datetime(df_new["date_situation"]).dt.strftime("%Y-%m-%d")
                df_new.to_csv(os.path.join(DATA_DIR, f"{target}.csv"), index=False, encoding="utf-8-sig")
                df_new.to_sql(target, conn, if_exists="replace", index=False)
                updated.append(f"{target} ({len(df_new):,} lignes)")
            else:
                parsed_rad = _try_parse_real_a_date_export(df_new)
                parsed_dc = _try_parse_decons_export(df_new)
                parsed_pbi = _try_parse_powerbi_export(df_new)
                if parsed_rad is not None:
                    parsed_rad.to_csv(os.path.join(DATA_DIR, "fact_real_a_date.csv"), index=False, encoding="utf-8-sig")
                    parsed_rad.to_sql("fact_real_a_date", conn, if_exists="replace", index=False)
                    updated.append(f"fact_real_a_date ({len(parsed_rad):,} lignes)")
                elif parsed_dc is not None:
                    parsed_dc.to_csv(os.path.join(DATA_DIR, "fact_deconsignation_daily.csv"), index=False, encoding="utf-8-sig")
                    parsed_dc.to_sql("fact_deconsignation_daily", conn, if_exists="replace", index=False)
                    updated.append(f"fact_deconsignation_daily ({len(parsed_dc):,} lignes)")
                elif parsed_pbi is not None:
                    updated.append(_merge_powerbi_into_db(parsed_pbi, conn))
        else:
            xls = pd.ExcelFile(uf)
            for sname in xls.sheet_names:
                target = sheet_map.get(sname.lower())
                if not target and len(xls.sheet_names) == 1:
                    target = name_map.get(stem)
                if target:
                    df_new = pd.read_excel(xls, sheet_name=sname)
                    if "date" in df_new.columns:
                        df_new["date"] = pd.to_datetime(df_new["date"]).dt.strftime("%Y-%m-%d")
                    if "date_situation" in df_new.columns:
                        df_new["date_situation"] = pd.to_datetime(df_new["date_situation"]).dt.strftime("%Y-%m-%d")
                    df_new.to_csv(os.path.join(DATA_DIR, f"{target}.csv"), index=False, encoding="utf-8-sig")
                    df_new.to_sql(target, conn, if_exists="replace", index=False)
                    updated.append(f"{target} ({len(df_new):,} lignes)")
                else:
                    df_raw = pd.read_excel(xls, sheet_name=sname)
                    parsed_rad = _try_parse_real_a_date_export(df_raw)
                    parsed_dc = _try_parse_decons_export(df_raw)
                    parsed_pbi = _try_parse_powerbi_export(df_raw)
                    if parsed_rad is not None:
                        parsed_rad.to_csv(os.path.join(DATA_DIR, "fact_real_a_date.csv"), index=False, encoding="utf-8-sig")
                        parsed_rad.to_sql("fact_real_a_date", conn, if_exists="replace", index=False)
                        updated.append(f"fact_real_a_date ({len(parsed_rad):,} lignes)")
                    elif parsed_dc is not None:
                        parsed_dc.to_csv(os.path.join(DATA_DIR, "fact_deconsignation_daily.csv"), index=False, encoding="utf-8-sig")
                        parsed_dc.to_sql("fact_deconsignation_daily", conn, if_exists="replace", index=False)
                        updated.append(f"fact_deconsignation_daily ({len(parsed_dc):,} lignes)")
                    elif parsed_pbi is not None:
                        updated.append(_merge_powerbi_into_db(parsed_pbi, conn))
    conn.close()
    return updated


def apply_star_emerald_theme():
    """Applique le thème CSS Perf_Co / STAR Madagascar (obsidienne émeraude, lime & menthe)."""
    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,600;0,700;1,600&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

            :root {
                --bg-obsidian: #051F20;
                --bg-surface: #0B2B26;
                --bg-elevated: #123A34;
                --border-subtle: rgba(142, 182, 155, 0.24);
                --border-accent: rgba(190, 242, 100, 0.50);
                --text-light: #FFFFFF;
                --text-soft: #E6F2EC;
                --text-dark: #000000;
                --text-dark-muted: #000000;
                --accent-mint: #6EE7B7;
                --accent-lime: #BEF264;
                --accent-teal: #14B8A6;
            }

            .stApp,
            .stApp p,
            .stApp div,
            .stApp label,
            .stMarkdown,
            .stMarkdown p,
            h1, h2, h3, h4, h5, h6 {
                color: var(--text-light);
                font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
            }

            /* Ne pas écraser la police des icônes Material de Streamlit */
            .stApp span:not([data-testid="stIconMaterial"]):not(.material-symbols-rounded):not(.material-icons) {
                color: var(--text-light);
                font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
            }

            [data-testid="stIconMaterial"],
            .material-symbols-rounded,
            .material-icons {
                font-family: 'Material Symbols Rounded', 'Material Icons' !important;
                font-feature-settings: 'liga' 1 !important;
            }

            .stApp {
                background: radial-gradient(circle at 82% 14%, rgba(20, 184, 166, 0.15) 0%, rgba(5, 31, 32, 0.0) 42%),
                            radial-gradient(circle at 12% 88%, rgba(190, 242, 100, 0.07) 0%, rgba(5, 31, 32, 0.0) 45%),
                            linear-gradient(180deg, #04191A 0%, #051F20 52%, #072627 100%);
            }

            [data-testid="stSidebar"] {
                background: linear-gradient(180deg, #072425 0%, #041819 100%);
                border-right: 1px solid var(--border-subtle);
            }

            [data-testid="stSidebar"] *:not([data-testid="stIconMaterial"]):not(.material-symbols-rounded):not(.material-icons),
            [data-testid="stSidebar"] h1,
            [data-testid="stSidebar"] h2,
            [data-testid="stSidebar"] h3,
            [data-testid="stSidebar"] label,
            [data-testid="stSidebar"] p {
                color: var(--text-light) !important;
            }

            /* Zones claires : texte en noir (#000000) pour une lisibilité maximale */
            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"],
            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] small,
            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] span,
            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] div,
            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] p,
            [data-testid="stFileUploaderDropzone"],
            [data-testid="stFileUploaderDropzone"] small,
            [data-testid="stFileUploaderDropzone"] span,
            [data-testid="stFileUploaderDropzone"] div,
            [data-testid="stFileUploaderDropzone"] p,
            [data-baseweb="popover"] *,
            [role="listbox"] *,
            [role="option"] *,
            ul[data-testid="stSelectboxVirtualDropdown"] * {
                color: #000000 !important;
            }

            /* Champs de saisie, date, texte, captions et labels sur fond sombre -> texte blanc */
            .stDateInput input,
            .stTimeInput input,
            [data-baseweb="input"] input,
            [data-testid="stCaptionContainer"],
            [data-testid="stCaptionContainer"] *,
            [data-testid="stExpander"] summary,
            [data-testid="stExpander"] summary *,
            [data-testid="stFileUploaderFile"],
            [data-testid="stFileUploaderFile"] *,
            [data-testid="stCheckbox"] label,
            [data-testid="stCheckbox"] span,
            [data-testid="stRadio"] label,
            [data-testid="stRadio"] p,
            .stApp small {
                color: #FFFFFF !important;
            }

            /* Boutons secondaires sur fond sombre -> fond émeraude foncé + texte blanc */
            .stButton > button:not([kind="primary"]) {
                background-color: #0D2E28 !important;
                color: #FFFFFF !important;
                border: 1px solid #1F5B50 !important;
                border-radius: 10px !important;
            }
            .stButton > button:not([kind="primary"]) * {
                color: #FFFFFF !important;
            }
            .stButton > button:not([kind="primary"]):hover {
                background-color: #134239 !important;
                border-color: #6EE7B7 !important;
            }

            [data-testid="stFileUploaderDropzone"] {
                background-color: #EAF4EE !important;
                border: 1.5px dashed #147A68 !important;
                border-radius: 14px !important;
            }

            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] small,
            [data-testid="stFileUploaderDropzone"] small {
                color: #000000 !important;
                font-weight: 600 !important;
                opacity: 1 !important;
            }

            /* Suppression de l'icône/texte 'upload' qui chevauchait le bouton dans la dropzone */
            [data-testid="stFileUploaderDropzone"] [data-testid="stIconMaterial"],
            [data-testid="stFileUploaderDropzone"] .material-symbols-rounded,
            [data-testid="stFileUploaderDropzone"] .material-icons {
                display: none !important;
            }

            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button,
            [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button *,
            [data-testid="stFileUploaderDropzone"] button,
            [data-testid="stFileUploaderDropzone"] button * {
                background-color: #092927 !important;
                color: #FFFFFF !important;
                border: 1px solid #092927 !important;
            }

            [data-baseweb="popover"],
            [data-baseweb="popover"] > div,
            [role="listbox"],
            ul[data-testid="stSelectboxVirtualDropdown"] {
                background-color: #F2F8F4 !important;
                color: var(--text-dark) !important;
                border-color: #9BB8AA !important;
            }

            [role="option"]:hover,
            [role="option"][aria-selected="true"] {
                background-color: #CFEAD9 !important;
                color: var(--text-dark) !important;
            }

            [data-baseweb="select"] > div,
            [data-baseweb="input"] > div,
            .stNumberInput input,
            .stTextInput input,
            .stTextArea textarea {
                background-color: #092927 !important;
                color: var(--text-light) !important;
                border-color: var(--border-subtle) !important;
                border-radius: 10px !important;
            }

            [data-baseweb="select"] span,
            [data-baseweb="select"] div,
            [data-baseweb="tag"] span {
                color: var(--text-light) !important;
            }

            [data-baseweb="tag"] {
                background-color: rgba(20, 184, 166, 0.24) !important;
                border: 1px solid rgba(110, 231, 183, 0.4) !important;
            }

            [data-testid="stMainBlockContainer"],
            [data-testid="stAppViewBlockContainer"],
            .main .block-container {
                padding-top: 1.25rem !important;
            }
            [data-testid="stHeader"] {
                background: transparent !important;
                height: 2.1rem !important;
            }

            .sop-hero {
                background: linear-gradient(125deg, rgba(11, 43, 38, 0.94) 0%, rgba(5, 31, 32, 0.90) 65%, rgba(20, 184, 166, 0.16) 100%);
                border: 1px solid var(--border-subtle);
                border-radius: 20px;
                padding: 1.4rem 2rem;
                margin-bottom: 1.25rem;
                position: relative;
                overflow: hidden;
                box-shadow: 0 20px 50px rgba(0, 0, 0, 0.38);
            }

            .sop-eyebrow {
                display: inline-flex;
                align-items: center;
                gap: 0.45rem;
                font-size: 0.72rem;
                font-weight: 700;
                letter-spacing: 0.14em;
                text-transform: uppercase;
                color: var(--accent-mint) !important;
                background: rgba(110, 231, 183, 0.12);
                border: 1px solid rgba(110, 231, 183, 0.30);
                padding: 0.3rem 0.75rem;
                border-radius: 999px;
                margin-bottom: 0.7rem;
            }

            .sop-hero-title {
                font-family: 'Cormorant Garamond', Georgia, serif !important;
                font-size: 2.35rem;
                font-weight: 700;
                line-height: 1.08;
                color: #FFFFFF !important;
                margin: 0 0 0.45rem 0;
                letter-spacing: -0.01em;
            }

            .sop-hero-title em {
                font-style: italic;
                color: var(--accent-mint) !important;
                font-weight: 600;
            }

            .sop-hero-sub {
                color: var(--text-soft) !important;
                font-size: 0.95rem;
                line-height: 1.5;
                margin: 0;
                max-width: 78ch;
            }

            [data-testid="stMetric"] {
                background: linear-gradient(160deg, rgba(13, 49, 44, 0.90) 0%, rgba(7, 30, 31, 0.94) 100%);
                border: 1px solid var(--border-subtle);
                border-radius: 16px;
                padding: 0.95rem 1.1rem;
                box-shadow: 0 10px 26px rgba(0, 0, 0, 0.26);
            }

            [data-testid="stMetricLabel"],
            [data-testid="stMetricLabel"] * {
                color: var(--text-soft) !important;
                font-size: 0.78rem !important;
                font-weight: 600 !important;
                letter-spacing: 0.04em;
                text-transform: uppercase;
            }

            [data-testid="stMetricValue"],
            [data-testid="stMetricValue"] * {
                color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 1.45rem !important;
            }

            [data-testid="stMetricDelta"],
            [data-testid="stMetricDelta"] > div,
            [data-testid="stMetricDelta"] span,
            [data-testid="stMetricDelta"] svg {
                background-color: rgba(110, 231, 183, 0.16) !important;
                color: #6EE7B7 !important;
                fill: #6EE7B7 !important;
            }

            .stTabs [data-baseweb="tab-list"] {
                gap: 0.5rem;
                background-color: rgba(7, 30, 31, 0.80);
                padding: 0.35rem;
                border-radius: 14px;
                border: 1px solid var(--border-subtle);
                margin-bottom: 1rem;
            }

            .stTabs [data-baseweb="tab"],
            .stTabs [data-baseweb="tab"] * {
                border-radius: 10px;
                color: var(--text-soft) !important;
                font-weight: 600;
            }

            .stTabs [data-baseweb="tab"] {
                padding: 0.55rem 1.1rem;
            }

            .stTabs [aria-selected="true"],
            .stTabs [aria-selected="true"] * {
                background: linear-gradient(135deg, rgba(190, 242, 100, 0.18), rgba(110, 231, 183, 0.16)) !important;
                color: #FFFFFF !important;
                border-color: var(--border-accent) !important;
            }

            [data-testid="stDataFrame"],
            [data-testid="stTable"] {
                border: 1.5px solid #39FF14 !important;
                border-radius: 12px !important;
                background-color: #082425 !important;
            }

            .stAlert,
            .stAlert * {
                color: var(--text-light) !important;
                background-color: rgba(11, 43, 38, 0.85) !important;
                border-color: var(--border-subtle) !important;
            }

            /* Boutons / badges clairs : police foncée (#051F20) */
            button[kind="primary"],
            button[kind="primary"] *,
            .stDownloadButton > button,
            .stDownloadButton > button *,
            [data-testid="stSidebar"] .stDownloadButton > button,
            [data-testid="stSidebar"] .stDownloadButton > button * {
                color: #051F20 !important;
                font-weight: 700 !important;
            }
            [data-testid="stFileUploaderDropzone"] small,
            [data-testid="stFileUploaderDropzone"] span,
            [data-testid="stFileUploaderDropzone"] div,
            [data-testid="stFileUploaderDropzone"] button {
                color: #051F20 !important;
            }

            button[kind="primary"],
            .stDownloadButton > button {
                background: linear-gradient(135deg, #BEF264 0%, #86EFAC 100%) !important;
                border: none !important;
                border-radius: 999px !important;
                padding: 0.6rem 1.4rem !important;
                box-shadow: 0 10px 24px rgba(190, 242, 100, 0.22);
            }

            button[kind="primary"]:hover,
            .stDownloadButton > button:hover {
                filter: brightness(1.05);
                transform: translateY(-1px);
            }

            [data-testid="stExpander"] {
                background-color: rgba(11, 43, 38, 0.65);
                border: 1px solid var(--border-subtle);
                border-radius: 12px;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


@st.cache_data(show_spinner=False)
def _load_rounded_logo_b64(path_str: str, mtime: float):
    raw = open(path_str, "rb").read()
    try:
        from PIL import Image, ImageChops, ImageDraw
        with Image.open(io.BytesIO(raw)) as im:
            im = im.convert("RGBA")
            w, h = im.size
            if w > 0 and h > 0:
                bbox = im.getbbox()
                if bbox:
                    im = im.crop(bbox)
                    w, h = im.size
                aspect = w / max(1, h)
                radius = max(12, int(min(w, h) * 0.16))
                scale = 4
                mask_full = Image.new("L", (w * scale, h * scale), 0)
                draw = ImageDraw.Draw(mask_full)
                draw.rounded_rectangle(
                    [0, 0, w * scale - 1, h * scale - 1],
                    radius=radius * scale,
                    fill=255,
                )
                mask = mask_full.resize((w, h), Image.Resampling.LANCZOS)
                alpha = ImageChops.darker(im.getchannel("A"), mask)
                im.putalpha(alpha)
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                return base64.b64encode(buf.getvalue()).decode("ascii"), aspect
    except Exception:
        pass
    return base64.b64encode(raw).decode("ascii"), 1.0


def render_star_hero(ref_str):
    """Affiche la bannière d'en-tête avec la disposition exacte du logo STAR à droite."""
    logo_path = resolve_star_logo()
    if logo_path and os.path.exists(logo_path):
        bg_b64, bg_aspect = _load_rounded_logo_b64(str(logo_path), os.stat(logo_path).st_mtime)
        is_wide_banner = bg_aspect >= 2.2
        box_top = "5%" if is_wide_banner else "10%"
        box_height = "90%" if is_wide_banner else "80%"
        box_width = "58%" if is_wide_banner else "50%"
        box_right = "1.5rem" if is_wide_banner else "2.0rem"
        st.markdown(
            f"""
            <style>
                @keyframes heroImgDynamic {{
                    0%, 100% {{
                        transform: translate3d(0, 0px, 0) scale(1);
                        opacity: 0.90;
                    }}
                    50% {{
                        transform: translate3d(-10px, 0px, 0) scale(1.04);
                        opacity: 1.0;
                    }}
                }}
                .sop-hero {{
                    position: relative;
                    overflow: hidden;
                }}
                .sop-hero > * {{
                    position: relative;
                    z-index: 1;
                }}
                .sop-hero::after {{
                    content: "";
                    position: absolute;
                    top: {box_top};
                    right: {box_right};
                    width: {box_width};
                    height: {box_height};
                    transform-origin: right center;
                    background-image: url("data:image/png;base64,{bg_b64}");
                    background-repeat: no-repeat;
                    background-position: right center;
                    background-size: contain;
                    border-radius: 18px;
                    overflow: hidden;
                    pointer-events: none;
                    z-index: 0;
                    filter: drop-shadow(0 8px 20px rgba(0, 0, 0, 0.45));
                    animation: heroImgDynamic 7s ease-in-out infinite;
                    will-change: transform, opacity;
                }}
            </style>
            """,
            unsafe_allow_html=True,
        )

    st.markdown(
        f"""
        <div class="sop-hero">
            <div class="sop-eyebrow">● Outil de reporting by Perf_Co ●</div>
            <h1 class="sop-hero-title">GENERATEUR DE REPORTING</h1>
            <p class="sop-hero-sub">
                Revue Hebdo CODIR · COCOR DCM · Reporting Mensuel | Situation au {ref_str}
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _render_tab_data_uploader(key_prefix: str, label: str, help_text: str):
    up_files = st.file_uploader(
        label,
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        help=help_text,
        key=f"up_data_{key_prefix}",
    )
    c_imp, c_tpl = st.columns(2)
    with c_imp:
        if st.button("📥 Importer les données", type="primary", width="stretch", key=f"btn_imp_{key_prefix}"):
            if not up_files:
                st.warning("Sélectionnez d'abord un fichier Excel ou CSV.")
            else:
                with st.spinner("Mise à jour du Data Warehouse DCM..."):
                    upd = ingest_uploaded_files(up_files)
                    st.cache_data.clear()
                if upd:
                    st.success("Tables mises à jour : " + ", ".join(upd))
                    st.rerun()
                else:
                    st.warning("Aucun onglet/fichier reconnu. Vérifiez le modèle Excel ou le format Power BI.")
    with c_tpl:
        st.download_button(
            "📄 Modèle Excel (.xlsx)",
            data=build_excel_template_bytes(),
            file_name="Modele_Donnees_STAR_DCM.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            key=f"btn_tpl_{key_prefix}",
        )


def _render_media_uploaders(slots):
    for slot_k, slot_lbl, multi in slots:
        imgs = st.file_uploader(
            slot_lbl,
            type=["png", "jpg", "jpeg", "webp"],
            accept_multiple_files=multi,
            key=f"up_{slot_k}",
        )
        if imgs:
            save_uploaded_media(slot_k, imgs if isinstance(imgs, list) else [imgs])
            st.caption(f"✓ {slot_lbl} chargé")


def main():
    apply_star_emerald_theme()
    ensure_data()

    # --- SIDEBAR (Pilotage & Export PPTX) ---
    with st.sidebar:
        st.title("Pilotage DCM")
        ref_date = st.date_input("Date de référence", value=pd.to_datetime("2026-12-05"),
                                 min_value=pd.to_datetime("2024-01-01"),
                                 max_value=pd.to_datetime("2026-12-31"))
        ref_str = ref_date.strftime("%Y-%m-%d")

        # Lecture des paramètres COCOR depuis session_state (édités dans l'onglet COCOR)
        cocor_obj_ann = float(st.session_state.get("cocor_obj_ann", DEFAULT_COCOR_OBJ_ANNUEL))
        cocor_obj_dec = float(st.session_state.get("cocor_obj_dec", DEFAULT_COCOR_OBJ_DEC))
        cocor_tot_j = int(st.session_state.get("cocor_tot_j", DEFAULT_COCOR_JOURS_DEC))
        dc_d1 = pd.to_datetime(st.session_state.get("dc_d1", "2026-11-24")).strftime("%Y-%m-%d")
        dc_d2 = pd.to_datetime(st.session_state.get("dc_d2", "2026-11-30")).strftime("%Y-%m-%d")
        dc_d3 = pd.to_datetime(st.session_state.get("dc_d3", "2026-12-09")).strftime("%Y-%m-%d")
        def _file_sig(fname):
            fp = os.path.join(DATA_DIR, fname)
            return (os.path.getsize(fp), round(os.path.getmtime(fp), 2)) if os.path.exists(fp) else None

        cocor_key = (
            "v8_pbi_full_month",
            cocor_obj_ann,
            cocor_obj_dec,
            cocor_tot_j,
            tuple((s, 0.0 if s == "7-VIN" else float(st.session_state.get(f"mix_{s}", DEFAULT_MIX_OBJ_R2[s]))) for s in SEGMENTS),
            (dc_d1, dc_d2, dc_d3),
            _file_sig("fact_real_a_date.csv"),
            _file_sig("fact_deconsignation_daily.csv"),
            _file_sig("fact_ventes_journalieres.csv"),
        )

        st.divider()
        st.subheader("Export PowerPoint (.pptx)")
        kpis = load_all_kpis(ref_str, cocor_key=cocor_key)

        if st.button("Générer CODIR (7 slides)", width="stretch"):
            path = build_codir(kpis["codir"], ref_date=ref_str)
            with open(path, "rb") as f:
                st.download_button("⬇️ Télécharger CODIR.pptx", f, file_name=os.path.basename(path),
                                   mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                   width="stretch")

        if st.button("Générer COCOR (7 slides)", width="stretch"):
            path = build_cocor(kpis["cocor"], ref_date=ref_str)
            with open(path, "rb") as f:
                st.download_button("⬇️ Télécharger COCOR.pptx", f, file_name=os.path.basename(path),
                                   mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                   width="stretch")

        if st.button("Générer Mensuel (28 slides)", width="stretch"):
            path = build_mensuel(kpis["mensuel"], kpis["codir"], ref_date=ref_str)
            with open(path, "rb") as f:
                st.download_button("⬇️ Télécharger Mensuel.pptx", f, file_name=os.path.basename(path),
                                   mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                   width="stretch")

        st.divider()
        if st.button("🔄 Régénérer les données synthétiques", width="stretch"):
            generate_all()
            st.cache_data.clear()
            st.success("Base de données régénérée !")
            st.rerun()

    # --- EN-TÊTE ---
    render_star_hero(ref_str)
    dash_charts = load_cached_dashboard_charts(ref_str, cocor_key=cocor_key)

    tab_codir, tab_cocor, tab_mensuel, tab_data = st.tabs([
        "📊 CODIR / Revue Hebdo",
        "🎯 COCOR DCM",
        "📅 Reporting Mensuel",
        "🗄️ Explorateur Data Warehouse",
    ])

    # =========================================================================
    # ONGLET 1 : CODIR HEBDO
    # =========================================================================
    with tab_codir:
        with st.expander("📥 Importer Données & Visuels CODIR", expanded=False):
            up_c1, up_c2 = st.columns([1.2, 1])
            with up_c1:
                _render_tab_data_uploader(
                    "codir",
                    "Données CODIR (Export Power BI ou Excel/CSV)",
                    "Accepte l'export Power BI brut (onglet Export) ou les tables : fact_ventes_journalieres, fact_objectifs_sop, fact_stocks_ruptures, fact_deconsignation, fact_credit_clients.",
                )
            with up_c2:
                _render_media_uploaders([
                    ("tf_thb", "Slide 4 — Visuel TF THB", False),
                    ("tf_woco", "Slide 4 — Visuel TF WOCO / Booster", False),
                    ("tf_beaufort", "Slide 4 — Visuel TF Beaufort", False),
                    ("events", "Slide 5 — Photos Événements (max 4)", True),
                ])

        h = kpis["codir"]["header"]
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Réalisé Mois", f"{h['real_total']:,.0f} hl".replace(",", " "), f"{h['trav']}/{h['total_j']} j")
        c2.metric("Extrap° Ventes", f"{h['extrap_total']:,.0f} hl".replace(",", " "), f"{h['vs_a1']:+.1%} vs A-1")
        c3.metric("Budget R0", f"{h['bu_total']:,.0f} hl".replace(",", " "), f"{h['vs_bu']:+.1%} vs R0")
        c4.metric("Cadence Jour", f"{h['real_jour']:,.0f} hl/j".replace(",", " "), f"{h['pct_pdr_j']:+.1%} vs PDR")
        c5.metric("Prix Moyen", f"{h['prix_moy']:,.0f} Ar/hl".replace(",", " "))

        col_l, col_r = st.columns([1.1, 1.2])
        with col_l:
            st.subheader("Ventes par Segment")
            st.dataframe(style_pct_df(kpis["codir"]["df_seg"], ["vs BU R0", "vs A-1", "vs A-2"]), width="stretch")
            st.subheader("Ventes par DRV")
            st.dataframe(style_pct_df(kpis["codir"]["df_drv"], ["vs A-1", "vs A-2", "% BU"]), width="stretch")
        with col_r:
            st.subheader("Ventes par Agence")
            st.dataframe(style_pct_df(kpis["codir"]["df_ag"], ["vs A-1", "vs A-2", "% BU"]), width="stretch", height=520)

        st.divider()
        col_dc, col_rup, col_cred = st.columns(3)
        with col_dc:
            st.subheader("Suivi Emballages (D/C)")
            dc = kpis["codir"]["dc_summary"]
            for per, lbl in [("MOIS", "Mois"), ("CUMUL_ANNEE", "Cumul Année"), ("12_MOIS_GLISSANT", "12 Mois Glissants")]:
                d = dc.get(per, {"taux_dc_pct": 0, "ecart_dc_btls": 0})
                st.metric(lbl, f"{d['taux_dc_pct']:.1f}%", f"{d['ecart_dc_btls']:+,.0f} btls".replace(",", " "))
        with col_rup:
            st.subheader("Suivi Ruptures")
            st.dataframe(kpis["codir"]["rup_ag"], width="stretch")
        with col_cred:
            st.subheader("Suivi Crédit (N vs N-1 / N-2)")
            st.dataframe(kpis["codir"]["credit"], width="stretch")

    # =========================================================================
    # ONGLET 2 : COCOR
    # =========================================================================
    with tab_cocor:
        c_up_co, c_par_co = st.columns([1, 1.35])
        with c_up_co:
            with st.expander("📥 Importer Données COCOR (Volume & Déconsignation)", expanded=False):
                _render_tab_data_uploader(
                    "cocor",
                    "Fichiers Réal à date (Volume) & data decons (Déconsignation)",
                    "Uploadez directement vos exports Power BI bruts : Réal à date.xlsx (volumes) et data decons.xlsx (déconsignation), ou les tables Excel/CSV.",
                )
                st.caption("ℹ️ Uploadez ici : Réal à date.xlsx (volumes) et data decons.xlsx (déconsignation).")
        with c_par_co:
            with st.expander("⚙️ Paramètres COCOR (Objectifs, Mix R2 & Dates Déconsignation)", expanded=False):
                p1, p2, p3 = st.columns(3)
                p1.number_input("Objectif Annuel (HL)", min_value=0, step=10000, value=int(st.session_state.get("cocor_obj_ann", DEFAULT_COCOR_OBJ_ANNUEL)), key="cocor_obj_ann")
                p2.number_input("Objectif Comm. Déc. (HL)", min_value=0, step=5000, value=int(st.session_state.get("cocor_obj_dec", DEFAULT_COCOR_OBJ_DEC)), key="cocor_obj_dec")
                p3.number_input("Jours travaillés Déc.", min_value=1, max_value=31, step=1, value=int(st.session_state.get("cocor_tot_j", DEFAULT_COCOR_JOURS_DEC)), key="cocor_tot_j")

                st.markdown("**Mix Obj. R2 26 (%)**")
                m_cols = st.columns(6)
                for m_i, seg in enumerate(SEGMENTS):
                    with m_cols[m_i]:
                        if seg == "7-VIN":
                            st.caption("7-VIN — ARRÊTÉ (0%)")
                        else:
                            st.number_input(
                                seg,
                                min_value=0.0,
                                max_value=100.0,
                                step=0.01,
                                value=float(st.session_state.get(f"mix_{seg}", DEFAULT_MIX_OBJ_R2[seg])),
                                key=f"mix_{seg}",
                            )

                st.markdown("**Dates Déconsignation (3 situations)**")
                d_cols = st.columns(3)
                d_cols[0].date_input("Situation 1", value=pd.to_datetime("2026-11-24"), key="dc_d1")
                d_cols[1].date_input("Situation 2", value=pd.to_datetime("2026-11-30"), key="dc_d2")
                d_cols[2].date_input("Situation 3", value=pd.to_datetime("2026-12-09"), key="dc_d3")

        rad_path_csv = os.path.join(DATA_DIR, "fact_real_a_date.csv")
        dc_path_csv = os.path.join(DATA_DIR, "fact_deconsignation_daily.csv")
        rad_ok = os.path.exists(rad_path_csv)
        dc_ok = os.path.exists(dc_path_csv)
        if rad_ok and dc_ok:
            st.caption("✓ Sources COCOR actives : **Réal à date** (volumes) & **data decons** (déconsignation) importés.")
        else:
            missing_src = []
            if not rad_ok:
                missing_src.append("`Réal à date.xlsx` (volumes)")
            if not dc_ok:
                missing_src.append("`data decons.xlsx` (déconsignation)")
            st.warning(f"⚠️ Données synthétiques actives pour {', '.join(missing_src)}. Importez vos fichiers Power BI dans **Importer Données COCOR** ci-dessus pour obtenir les chiffres réels (ex. 4 348 436 HL projetés).")

        cd = kpis["cocor"]["countdown"]
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Compte à Rebours", f"{cd['reste_j']} j restants", f"{cd['trav']}/{cd['total_j']} j travaillés")
        k2.metric("Cumul Réalisé YTD", f"{cd['cumul_real']:,.0f} hl".replace(",", " "), f"{cd['pct_annuel']:.1%} de l'objectif")
        k3.metric("Projeté Fin d'Année", f"{cd['proj_fin_annee']:,.0f} hl".replace(",", " "), f"Cap Déc: {cd['atterrissage']:,.0f} hl".replace(",", " "))
        k4.metric("Cap Mois en cours", f"{cd['real_mois']:,.0f} hl".replace(",", " "), f"{cd['pct_mois']:.1%} du cap")

        st.subheader(f"Situation MIX / Segment — Réel à Date (au {cd.get('cocor_ref_date', ref_str)}) vs Mix Obj R2 26 vs Projeté Fin d'Année")
        st.image(dash_charts["st_mix"], width="stretch")
        df_m_raw = kpis["cocor"]["df_mix"]
        disp_rows = []
        for seg_name, r in df_m_raw.iterrows():
            disp_rows.append({
                "Segment": "7-VIN (ARRÊTÉ)" if r.get("stopped", False) else seg_name,
                "Réalisé Cumul (HL)": f"{int(round(r['Réalisé Cumul'])):,}".replace(",", " "),
                "Mix Réel (%)": f"{r['Mix Réel %']*100:.2f}%",
                "Mix Obj. R2 26 (%)": f"{r['Mix Obj R2 %']*100:.2f}%",
                "Écart Mix (pts)": f"{r['Écart Mix (pts)']:+.2f} pts",
                "Obj. Annuel R2 (HL)": f"{int(round(r['Obj Annuel R2'])):,}".replace(",", " "),
                "Reste Annuel (HL)": f"{int(round(r['Reste Annuel'])):,}".replace(",", " "),
                "Réalisé Déc. (HL)": f"{int(round(r['Réalisé Déc'])):,}".replace(",", " "),
                "Cible Déc R2 (HL)": f"{int(round(r['Cible Déc R2'])):,}".replace(",", " "),
                "Reste Déc. (HL)": f"{int(round(r['Reste Déc'])):,}".replace(",", " "),
                "Cadence Déc. (HL/j)": f"{r['Cadence (HL/j)']:,.1f}".replace(",", " "),
                "Proj. Fin d'Année (HL)": f"{int(round(r['Proj Fin Année'])):,}".replace(",", " "),
                "Mix Projeté (%)": f"{r['Mix Projeté %']*100:.2f}%",
            })
        disp_rows.append({
            "Segment": "Total",
            "Réalisé Cumul (HL)": f"{int(round(df_m_raw['Réalisé Cumul'].sum())):,}".replace(",", " "),
            "Mix Réel (%)": f"{df_m_raw['Mix Réel %'].sum()*100:.2f}%",
            "Mix Obj. R2 26 (%)": f"{df_m_raw['Mix Obj R2 %'].sum()*100:.2f}%",
            "Écart Mix (pts)": "—",
            "Obj. Annuel R2 (HL)": f"{int(round(df_m_raw['Obj Annuel R2'].sum())):,}".replace(",", " "),
            "Reste Annuel (HL)": f"{int(round(df_m_raw['Reste Annuel'].sum())):,}".replace(",", " "),
            "Réalisé Déc. (HL)": f"{int(round(df_m_raw['Réalisé Déc'].sum())):,}".replace(",", " "),
            "Cible Déc R2 (HL)": f"{int(round(df_m_raw['Cible Déc R2'].sum())):,}".replace(",", " "),
            "Reste Déc. (HL)": f"{int(round(df_m_raw['Reste Déc'].sum())):,}".replace(",", " "),
            "Cadence Déc. (HL/j)": f"{df_m_raw['Cadence (HL/j)'].sum():,.1f}".replace(",", " "),
            "Proj. Fin d'Année (HL)": f"{int(round(df_m_raw['Proj Fin Année'].sum())):,}".replace(",", " "),
            "Mix Projeté (%)": f"{df_m_raw['Mix Projeté %'].sum()*100:.2f}%",
        })
        def _style_ecart_pts(val):
            s = str(val).strip()
            if s.startswith("+"):
                return "background-color: rgba(16, 185, 129, 0.22); color: #4ADE80; font-weight: bold;"
            if s.startswith("-") and s != "—":
                return "background-color: rgba(239, 68, 68, 0.22); color: #F87171; font-weight: bold;"
            return ""
        df_mix_show = pd.DataFrame(disp_rows)
        st.dataframe(df_mix_show.style.map(_style_ecart_pts, subset=["Écart Mix (pts)"]), width="stretch", hide_index=True)

        st.subheader(f"Déconsignation — 3 Situations ({dc_d1} · {dc_d2} · {dc_d3})")
        dc_sl = kpis["cocor"]["dc_slides"]
        if dc_sl.get("source") == "daily":
            min_dc = dc_sl.get("min_date", "")
            max_dc = dc_sl.get("max_date", "")
            st.caption(f"✓ Formule Power BI : `Σ décons° btl / Σ cons° btl` (sous-totaux `Total` & 12 mois calendaires) | Couverture fichier : **{min_dc}** → **{max_dc}**.")
            earliest_win = (pd.to_datetime(dc_d1) - pd.DateOffset(months=12) + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
            if min_dc and earliest_win < min_dc:
                st.warning(f"⚠️ La fenêtre 12 mois glissants au {dc_d1} débute le **{earliest_win}**, mais le fichier commence le **{min_dc}**.")
        # Filtres interactifs Emballage & Agence (fidèles aux sous-totaux Power BI)
        if dc_sl.get("source") == "daily" and os.path.exists(dc_path_csv):
            df_dc_ui = pd.read_csv(dc_path_csv)
            df_dc_ui["dt"] = pd.to_datetime(df_dc_ui["date"], errors="coerce")
            df_dc_ui = df_dc_ui[df_dc_ui["dt"].notna()].copy()
            emb_opts = ["Tous"] + sorted([
                e for e in df_dc_ui["emballage"].dropna().astype(str).unique()
                if e != "__TOTAL__"
            ])
            ag_opts = ["Toutes"] + sorted([
                a for a in df_dc_ui["agence"].dropna().astype(str).unique()
                if a != "__TOTAL__"
            ])
            f_col1, f_col2 = st.columns(2)
            sel_emb = f_col1.selectbox("Emballage", emb_opts, index=0, key="cocor_dc_emb_filter")
            sel_ag = f_col2.selectbox("Agence", ag_opts, index=0, key="cocor_dc_ag_filter")

            if sel_emb == "Tous" and sel_ag == "Toutes":
                # Sous-totaux globaux Power BI (__TOTAL__/__TOTAL__)
                df_dc_f = df_dc_ui[(df_dc_ui["agence"] == "__TOTAL__") & (df_dc_ui["emballage"] == "__TOTAL__")]
                if df_dc_f.empty:
                    df_dc_f = df_dc_ui[(df_dc_ui["agence"] != "__TOTAL__") & (df_dc_ui["emballage"] != "__TOTAL__")]
                scope_lbl = "Global"
            elif sel_emb == "Tous" and sel_ag != "Toutes":
                # Sous-totaux agence Power BI (<agence>/__TOTAL__)
                df_dc_f = df_dc_ui[(df_dc_ui["agence"] == sel_ag) & (df_dc_ui["emballage"] == "__TOTAL__")]
                if df_dc_f.empty:
                    df_dc_f = df_dc_ui[(df_dc_ui["agence"] == sel_ag) & (df_dc_ui["emballage"] != "__TOTAL__")]
                scope_lbl = sel_ag
            elif sel_emb != "Tous" and sel_ag == "Toutes":
                df_dc_f = df_dc_ui[(df_dc_ui["emballage"] == sel_emb) & (df_dc_ui["agence"] != "__TOTAL__")]
                scope_lbl = sel_emb
            else:
                df_dc_f = df_dc_ui[(df_dc_ui["emballage"] == sel_emb) & (df_dc_ui["agence"] == sel_ag)]
                scope_lbl = f"{sel_emb} · {sel_ag}"

            max_dt_ui = df_dc_ui["dt"].max()
            dt_end_ui = min(pd.to_datetime(ref_str) + pd.offsets.MonthEnd(0), max_dt_ui)
            dt_end_lbl = dt_end_ui.strftime("%Y-%m-%d")
            yr_start_ui = dt_end_ui.replace(month=1, day=1)

            dc_c1, dc_c2, dc_c3 = st.columns(3)
            for col_w, (per_lbl, dt_start_ui) in zip(
                [dc_c1, dc_c2, dc_c3],
                [
                    ("Mois", dt_end_ui.replace(day=1)),
                    ("Cumul Année", yr_start_ui),
                    ("12 Mois Glissants", (dt_end_ui - pd.DateOffset(months=11)).replace(day=1)),
                ],
            ):
                sub_ui = df_dc_f[(df_dc_f["dt"] >= dt_start_ui) & (df_dc_f["dt"] <= dt_end_ui)]
                tc = float(sub_ui["cons_btl"].sum())
                td = float(sub_ui["decons_btl"].sum())
                tx = (td / tc * 100.0) if tc > 0 else 0.0
                ec = int(round(td - tc))
                col_w.metric(f"{scope_lbl} {per_lbl} ({dt_end_lbl})", f"{tx:.1f}%", f"{ec:+,} btls".replace(",", " "))
        else:
            dc_c1, dc_c2, dc_c3 = st.columns(3)
            for col_w, (per_k, per_lbl) in zip([dc_c1, dc_c2, dc_c3], [("MOIS", "Mois"), ("CUMUL_ANNEE", "Cumul Année"), ("12_MOIS_GLISSANT", "12 Mois Glissants")]):
                tx, ec, _ = dc_sl["global"][per_k]
                col_w.metric(f"Global {per_lbl} ({dc_sl.get('global_ref_date', ref_str)})", f"{tx:.1f}%", f"{ec:+,} btls".replace(",", " "))


    # =========================================================================
    # ONGLET 3 : REPORTING MENSUEL
    # =========================================================================
    with tab_mensuel:
        with st.expander("📥 Importer Données & Photos Reporting Mensuel", expanded=False):
            up_m1, up_m2 = st.columns([1.2, 1])
            with up_m1:
                _render_tab_data_uploader(
                    "mensuel",
                    "Données Mensuel (Excel/CSV ou Export Power BI)",
                    "Tables spécifiques Mensuel : fact_historique_mensuel, fact_activites_eleader, fact_activites_animations, fact_activites_peintures, fact_activites_parc_froid (et ventes/objectifs/stocks/D/C).",
                )
            with up_m2:
                _render_media_uploaders([
                    ("anim_photos", "Slide 14 — Photos Animations (max 2)", True),
                    ("peintures_photos", "Slide 15 — Photos Peintures (max 2)", True),
                    ("raf_photos", "Slide 16 — Photos Parc Froid RAF (max 2)", True),
                ])

        m = kpis["mensuel"]
        st.subheader("Historique Long Terme (1993–2026)")
        st.image(dash_charts["st_hist"], width="stretch")

        col_m1, col_m2 = st.columns([1.3, 1])
        with col_m1:
            st.subheader("Synthèse par Segment (Mois)")
            st.dataframe(style_pct_df(m["seg_mois"], ["% A-1", "% Bud", "% A-2"]), width="stretch")
        with col_m2:
            st.subheader("Ventes Journalières (hl)")
            st.image(dash_charts["st_daily"], width="stretch")

        st.subheader("Stock Moyen Cageots & e-Leader")
        c_st1, c_st2 = st.columns(2)
        c_st1.image(dash_charts["st_cage"], width="stretch")
        c_st2.image(dash_charts["st_el"], width="stretch")

        c_tr1, c_tr2 = st.columns(2)
        with c_tr1:
            st.subheader("Peintures Murales")
            st.image(dash_charts["st_pm"], width="stretch")
        with c_tr2:
            st.subheader("Gestion Parc Froid (RAF)")
            st.dataframe(m["raf"], width="stretch")

    # =========================================================================
    # ONGLET 4 : EXPLORATEUR DATA WAREHOUSE
    # =========================================================================
    with tab_data:
        with st.expander("📥 Import Global Multi-Onglets & Modèle Excel", expanded=False):
            _render_tab_data_uploader(
                "global",
                "Classeur multi-onglets complet ou fichiers individuels",
                "Permet d'importer en une fois les 16 tables du Data Warehouse ou un export Power BI.",
            )

        st.subheader("Tables du Data Warehouse (`data/*.csv`)")
        csv_files = sorted([f for f in os.listdir(DATA_DIR) if f.endswith(".csv")])
        sel_tbl = st.selectbox("Choisir une table", csv_files)
        df_tbl = pd.read_csv(os.path.join(DATA_DIR, sel_tbl))
        st.write(f"**{sel_tbl}** — {len(df_tbl):,} lignes × {len(df_tbl.columns)} colonnes")
        st.dataframe(df_tbl.head(200), width="stretch")
        st.download_button(f"⬇️ Télécharger {sel_tbl}", df_tbl.to_csv(index=False).encode("utf-8-sig"),
                           file_name=sel_tbl, mime="text/csv")
if __name__ == "__main__":
    main()
