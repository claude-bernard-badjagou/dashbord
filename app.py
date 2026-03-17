"""
╔══════════════════════════════════════════════════════════════════════╗
║  Dashboard E-Commerce — Côte d'Ivoire                               ║
║  Stack : Streamlit · Pandas · Plotly Express · Plotly Graph Objects  ║
║                                                                      ║
║  Structure du fichier :                                              ║
║    1. Imports & configuration page                                   ║
║    2. Palette de couleurs                                            ║
║    3. CSS personnalisé                                               ║
║    4. Chargement & mise en cache des données                         ║
║    5. Préparation des données analytiques                            ║
║    6. Fonctions de construction des graphiques                       ║
║    7. Sidebar (filtres globaux)                                      ║
║    8. Onglets du tableau de bord                                     ║
║       8.1 Vue Générale                                               ║
║       8.2 Ventes & Produits                                          ║
║       8.3 Clients & CRM                                              ║
║       8.4 Logistique                                                 ║
║       8.5 Paiements                                                  ║
║       8.6 Marketing                                                  ║
║       8.7 Retours & SAV                                              ║
║       8.8 KPIs Mensuels                                              ║
╚══════════════════════════════════════════════════════════════════════╝

Déploiement Streamlit Cloud :
  1. Placer ce fichier (app.py) et Donnees_ecommerce.xlsx à la racine du dépôt GitHub
  2. Créer requirements.txt avec : streamlit pandas openpyxl plotly
  3. Connecter le dépôt sur share.streamlit.io → Deploy
"""

# ══════════════════════════════════════════════════════════════════════
# 1. IMPORTS & CONFIGURATION DE LA PAGE
# ══════════════════════════════════════════════════════════════════════

import streamlit as st          # Framework web principal — gère UI, état, routing
import pandas as pd             # Manipulation des DataFrames et agrégations
import plotly.express as px     # API haut niveau Plotly : graphiques en 1-2 lignes
import plotly.graph_objects as go  # API bas niveau : contrôle fin des traces
from plotly.subplots import make_subplots  # Sous-graphiques côte à côte dans une figure
import warnings
warnings.filterwarnings("ignore")  # Supprime les DeprecationWarnings non critiques

# Configuration globale de la page Streamlit — doit être le premier appel st.*
st.set_page_config(
    page_title="Dashboard E-Commerce CI",   # Titre affiché dans l'onglet du navigateur
    page_icon="📊",                          # Favicon emoji affiché dans l'onglet
    layout="wide",                           # Mode large : exploite toute la largeur de l'écran
    initial_sidebar_state="expanded",        # Sidebar ouverte par défaut pour accès immédiat aux filtres
)

# ══════════════════════════════════════════════════════════════════════
# 2. PALETTE DE COULEURS SOBRE
# ══════════════════════════════════════════════════════════════════════
# Principe : pas de couleurs saturées/criardes.
# Bleu ardoise, vert sauge, terracotta doux, ocre sable.
# Chaque constante est utilisée dans les graphiques ET le CSS pour cohérence totale.

PRIMARY   = "#5B8DB8"  # Bleu ardoise — accent principal (titres, lignes, barres primaires)
SECONDARY = "#8FA8C8"  # Bleu ardoise clair — accents secondaires, légendes
MUTED     = "#A9BFD4"  # Bleu pâle — éléments discrets (grilles, bordures légères)
GREEN     = "#6BAF8E"  # Vert sauge — indicateurs positifs, tendances haussières
AMBER     = "#B8A87A"  # Ocre/sable — états neutres ou intermédiaires
RED       = "#C0574F"  # Terracotta doux — alertes, indicateurs négatifs
BG_CARD   = "#1e2530"  # Fond des cartes (légèrement plus clair que le fond body)
BG_BODY   = "#14181e"  # Fond général de la page
TEXT_MAIN = "#dde4ed"  # Texte principal — blanc cassé pour limiter la fatigue visuelle
TEXT_MUTED = "#7a8a9a" # Texte secondaire — descriptions, labels discrets

# Palette catégorielle pour graphiques multi-séries (jusqu'à 8 catégories distinctes)
PALETTE = [PRIMARY, GREEN, AMBER, RED, SECONDARY, MUTED, "#9B8FC0", "#7AA89A"]

# ══════════════════════════════════════════════════════════════════════
# 3. CSS PERSONNALISÉ
# ══════════════════════════════════════════════════════════════════════
# On injecte du CSS via st.markdown(unsafe_allow_html=True) pour aller
# au-delà des options de thème native Streamlit.
# Les sélecteurs ciblent les classes internes de Streamlit (préfixe .stXxx).

st.markdown(f"""
<style>
/* ── Fond général ─────────────────────────────────── */
.stApp {{
    background-color: {BG_BODY};  /* Anthracite neutre — fond sobre */
    color: {TEXT_MAIN};
}}

/* ── Sidebar ──────────────────────────────────────── */
[data-testid="stSidebar"] {{
    background-color: #1a1f27;  /* Légèrement plus sombre que le body pour hiérarchie visuelle */
    border-right: 1px solid #2a3342;
}}
[data-testid="stSidebar"] .stMarkdown,
[data-testid="stSidebar"] label {{
    color: {TEXT_MAIN} !important;
}}

/* ── Onglets de navigation ────────────────────────── */
.stTabs [data-baseweb="tab-list"] {{
    background-color: #1a1f27;
    border-radius: 6px;
    padding: 4px 6px;
    gap: 4px;
}}
.stTabs [data-baseweb="tab"] {{
    color: {TEXT_MUTED};
    background-color: transparent;
    border-radius: 5px;
    padding: 8px 16px;
    font-size: 0.85rem;
    font-weight: 500;
    border: none;
}}
.stTabs [aria-selected="true"] {{
    background-color: {BG_CARD} !important;
    color: {PRIMARY} !important;
    border-bottom: 2px solid {PRIMARY} !important;
}}

/* ── Cartes KPI (metric) ──────────────────────────── */
[data-testid="stMetric"] {{
    background-color: {BG_CARD};
    border-radius: 10px;
    padding: 16px 20px;
    border-top: 3px solid {PRIMARY};  /* Accent coloré en haut de la carte */
}}
[data-testid="stMetric"] label {{
    color: {TEXT_MUTED} !important;
    font-size: 0.78rem !important;
    text-transform: uppercase;
    letter-spacing: 0.5px;
}}
[data-testid="stMetricValue"] {{
    color: {TEXT_MAIN} !important;
    font-size: 1.5rem !important;
    font-weight: 700 !important;
}}
[data-testid="stMetricDelta"] {{
    font-size: 0.8rem !important;
}}

/* ── Divider ──────────────────────────────────────── */
hr {{
    border-color: #2a3342;
    margin: 8px 0 16px 0;
}}

/* ── Blocs d'alerte et d'insight HTML ────────────── */
.insight-box {{
    background-color: {BG_CARD};
    border-left: 3px solid {PRIMARY};
    border-radius: 0 8px 8px 0;
    padding: 12px 16px;
    margin-bottom: 16px;
    font-size: 0.85rem;
    color: {TEXT_MAIN};
    line-height: 1.6;
}}
.alert-box {{
    background-color: rgba(192, 87, 79, 0.10);
    border: 1px solid rgba(192, 87, 79, 0.35);
    border-radius: 8px;
    padding: 12px 16px;
    margin-bottom: 16px;
    font-size: 0.83rem;
    color: #e0a09b;
    line-height: 1.6;
}}
.kpi-accent {{ color: {PRIMARY}; font-weight: 600; }}
.kpi-green  {{ color: {GREEN};   font-weight: 600; }}
.kpi-red    {{ color: {RED};     font-weight: 600; }}

/* ── Plotly charts : fond transparent ───────────── */
.js-plotly-plot .plotly .main-svg {{
    background: transparent !important;
}}

/* ── Dataframe ────────────────────────────────────── */
[data-testid="stDataFrame"] {{
    background-color: {BG_CARD};
    border-radius: 8px;
}}

/* ── En-tête principal ────────────────────────────── */
.page-header {{
    padding: 10px 0 20px 0;
    border-bottom: 1px solid #2a3342;
    margin-bottom: 24px;
}}
.page-title {{
    font-size: 1.6rem;
    font-weight: 700;
    color: {TEXT_MAIN};
    margin: 0;
}}
.page-subtitle {{
    font-size: 0.85rem;
    color: {TEXT_MUTED};
    margin-top: 4px;
}}
</style>
""", unsafe_allow_html=True)  # unsafe_allow_html requis pour injecter du CSS brut dans Streamlit

# ══════════════════════════════════════════════════════════════════════
# 4. CHARGEMENT & MISE EN CACHE DES DONNÉES
# ══════════════════════════════════════════════════════════════════════
# @st.cache_data mémoïse le résultat de la fonction sur disque.
# Tant que le fichier source ne change pas, les données ne sont relues qu'une fois
# au démarrage — indispensable pour la performance avec des fichiers Excel volumineux.

@st.cache_data
def load_data():
    """
    Charge et retourne toutes les tables du fichier Excel en un dictionnaire de DataFrames.
    Le décorateur @st.cache_data garantit que la lecture disque ne se fait qu'une seule fois
    par session Streamlit, puis le résultat est servi depuis le cache mémoire.
    """
    FILE = "Donnees_ecommerce.xlsx"  # Fichier placé à la racine du dépôt GitHub (même niveau que app.py)
    xl = pd.ExcelFile(FILE)          # Ouverture sans chargement immédiat — économise la mémoire
    return {s: pd.read_excel(FILE, sheet_name=s) for s in xl.sheet_names}  # Dict {nom_onglet: DataFrame}

# Chargement effectif avec gestion d'erreur explicite
try:
    dfs = load_data()  # Appel de la fonction cachée — lecture réelle seulement au premier appel
except FileNotFoundError:
    # Affiche un message d'erreur clair si le fichier est absent du dépôt
    st.error("❌ Fichier **Donnees_ecommerce.xlsx** introuvable. Placez-le à la racine du dépôt GitHub.")
    st.stop()  # Arrête l'exécution du script Streamlit pour éviter les erreurs en cascade

# Extraction des tables dans des variables nommées pour lisibilité du code
t1  = dfs["T1_Commandes"]        # 495 lignes — transactions (cœur analytique)
t2  = dfs["T2_Clients"]          # 297 lignes — base CRM clients
t3  = dfs["T3_Vendeurs"]         # 25 lignes  — vendeurs marketplace
t4  = dfs["T4_Produits"]         # 200 lignes — catalogue produits
t5  = dfs["T5_Logistique"]       # 450 lignes — livraisons et transporteurs
t6  = dfs["T6_Paiements"]        # 480 lignes — transactions financières
t7  = dfs["T7_Marketing"]        # 25 lignes  — campagnes marketing
t8  = dfs["T8_Retours"]          # 120 lignes — retours et SAV
t9  = dfs["T9_KPI_Mensuel"]      # 24 lignes  — KPIs agrégés par mois (2023-2024)
t10 = dfs["T10_PickUp_Stations"] # 54 lignes  — réseau de points de retrait

# ══════════════════════════════════════════════════════════════════════
# 5. PRÉPARATION DES DONNÉES ANALYTIQUES
# ══════════════════════════════════════════════════════════════════════
# Toutes les transformations sont effectuées ici, en dehors des fonctions
# de graphiques, pour séparer clairement la logique métier du rendu visuel.

# ── 5.1 KPIs globaux ───────────────────────────────────────────────
ca_total     = t1["Montant_FCFA"].sum()           # CA brut cumulé sur toute la période
nb_commandes = len(t1)                             # Volume total de commandes (inclut annulées/retournées)
panier_moyen = t1["Montant_FCFA"].mean()           # Valeur panier moyen — indicateur de positionnement prix
taux_retour  = len(t8) / len(t1) * 100            # % de commandes ayant généré un retour
nb_clients   = len(t2)                             # Clients uniques dans la base CRM
note_sat     = t1["Note_Satisfaction"].mean()      # Note satisfaction moyenne /5

# ── 5.2 Fusion commandes × clients (analyses croisées) ─────────────
merge_cg = t1.merge(t2[["ID_Client", "Genre"]], on="ID_Client", how="left")
# LEFT JOIN : on conserve toutes les commandes même si le client n'est plus dans la base CRM

# ── 5.3 Évolution mensuelle du CA ──────────────────────────────────
t9_s = t9.sort_values(["Année", "Mois"]).copy()  # Tri chronologique obligatoire pour courbe temporelle cohérente
t9_s["Label"] = t9_s["Mois"].astype(str) + "/" + t9_s["Année"].astype(str)  # Label "M/AAAA" pour axe X

# ── 5.4 CA par catégorie ───────────────────────────────────────────
ca_cat = (
    t1.groupby("Catégorie")["Montant_FCFA"]
    .sum().reset_index()
    .sort_values("Montant_FCFA", ascending=True)  # Tri croissant pour barres horizontales (la plus grande en haut)
)
ca_cat["CA_M"] = (ca_cat["Montant_FCFA"] / 1e6).round(2)  # Conversion millions FCFA

# ── 5.5 Statuts commandes ─────────────────────────────────────────
statut_df = t1["Statut_Commande"].value_counts().reset_index()
statut_df.columns = ["Statut", "Nb"]
statut_df["Statut"] = statut_df["Statut"].replace({"Livre": "Livré"})  # Unification orthographique du même statut
statut_df = statut_df.groupby("Statut")["Nb"].sum().reset_index()       # Fusion après correction

# ── 5.6 Performance logistique par partenaire ─────────────────────
log_perf = (
    t5.groupby("Partenaire_Logistique")
    .agg(
        nb=("ID_Livraison", "count"),                                   # Volume total de livraisons
        livres=("Statut_Livraison", lambda x: (x == "Livré").sum())     # Livraisons effectivement réussies
    ).reset_index()
)
log_perf["taux_livraison"] = (log_perf["livres"] / log_perf["nb"] * 100).round(1)  # KPI principal partenaire
log_perf = log_perf.sort_values("taux_livraison", ascending=True)  # Tri pour classement visuel

# ── 5.7 Modes de paiement ─────────────────────────────────────────
pay_df = t6["Mode_Paiement"].value_counts().reset_index()
pay_df.columns = ["Mode", "Nb"]
pay_df = pay_df.sort_values("Nb", ascending=True)  # Tri croissant pour barres horizontales

# ── 5.8 Motifs de retour ──────────────────────────────────────────
motifs_df = t8["Motif_Retour"].value_counts().reset_index()
motifs_df.columns = ["Motif", "Nb"]
motifs_df = motifs_df[motifs_df["Motif"] != "Non renseigné"]  # Exclure valeurs non informatives
motifs_df = motifs_df.sort_values("Nb", ascending=True)

# ── 5.9 Campagnes marketing ───────────────────────────────────────
mkt = t7[["Nom_Campagne", "Canal_Marketing", "ROI_Pct", "CA_Généré_FCFA", "Budget_Dépensé_FCFA"]].copy()
mkt["CA_M"]     = (mkt["CA_Généré_FCFA"]    / 1e6).round(1)   # CA en millions (taille des bulles)
mkt["Budget_M"] = (mkt["Budget_Dépensé_FCFA"] / 1e6).round(2)  # Budget en millions (axe X)

# ── 5.10 Segments clients & fidélité ─────────────────────────────
seg_df = t2["Segment_Client"].value_counts().reset_index()
seg_df.columns = ["Segment", "Nb"]

fid_df = t2["Statut_Fidélité"].value_counts().reset_index()
fid_df.columns = ["Fidélité", "Nb"]

# ── 5.11 Top 8 villes par CA ──────────────────────────────────────
villes_df = (
    t1.groupby("Ville_Livraison")["Montant_FCFA"]
    .sum().reset_index()
    .sort_values("Montant_FCFA", ascending=False).head(8)  # Top 8 : loi de Pareto géographique
)
villes_df["CA_M"] = (villes_df["Montant_FCFA"] / 1e6).round(2)

# ── 5.12 Top 8 vendeurs par CA mensuel ───────────────────────────
top_v = (
    t3.sort_values("CA_Mensuel_FCFA", ascending=False).head(8)
    [["Nom_Boutique", "CA_Mensuel_FCFA", "Note_Vendeur", "Taux_Annulation_Pct"]]
    .fillna({"Note_Vendeur": 0})  # NaN → 0 pour éviter les trous dans les graphiques
)
top_v["CA_M"] = (top_v["CA_Mensuel_FCFA"] / 1e6).round(2)

# ── 5.13 Pick-Up Stations par ville ──────────────────────────────
pus_ville = (
    t10.groupby("Ville")
    .agg(nb=("ID_PUS", "count"), util=("Taux_Utilisation_Pct", "mean"), colis=("Nb_Colis_Traités_Mois", "sum"))
    .reset_index()
    .sort_values("colis", ascending=False).head(10)  # Top 10 villes par volume mensuel
)
pus_ville["util"] = pus_ville["util"].round(1)

# ── 5.14 Canaux d'acquisition ────────────────────────────────────
canal_df = t1["Canal_Acquisition"].value_counts().reset_index()
canal_df.columns = ["Canal", "Nb"]
canal_df = canal_df[canal_df["Canal"] != "Non renseigné"]  # Valeur sans contenu informationnel

# ── 5.15 CA par genre ────────────────────────────────────────────
genre_ca = merge_cg.groupby("Genre")["Montant_FCFA"].sum().reset_index()
genre_ca["CA_M"] = (genre_ca["Montant_FCFA"] / 1e6).round(1)

# ── 5.16 NPS mensuel ─────────────────────────────────────────────
nps_data = t9_s.dropna(subset=["NPS_Score"])  # Suppression des mois sans mesure NPS

# ══════════════════════════════════════════════════════════════════════
# 6. FONCTIONS UTILITAIRES DE MISE EN FORME
# ══════════════════════════════════════════════════════════════════════

def fmt_fcfa(val: float) -> str:
    """
    Formate un montant en FCFA en notation abrégée lisible.
    Seuils : ≥1 Mrd → 'X.X Mrd FCFA' | ≥1 M → 'X.X M FCFA' | sinon valeur brute.
    Utilisé dans les métriques KPI pour éviter les grands nombres peu lisibles.
    """
    if val >= 1e9:
        return f"{val/1e9:.1f} Mrd FCFA"   # Milliards : rare mais possible pour CA agrégé
    if val >= 1e6:
        return f"{val/1e6:.1f} M FCFA"     # Millions : cas le plus fréquent pour ce dataset
    return f"{val:,.0f} FCFA"               # Valeur brute avec séparateur milliers

def apply_chart_layout(fig, height: int = 380):
    """
    Applique la charte graphique commune à TOUTES les figures Plotly.
    Centralise : fond transparent, police, couleurs de grille, marges.
    Appeler cette fonction sur chaque figure pour cohérence visuelle totale.
    """
    fig.update_layout(
        height=height,                           # Hauteur en pixels — ajustable selon le contexte
        paper_bgcolor="rgba(0,0,0,0)",           # Fond de la figure : transparent (hérite du fond Streamlit)
        plot_bgcolor="rgba(0,0,0,0)",            # Fond de la zone de tracé : transparent
        font=dict(color=TEXT_MAIN, size=12),     # Police globale : couleur claire sur fond sombre
        margin=dict(t=40, b=40, l=10, r=10),    # Marges réduites pour maximiser l'espace graphique
        legend=dict(
            bgcolor="rgba(0,0,0,0)",            # Fond légende transparent
            font=dict(color=TEXT_MAIN, size=11)  # Police légende lisible
        ),
    )
    # Grilles très discrètes : visibles mais non distrayantes
    fig.update_xaxes(
        gridcolor="rgba(255,255,255,0.05)",      # Grille X quasi-invisible
        zerolinecolor="rgba(255,255,255,0.10)",  # Ligne zéro légèrement plus visible
        tickfont=dict(color=TEXT_MUTED),         # Labels axe X en gris discret
        title_font=dict(color=TEXT_MUTED),
    )
    fig.update_yaxes(
        gridcolor="rgba(255,255,255,0.05)",
        zerolinecolor="rgba(255,255,255,0.10)",
        tickfont=dict(color=TEXT_MUTED),
        title_font=dict(color=TEXT_MUTED),
    )
    return fig  # Retourne la figure modifiée pour chaînage éventuel

# ══════════════════════════════════════════════════════════════════════
# 7. SIDEBAR — FILTRES GLOBAUX
# ══════════════════════════════════════════════════════════════════════
# Les filtres modifient les DataFrames utilisés dans les onglets.
# Streamlit re-exécute le script entier à chaque interaction — les filtres
# sont appliqués dynamiquement sans rechargement de page.

with st.sidebar:
    st.markdown(f"## 📊 Dashboard E-Commerce CI")  # Titre sidebar
    st.markdown(f"<small style='color:{TEXT_MUTED}'>Données 2023 – 2024 · 10 tables</small>", unsafe_allow_html=True)
    st.divider()

    st.markdown("### 🎛️ Filtres globaux")

    # Filtre Année — permet de restreindre l'analyse à 2023, 2024, ou les deux
    annees_dispo = sorted(t9["Année"].unique().tolist())  # Liste des années présentes dans les KPI mensuels
    annees_sel = st.multiselect(
        "Année",
        options=annees_dispo,
        default=annees_dispo,  # Toutes les années sélectionnées par défaut
        help="Filtre les KPIs mensuels et l'évolution du CA"
    )

    # Filtre Zone géographique — segmentation Abidjan vs Intérieur du pays
    zones_dispo = sorted(t1["Zone"].dropna().unique().tolist())
    zones_sel = st.multiselect(
        "Zone géographique",
        options=zones_dispo,
        default=zones_dispo,
        help="Filtre les commandes par zone de livraison"
    )

    # Filtre Catégorie produit — analyse par vertical
    cats_dispo = sorted(t1["Catégorie"].dropna().unique().tolist())
    cats_sel = st.multiselect(
        "Catégorie produit",
        options=cats_dispo,
        default=cats_dispo,
        help="Restreint les ventes à des catégories spécifiques"
    )

    st.divider()
    # Métriques de résumé dans la sidebar pour visibilité permanente
    st.markdown(f"<small style='color:{TEXT_MUTED}'>Commandes filtrées</small>", unsafe_allow_html=True)

    # Application des filtres sur t1 (commandes) — utilisé dans tous les onglets
    t1_f = t1[
        t1["Zone"].isin(zones_sel) &       # Filtre zone géographique
        t1["Catégorie"].isin(cats_sel)     # Filtre catégorie produit
    ].copy()  # .copy() évite les SettingWithCopyWarning lors des manipulations ultérieures

    # Application des filtres sur t9 (KPIs mensuels)
    t9_f = t9[t9["Année"].isin(annees_sel)].sort_values(["Année", "Mois"]).copy()
    t9_f["Label"] = t9_f["Mois"].astype(str) + "/" + t9_f["Année"].astype(str)

    st.metric("Commandes", f"{len(t1_f):,}")     # Nombre de commandes après filtrage
    st.metric("CA filtré", fmt_fcfa(t1_f["Montant_FCFA"].sum()))  # CA correspondant

    st.divider()
    st.markdown(f"<small style='color:{TEXT_MUTED}'>v1.0 · Streamlit + Plotly</small>", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════
# 8. EN-TÊTE PRINCIPAL
# ══════════════════════════════════════════════════════════════════════

st.markdown("""
<div class="page-header">
    <p class="page-title">📊 Dashboard E-Commerce — Côte d'Ivoire</p>
    <p class="page-subtitle">Analyse BI complète · 10 tables · 2 315 enregistrements · 2023 – 2024</p>
</div>
""", unsafe_allow_html=True)  # HTML minimal pour le titre — nécessaire pour le style personnalisé

# ══════════════════════════════════════════════════════════════════════
# 9. ONGLETS PRINCIPAUX
# ══════════════════════════════════════════════════════════════════════
# st.tabs() crée des onglets natifs Streamlit.
# Chaque onglet est un bloc with : son contenu n'est rendu que lorsqu'il est actif.

tabs = st.tabs([
    "🏠 Vue Générale",
    "📦 Ventes & Produits",
    "👥 Clients & CRM",
    "🚚 Logistiques",
    "💳 Paiements",
    "📣 Marketing",
    "↩️ Retours & SAV",
    "📈 KPIs Mensuels",
])

# ──────────────────────────────────────────────────────────────────────
# 9.1 VUE GÉNÉRALE
# ──────────────────────────────────────────────────────────────────────
with tabs[0]:

    # ── KPIs globaux (recalculés sur les données filtrées) ───────────
    ca_f       = t1_f["Montant_FCFA"].sum()         # CA filtré selon les sélections sidebar
    pm_f       = t1_f["Montant_FCFA"].mean()         # Panier moyen filtré
    sat_f      = t1_f["Note_Satisfaction"].mean()    # Satisfaction moyenne filtrée
    # Taux de retour filtré : retours dont l'ID commande est dans les commandes filtrées
    ret_f_ids  = set(t1_f["ID_Commande"])
    taux_ret_f = len(t8[t8["ID_Commande"].isin(ret_f_ids)]) / len(t1_f) * 100 if len(t1_f) else 0

    # Affichage sur 6 colonnes — st.metric génère automatiquement les cartes KPI stylisées
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("💰 CA Total",      fmt_fcfa(ca_f))                       # Chiffre d'affaires brut
    k2.metric("🛒 Commandes",     f"{len(t1_f):,}")                     # Volume de commandes
    k3.metric("🎯 Panier Moyen",  fmt_fcfa(pm_f) if len(t1_f) else "–") # Valeur moyenne par commande
    k4.metric("↩️ Taux Retour",   f"{taux_ret_f:.1f}%")                 # Signal qualité produit
    k5.metric("👥 Clients",       f"{len(t2):,}")                       # Clients CRM (non filtré : global)
    k6.metric("⭐ Satisfaction",  f"{sat_f:.2f}/5" if len(t1_f) else "–")  # NPS proxy

    st.divider()

    # ── Insight contextuel ───────────────────────────────────────────
    st.markdown(f"""
    <div class="insight-box">
        Le CA filtré atteint <span class="kpi-accent">{fmt_fcfa(ca_f)}</span> pour
        <span class="kpi-accent">{len(t1_f):,} commandes</span>.
        Le panier moyen de <span class="kpi-accent">{fmt_fcfa(pm_f)}</span> positionne la plateforme
        sur un segment moyen-supérieur. Un taux de retour à
        <span class="kpi-red">{taux_ret_f:.1f}%</span> constitue le principal signal d'alerte opérationnel.
    </div>
    """, unsafe_allow_html=True)

    # ── Graphique 1 : Évolution CA brut vs CA net ────────────────────
    fig_ca = go.Figure()
    fig_ca.add_trace(go.Scatter(
        x=t9_f["Label"],
        y=t9_f["CA_Brut_FCFA"] / 1e6,       # Conversion en millions pour lisibilité axe Y
        mode="lines+markers",                 # Ligne + points : chaque mois visible
        name="CA Brut",
        fill="tozeroy",                       # Remplissage depuis la courbe jusqu'à y=0 (area chart)
        line=dict(color=PRIMARY, width=2),
        fillcolor=f"rgba(91,141,184,0.12)",   # Bleu ardoise très transparent pour ne pas saturer
        marker=dict(size=5, color=PRIMARY),
    ))
    fig_ca.add_trace(go.Scatter(
        x=t9_f["Label"],
        y=t9_f["CA_Net_FCFA"] / 1e6,
        mode="lines+markers",
        name="CA Net",
        fill="tozeroy",
        line=dict(color=GREEN, width=2),
        fillcolor="rgba(107,175,142,0.10)",   # Vert sauge très transparent
        marker=dict(size=5, color=GREEN),
    ))
    fig_ca.update_layout(
        title="Évolution mensuelle CA Brut vs CA Net (M FCFA)",
        xaxis_title="Mois",
        yaxis_title="Montant (M FCFA)",
        hovermode="x unified",                # Tooltip groupé : affiche les 2 valeurs au même survol
        legend=dict(orientation="h", y=1.12), # Légende horizontale au-dessus pour ne pas empiéter sur le graphique
    )
    apply_chart_layout(fig_ca, height=380)
    fig_ca.update_xaxes(tickangle=45)  # Rotation des labels pour éviter le chevauchement
    st.plotly_chart(fig_ca, use_container_width=True)  # use_container_width : s'adapte à la largeur de la colonne

    # ── Ligne 2 : Statuts commandes + CA par genre ───────────────────
    col1, col2 = st.columns(2)

    with col1:
        # Recalcul statuts sur données filtrées
        st_f = t1_f["Statut_Commande"].value_counts().reset_index()
        st_f.columns = ["Statut", "Nb"]
        st_f["Statut"] = st_f["Statut"].replace({"Livre": "Livré"})  # Normalisation orthographique
        st_f = st_f.groupby("Statut")["Nb"].sum().reset_index()

        fig_statut = px.pie(
            st_f, values="Nb", names="Statut",
            hole=0.55,  # Donut : laisse de l'espace central pour une annotation éventuelle
            title="Répartition des statuts de commandes",
            color_discrete_sequence=[PRIMARY, GREEN, RED, SECONDARY, MUTED],
        )
        fig_statut.update_traces(
            textposition="outside",           # Étiquettes à l'extérieur pour ne pas surcharger
            textinfo="percent+label",         # Affiche % ET libellé pour chaque tranche
            pull=[0.03] * len(st_f),          # Légère séparation des tranches : meilleure lisibilité
        )
        fig_statut.update_layout(legend=dict(orientation="h", y=-0.15))
        apply_chart_layout(fig_statut, height=360)
        st.plotly_chart(fig_statut, use_container_width=True)

    with col2:
        # CA par genre sur données filtrées
        g_f = merge_cg[merge_cg["ID_Commande"].isin(t1_f["ID_Commande"])]
        g_ca = g_f.groupby("Genre")["Montant_FCFA"].sum().reset_index()
        g_ca["CA_M"] = (g_ca["Montant_FCFA"] / 1e6).round(1)

        fig_genre = px.pie(
            g_ca, values="CA_M", names="Genre",
            hole=0.55,
            title="Répartition du CA par genre client",
            color_discrete_sequence=[PRIMARY, SECONDARY],  # Deux tons d'ardoise — distinction douce
        )
        fig_genre.update_traces(
            textposition="outside",
            texttemplate="%{label}<br>%{percent}",  # Label + % sur deux lignes pour lisibilité
        )
        fig_genre.update_layout(legend=dict(orientation="h", y=-0.15))
        apply_chart_layout(fig_genre, height=360)
        st.plotly_chart(fig_genre, use_container_width=True)

# ──────────────────────────────────────────────────────────────────────
# 9.2 VENTES & PRODUITS
# ──────────────────────────────────────────────────────────────────────
with tabs[1]:

    st.markdown(f"""
    <div class="insight-box">
        <strong>Analyse :</strong> L'<span class="kpi-accent">Informatique</span> et
        l'<span class="kpi-accent">Électroménager</span> dominent le CA (~13% chacun).
        Géographiquement, <span class="kpi-accent">Gagnoa</span> et
        <span class="kpi-accent">Korhogo</span> surpassent les zones d'Abidjan,
        révélant un fort potentiel régional à exploiter.
    </div>
    """, unsafe_allow_html=True)

    # Recalcul CA par catégorie sur données filtrées
    ca_cat_f = (
        t1_f.groupby("Catégorie")["Montant_FCFA"]
        .sum().reset_index()
        .sort_values("Montant_FCFA", ascending=True)  # Tri croissant : plus grande barre en haut
    )
    ca_cat_f["CA_M"] = (ca_cat_f["Montant_FCFA"] / 1e6).round(2)

    fig_cat = px.bar(
        ca_cat_f, x="CA_M", y="Catégorie",
        orientation="h",                              # Horizontal : libellés longs lisibles
        title="Chiffre d'affaires par catégorie (M FCFA)",
        color="CA_M",
        color_continuous_scale=[[0, BG_CARD], [1, PRIMARY]],  # Dégradé sobre : fond carte → bleu ardoise
        text="CA_M",
    )
    fig_cat.update_traces(
        texttemplate="%{text:.1f}M",   # Format "X.XM" — compact et lisible
        textposition="outside",        # À l'extérieur pour ne pas masquer la barre
    )
    fig_cat.update_layout(
        coloraxis_showscale=False,  # Cache l'échelle de couleur : redondante avec les étiquettes
        title="Chiffre d'affaires par catégorie (M FCFA)",
    )
    apply_chart_layout(fig_cat, height=420)
    st.plotly_chart(fig_cat, use_container_width=True)

    # Top 8 villes recalculé sur données filtrées
    v_f = (
        t1_f.groupby("Ville_Livraison")["Montant_FCFA"]
        .sum().reset_index()
        .sort_values("Montant_FCFA", ascending=False).head(8)
    )
    v_f["CA_M"] = (v_f["Montant_FCFA"] / 1e6).round(2)

    fig_villes = px.bar(
        v_f, x="Ville_Livraison", y="CA_M",
        title="Top 8 villes — CA de livraison (M FCFA)",
        color="CA_M",
        color_continuous_scale=[[0, BG_CARD], [1, PRIMARY]],
        text="CA_M",
    )
    fig_villes.update_traces(texttemplate="%{text:.1f}M", textposition="outside")
    fig_villes.update_layout(
        coloraxis_showscale=False,
        xaxis_title="Ville",
        yaxis_title="CA (M FCFA)",
    )
    apply_chart_layout(fig_villes, height=370)
    st.plotly_chart(fig_villes, use_container_width=True)

# ──────────────────────────────────────────────────────────────────────
# 9.3 CLIENTS & CRM
# ──────────────────────────────────────────────────────────────────────
with tabs[2]:

    st.markdown(f"""
    <div class="insight-box">
        <strong>Analyse :</strong> Les segments <span class="kpi-accent">VIP</span> et
        <span class="kpi-accent">Premium</span> représentent 67% combinés de la base,
        signe d'une plateforme mature. Le taux de rétention oscille entre
        <span class="kpi-red">56%</span> et <span class="kpi-green">77%</span> selon les mois —
        les creux coïncident souvent avec les périodes de fort volume (saturation opérationnelle).
    </div>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns(2)

    with col1:
        # Double donut segments clients — figure avec sous-graphiques côte à côte
        fig_seg = make_subplots(
            rows=1, cols=2,
            specs=[[{"type": "pie"}, {"type": "pie"}]],       # Deux camemberts dans une figure
            subplot_titles=["Segments CRM", "Statut de fidélité"]
        )
        fig_seg.add_trace(go.Pie(
            labels=seg_df["Segment"], values=seg_df["Nb"],
            hole=0.5,
            marker_colors=[PRIMARY, GREEN, AMBER, RED, SECONDARY],  # Couleurs cohérentes avec la charte
            textinfo="percent+label",
            textposition="outside",
        ), row=1, col=1)
        fig_seg.add_trace(go.Pie(
            labels=fid_df["Fidélité"], values=fid_df["Nb"],
            hole=0.5,
            # Or doux / argent gris / bronze sable : codes fidélité universels, tons sobres
            marker_colors=["#B8A87A", "#A9BFD4", "#8FA8C8", "#D0D0D0", GREEN],
            textinfo="percent+label",
            textposition="outside",
        ), row=1, col=2)
        fig_seg.update_layout(
            title="Segmentation & Fidélité clients",
            legend=dict(orientation="h", y=-0.15),
        )
        apply_chart_layout(fig_seg, height=400)
        st.plotly_chart(fig_seg, use_container_width=True)

    with col2:
        # Source d'acquisition clients
        src_df = t2["Source_Acquisition"].value_counts().reset_index()
        src_df.columns = ["Source", "Nb"]
        fig_src = px.bar(
            src_df.sort_values("Nb", ascending=True),
            x="Nb", y="Source", orientation="h",
            title="Source d'acquisition des clients",
            color="Nb",
            color_continuous_scale=[[0, BG_CARD], [1, GREEN]],
            text="Nb",
        )
        fig_src.update_traces(textposition="outside")
        fig_src.update_layout(coloraxis_showscale=False)
        apply_chart_layout(fig_src, height=400)
        st.plotly_chart(fig_src, use_container_width=True)

    # Acquisition vs Rétention (double axe Y) — graphique pleine largeur
    fig_acq = make_subplots(specs=[[{"secondary_y": True}]])
    # Double axe Y nécessaire : nb clients (axe gauche, entiers) vs taux % (axe droit)
    fig_acq.add_trace(go.Bar(
        x=t9_f["Label"],
        y=t9_f["Nb_Nouveaux_Clients"],
        name="Nouveaux clients",
        marker_color=PRIMARY,
        opacity=0.75,
    ), secondary_y=False)
    fig_acq.add_trace(go.Scatter(
        x=t9_f["Label"],
        y=t9_f["Taux_Rétention_Clients_Pct"],
        mode="lines+markers",
        name="Taux rétention (%)",
        line=dict(color=GREEN, width=2),
        marker=dict(size=6, color=GREEN),
    ), secondary_y=True)   # Courbe sur l'axe Y droit (pourcentage)
    fig_acq.update_layout(
        title="Acquisition vs Rétention clients — 2023/2024",
        hovermode="x unified",
        legend=dict(orientation="h", y=1.12),
    )
    fig_acq.update_yaxes(title_text="Nb Nouveaux Clients", secondary_y=False, gridcolor="rgba(255,255,255,0.05)")
    fig_acq.update_yaxes(title_text="Taux Rétention (%)", secondary_y=True)
    apply_chart_layout(fig_acq, height=370)
    fig_acq.update_xaxes(tickangle=45)
    st.plotly_chart(fig_acq, use_container_width=True)

# ──────────────────────────────────────────────────────────────────────
# 9.4 LOGISTIQUE
# ──────────────────────────────────────────────────────────────────────
with tabs[3]:

    st.markdown("""
    <div class="alert-box">
        ⚠️ <strong>Alerte critique :</strong> Tous les partenaires logistiques affichent des taux de livraison
        <strong>inférieurs à 36%</strong>. Ce niveau est anormalement bas et constitue probablement la première
        cause de retours et d'insatisfaction. Une revue contractuelle avec SLA minimum (ex : 70%) est urgente.
    </div>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns([3, 2])

    with col1:
        # Taux de livraison par partenaire — barre horizontale avec gradient de performance
        fig_log = px.bar(
            log_perf, x="taux_livraison", y="Partenaire_Logistique",
            orientation="h",
            title="Taux de livraison réussie par partenaire (%)",
            color="taux_livraison",
            # Gradient : terracotta (mauvais) → sable (moyen) → vert sauge (bon)
            color_continuous_scale=[[0, RED], [0.5, AMBER], [1, GREEN]],
            text="taux_livraison",
        )
        fig_log.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        # Ligne de moyenne : benchmark visuel immédiat
        moy_log = log_perf["taux_livraison"].mean()
        fig_log.add_vline(
            x=moy_log, line_dash="dash", line_color=TEXT_MUTED, opacity=0.6,
            annotation_text=f"Moy: {moy_log:.1f}%",
            annotation_font_color=TEXT_MUTED,
        )
        fig_log.update_layout(coloraxis_showscale=False, xaxis_range=[0, 50])
        apply_chart_layout(fig_log, height=380)
        st.plotly_chart(fig_log, use_container_width=True)

    with col2:
        # Répartition des modes de livraison
        mode_liv = t5["Mode_Livraison"].value_counts().reset_index()
        mode_liv.columns = ["Mode", "Nb"]
        fig_mode = px.pie(
            mode_liv, values="Nb", names="Mode",
            hole=0.5,
            title="Modes de livraison",
            color_discrete_sequence=PALETTE,
        )
        fig_mode.update_traces(textposition="outside", textinfo="percent+label")
        fig_mode.update_layout(legend=dict(orientation="h", y=-0.2))
        apply_chart_layout(fig_mode, height=380)
        st.plotly_chart(fig_mode, use_container_width=True)

    # Pick-Up Stations par ville — pleine largeur
    fig_pus = px.bar(
        pus_ville.sort_values("colis", ascending=True),
        x="colis", y="Ville",
        orientation="h",
        title="Pick-Up Stations — Volume mensuel de colis (Top 10 villes) · Couleur = taux d'utilisation",
        color="util",
        color_continuous_scale=[[0, BG_CARD], [1, PRIMARY]],  # Plus foncé = plus utilisé
        text="colis",
        labels={"colis": "Colis/mois", "util": "Utilisation (%)"},
    )
    fig_pus.update_traces(textposition="outside")
    fig_pus.update_layout(coloraxis_colorbar=dict(title="Util. %", len=0.5))
    apply_chart_layout(fig_pus, height=400)
    st.plotly_chart(fig_pus, use_container_width=True)

# ──────────────────────────────────────────────────────────────────────
# 9.5 PAIEMENTS
# ──────────────────────────────────────────────────────────────────────
with tabs[4]:

    st.markdown(f"""
    <div class="insight-box">
        La <span class="kpi-accent">Carte Bancaire</span> reste le mode dominant mais de peu.
        Les <span class="kpi-accent">Mobile Money</span> (Moov, MTN, Orange, Wave) représentent
        collectivement ~44% des transactions — confirment leur rôle stratégique en Côte d'Ivoire.
        <span class="kpi-accent">JumiaPay</span> doit être boosté pour réduire les commissions tierces.
    </div>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns(2)

    with col1:
        # Recalcul modes de paiement sur commandes filtrées
        pay_f = t6[t6["ID_Commande"].isin(t1_f["ID_Commande"])]
        pay_cnt = pay_f["Mode_Paiement"].value_counts().reset_index()
        pay_cnt.columns = ["Mode", "Nb"]

        fig_pay = px.bar(
            pay_cnt.sort_values("Nb", ascending=True),
            x="Nb", y="Mode", orientation="h",
            title="Volume de transactions par mode de paiement",
            color="Nb",
            color_continuous_scale=[[0, BG_CARD], [1, PRIMARY]],
            text="Nb",
        )
        fig_pay.update_traces(textposition="outside")
        fig_pay.update_layout(coloraxis_showscale=False)
        apply_chart_layout(fig_pay, height=370)
        st.plotly_chart(fig_pay, use_container_width=True)

    with col2:
        # Statut paiement
        stat_pay = pay_f["Statut_Paiement"].value_counts().reset_index()
        stat_pay.columns = ["Statut", "Nb"]
        fig_spay = px.pie(
            stat_pay, values="Nb", names="Statut",
            hole=0.5,
            title="Statuts des paiements",
            color_discrete_sequence=[GREEN, AMBER, RED, PRIMARY],
        )
        fig_spay.update_traces(textposition="outside", textinfo="percent+label")
        fig_spay.update_layout(legend=dict(orientation="h", y=-0.2))
        apply_chart_layout(fig_spay, height=370)
        st.plotly_chart(fig_spay, use_container_width=True)

    # Remboursements par mode de paiement
    rbt = pay_f[pay_f["Remboursé_OuiNon"] == "Oui"]["Mode_Paiement"].value_counts().reset_index()
    rbt.columns = ["Mode", "Nb_Remboursements"]
    if len(rbt) > 0:
        fig_rbt = px.bar(
            rbt.sort_values("Nb_Remboursements", ascending=True),
            x="Nb_Remboursements", y="Mode", orientation="h",
            title="Remboursements par mode de paiement",
            color="Nb_Remboursements",
            color_continuous_scale=[[0, BG_CARD], [1, RED]],  # Rouge : signal d'alerte coût
            text="Nb_Remboursements",
        )
        fig_rbt.update_traces(textposition="outside")
        fig_rbt.update_layout(coloraxis_showscale=False)
        apply_chart_layout(fig_rbt, height=320)
        st.plotly_chart(fig_rbt, use_container_width=True)

# ──────────────────────────────────────────────────────────────────────
# 9.6 MARKETING
# ──────────────────────────────────────────────────────────────────────
with tabs[5]:

    st.markdown(f"""
    <div class="insight-box">
        <strong>Top performers :</strong>
        <span class="kpi-accent">Push Notification</span> (Fête Nationale : ROI 8 513%) et
        <span class="kpi-accent">J-Force Terrain</span> (Ramadan Deals : ROI 6 690%) sont les plus rentables.
        Prioriser ces canaux pour les prochaines campagnes.
    </div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div class="alert-box">
        ⚠️ <strong>Campagnes à ROI négatif :</strong>
        "Campagne Fidélisation VIP" (–33%) et "Jumia Anniversary Sale" (–47%).
        Ces campagnes ont consommé du budget sans rentabilité. Audit créatif et ciblage requis.
    </div>
    """, unsafe_allow_html=True)

    # Scatter bubble : Budget × ROI, taille = CA généré, couleur = canal
    fig_mkt = px.scatter(
        mkt, x="Budget_M", y="ROI_Pct",
        size="CA_M",              # 3ème dimension : CA généré — bulles plus grandes = plus de revenu
        color="Canal_Marketing",  # Couleur par canal : comparaison inter-canal immédiate
        hover_name="Nom_Campagne",  # Nom de la campagne au survol — identifie les points
        title="ROI vs Budget des campagnes (taille = CA généré en M FCFA)",
        labels={
            "Budget_M":      "Budget dépensé (M FCFA)",
            "ROI_Pct":       "ROI (%)",
            "CA_M":          "CA Généré (M FCFA)",
            "Canal_Marketing": "Canal",
        },
        color_discrete_sequence=PALETTE,
    )
    # Ligne de seuil ROI = 0 : sépare campagnes rentables des non-rentables
    fig_mkt.add_hline(
        y=0, line_dash="dash", line_color=RED, opacity=0.5,
        annotation_text="ROI = 0%", annotation_font_color=RED,
    )
    apply_chart_layout(fig_mkt, height=450)
    st.plotly_chart(fig_mkt, use_container_width=True)

    # Tableau récapitulatif des campagnes trié par ROI décroissant
    st.markdown("#### Détail des campagnes")
    mkt_display = t7[[
        "Nom_Campagne", "Canal_Marketing", "Budget_Dépensé_FCFA",
        "CA_Généré_FCFA", "ROI_Pct", "Nb_Conversions", "Taux_Conversion_Pct"
    ]].sort_values("ROI_Pct", ascending=False).reset_index(drop=True)
    mkt_display.columns = ["Campagne", "Canal", "Budget (FCFA)", "CA Généré (FCFA)", "ROI (%)", "Conversions", "Taux Conv. (%)"]
    st.dataframe(
        mkt_display,
        use_container_width=True,   # S'adapte à la largeur disponible
        hide_index=True,            # Cache l'index numérique (non informatif)
    )

# ──────────────────────────────────────────────────────────────────────
# 9.7 RETOURS & SAV
# ──────────────────────────────────────────────────────────────────────
with tabs[6]:

    # KPIs SAV
    nb_ret   = len(t8)                              # Nombre total de retours
    moy_del  = t8["Délai_Traitement_Jours"].mean()  # Délai moyen de traitement SAV
    taux_esc = (t8["Escaladé_OuiNon"] == "Oui").mean() * 100  # % dossiers escaladés

    r1, r2, r3 = st.columns(3)
    r1.metric("↩️ Total Retours",    f"{nb_ret}")
    r2.metric("⏱️ Délai Traitement", f"{moy_del:.1f} jours")
    r3.metric("⚠️ Taux Escalade",    f"{taux_esc:.1f}%")

    st.divider()

    st.markdown(f"""
    <div class="insight-box">
        Avec <span class="kpi-red">{taux_retour:.1f}%</span> de taux de retour, le SAV est sous pression.
        Les motifs actionnables prioritaires sont : <span class="kpi-accent">délai trop long</span>,
        <span class="kpi-accent">produit endommagé</span> et <span class="kpi-accent">erreur de commande</span>
        — tous imputables aux opérations (vendeur + logistique) et non au comportement client.
    </div>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns(2)

    with col1:
        # Motifs de retour — barres horizontales
        fig_motifs = px.bar(
            motifs_df, x="Nb", y="Motif", orientation="h",
            title="Motifs de retour (hors \"Non renseigné\")",
            color="Nb",
            # Gradient crème → terracotta : fréquence visuellement encodée par la couleur
            color_continuous_scale=[[0, "#2e3540"], [1, RED]],
            text="Nb",
        )
        fig_motifs.update_traces(textposition="outside")
        fig_motifs.update_layout(coloraxis_showscale=False)
        apply_chart_layout(fig_motifs, height=380)
        st.plotly_chart(fig_motifs, use_container_width=True)

    with col2:
        # Responsabilité des retours (vendeur vs client vs plateforme)
        resp_df = t8["Responsabilité"].value_counts().reset_index()
        resp_df.columns = ["Responsable", "Nb"]
        fig_resp = px.pie(
            resp_df, values="Nb", names="Responsable",
            hole=0.5,
            title="Responsabilité des retours",
            color_discrete_sequence=[RED, AMBER, PRIMARY, GREEN],
        )
        fig_resp.update_traces(textposition="outside", textinfo="percent+label")
        fig_resp.update_layout(legend=dict(orientation="h", y=-0.2))
        apply_chart_layout(fig_resp, height=380)
        st.plotly_chart(fig_resp, use_container_width=True)

    # Mode de remboursement — pleine largeur
    remb_df = t8["Mode_Remboursement"].value_counts().reset_index()
    remb_df.columns = ["Mode", "Nb"]
    fig_remb = px.bar(
        remb_df.sort_values("Nb", ascending=True),
        x="Nb", y="Mode", orientation="h",
        title="Modes de remboursement utilisés",
        color="Nb",
        color_continuous_scale=[[0, BG_CARD], [1, GREEN]],
        text="Nb",
    )
    fig_remb.update_traces(textposition="outside")
    fig_remb.update_layout(coloraxis_showscale=False)
    apply_chart_layout(fig_remb, height=320)
    st.plotly_chart(fig_remb, use_container_width=True)

# ──────────────────────────────────────────────────────────────────────
# 9.8 KPIs MENSUELS
# ──────────────────────────────────────────────────────────────────────
with tabs[7]:

    st.markdown(f"""
    <div class="insight-box">
        Le CA culmine en <span class="kpi-accent">décembre 2023</span> et
        <span class="kpi-accent">novembre–décembre 2024</span> (saisonnalité fêtes).
        Le NPS est très volatile (<span class="kpi-red">19</span> à
        <span class="kpi-green">72 pts</span>) — les mois creux coïncident avec les pics de volume :
        signe de saturation opérationnelle. Anticiper par renfort de ressources.
    </div>
    """, unsafe_allow_html=True)

    # NPS mensuel — barres colorées selon seuils de performance
    nps_f = t9_f.dropna(subset=["NPS_Score"])  # Exclusion des mois sans mesure
    nps_colors = [
        GREEN if v >= 50 else (AMBER if v >= 30 else RED)
        for v in nps_f["NPS_Score"]
    ]  # Code couleur NPS : vert (excellent ≥50) / sable (moyen ≥30) / terracotta (mauvais <30)

    fig_nps = go.Figure()
    fig_nps.add_trace(go.Bar(
        x=nps_f["Label"],
        y=nps_f["NPS_Score"],
        marker_color=nps_colors,  # Chaque barre a sa couleur selon le seuil
        text=nps_f["NPS_Score"].round(0),
        textposition="outside",
        name="NPS",
    ))
    # Seuils de référence sectorielle : lignes horizontales tiretées
    fig_nps.add_hline(y=50, line_dash="dash", line_color=GREEN, opacity=0.5,
                      annotation_text="Excellent (50)", annotation_font_color=GREEN)
    fig_nps.add_hline(y=30, line_dash="dot",  line_color=AMBER, opacity=0.5,
                      annotation_text="Moyen (30)",    annotation_font_color=AMBER)
    fig_nps.update_layout(title="Score NPS mensuel", xaxis_title="Mois", yaxis_title="NPS")
    apply_chart_layout(fig_nps, height=370)
    fig_nps.update_xaxes(tickangle=45)
    st.plotly_chart(fig_nps, use_container_width=True)

    col1, col2 = st.columns(2)

    with col1:
        # Canaux d'acquisition (données non filtrées par mois — données t1 globales)
        fig_canal = px.pie(
            canal_df, values="Nb", names="Canal",
            hole=0.5,
            title="Canaux d'acquisition des commandes",
            color_discrete_sequence=PALETTE,
        )
        fig_canal.update_traces(textposition="outside", textinfo="percent+label")
        fig_canal.update_layout(legend=dict(orientation="h", y=-0.2))
        apply_chart_layout(fig_canal, height=360)
        st.plotly_chart(fig_canal, use_container_width=True)

    with col2:
        # Évolution NPS + Panier moyen mensuel (double axe Y)
        fig_kpi2 = make_subplots(specs=[[{"secondary_y": True}]])
        fig_kpi2.add_trace(go.Bar(
            x=t9_f["Label"],
            y=t9_f["Panier_Moyen_FCFA"] / 1000,  # Conversion en milliers FCFA pour lisibilité axe
            name="Panier moyen (k FCFA)",
            marker_color=SECONDARY,
            opacity=0.7,
        ), secondary_y=False)
        fig_kpi2.add_trace(go.Scatter(
            x=t9_f["Label"],
            y=t9_f["Nb_Nouveaux_Clients"],
            mode="lines+markers",
            name="Nouveaux clients",
            line=dict(color=GREEN, width=2),
            marker=dict(size=5),
        ), secondary_y=True)
        fig_kpi2.update_layout(
            title="Panier moyen vs Nouveaux clients",
            hovermode="x unified",
            legend=dict(orientation="h", y=1.12),
        )
        fig_kpi2.update_yaxes(title_text="Panier (k FCFA)", secondary_y=False, gridcolor="rgba(255,255,255,0.05)")
        fig_kpi2.update_yaxes(title_text="Nouveaux clients", secondary_y=True)
        apply_chart_layout(fig_kpi2, height=360)
        fig_kpi2.update_xaxes(tickangle=45)
        st.plotly_chart(fig_kpi2, use_container_width=True)

    # Tableau KPI mensuel complet
    st.markdown("#### Tableau KPI mensuel complet")
    kpi_cols = {
        "Année": "Année", "Mois": "Mois", "Nb_Commandes": "Commandes",
        "CA_Brut_FCFA": "CA Brut (FCFA)", "CA_Net_FCFA": "CA Net (FCFA)",
        "Taux_Croissance_CA_Pct": "Croissance CA (%)", "Nb_Nouveaux_Clients": "Nouveaux Clients",
        "Taux_Rétention_Clients_Pct": "Rétention (%)", "Panier_Moyen_FCFA": "Panier Moyen (FCFA)",
        "Taux_Livraison_Réussie_Pct": "Taux Livraison (%)", "Taux_Retour_Pct": "Taux Retour (%)",
        "NPS_Score": "NPS",
    }
    # On affiche uniquement les colonnes définies dans kpi_cols, renommées pour lisibilité
    kpi_table = t9_f[[c for c in kpi_cols if c in t9_f.columns]].rename(columns=kpi_cols)
    st.dataframe(kpi_table, use_container_width=True, hide_index=True)
