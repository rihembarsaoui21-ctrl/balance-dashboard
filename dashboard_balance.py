import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

st.set_page_config(
    page_title="Balance - Juin 2026",
    page_icon="💰",
    layout="wide"
)

# ─── CSS ───────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .metric-card {
        background: linear-gradient(135deg, #1e3a5f 0%, #2d6a9f 100%);
        padding: 20px;
        border-radius: 12px;
        color: white;
        text-align: center;
        margin: 5px 0;
    }
    .metric-card.green { background: linear-gradient(135deg, #1a5c3a 0%, #2d9e5f 100%); }
    .metric-card.red   { background: linear-gradient(135deg, #5c1a1a 0%, #9e2d2d 100%); }
    .metric-card.orange{ background: linear-gradient(135deg, #5c3a1a 0%, #9e6b2d 100%); }
    .metric-val  { font-size: 1.8rem; font-weight: 700; margin: 5px 0; }
    .metric-label{ font-size: 0.85rem; opacity: 0.85; }
    .section-title { font-size: 1.2rem; font-weight: 600; color: #1e3a5f;
                     border-left: 4px solid #2d6a9f; padding-left: 10px; margin: 15px 0; }
</style>
""", unsafe_allow_html=True)

# ─── LOAD DATA ─────────────────────────────────────────────────────────────────
def _read_block(raw, start_row, col_start, col_count):
    """Lit dynamiquement les lignes d'un bloc à partir de start_row,
    en s'arrêtant à la première ligne vide ou contenant 'Total'."""
    rows = []
    r = start_row
    n = len(raw)
    while r < n:
        val = raw.iat[r, col_start]
        if pd.isna(val):
            break
        if isinstance(val, str) and "total" in val.lower():
            break
        rows.append(raw.iloc[r, col_start:col_start + col_count].tolist())
        r += 1
    return rows


@st.cache_data(show_spinner="Chargement des données...")
def load_data(path, _version=0):
    xl = pd.ExcelFile(path)

    # ── Balance sheet ──────────────────────────────────────────────────────────
    raw = pd.read_excel(path, sheet_name="Balance-Avril 2026", header=None)

    # Encaissements réalisés (clients sociétés) — bloc colonnes 0-3, données à partir de la ligne 11 (idx 10)
    enc_real = pd.DataFrame(
        _read_block(raw, 10, 0, 4),
        columns=["Client", "Montant TTC", "Montant payé", "Solde restant"],
    )
    for col in ["Montant TTC", "Montant payé", "Solde restant"]:
        enc_real[col] = pd.to_numeric(enc_real[col], errors="coerce")

    # Charges fixes — bloc colonnes 7-11, données à partir de la ligne 11 (idx 10)
    charges = pd.DataFrame(
        _read_block(raw, 10, 7, 5),
        columns=["Charge", "Montant", "Statut", "Date limite", "Commentaires"],
    )
    charges["Montant"] = pd.to_numeric(charges["Montant"], errors="coerce")
    charges = charges.dropna(subset=["Montant"])

    # Encaissements prévus clients — bloc colonnes 0-3, données à partir de la ligne 28 (idx 27)
    enc_prev = pd.DataFrame(
        _read_block(raw, 27, 0, 4),
        columns=["Client", "Montant TTC", "Montant payé", "Solde restant"],
    )
    for col in ["Montant TTC", "Montant payé", "Solde restant"]:
        enc_prev[col] = pd.to_numeric(enc_prev[col], errors="coerce")
    enc_prev["Montant payé"] = enc_prev["Montant payé"].fillna(0)
    enc_prev["Solde restant"] = enc_prev["Solde restant"].fillna(
        enc_prev["Montant TTC"] - enc_prev["Montant payé"]
    )
    agences_connues = ["travel", "spring", "mygo"]
    enc_prev["Type"] = enc_prev["Client"].apply(
        lambda c: "Agence de voyage" if any(a in str(c).lower() for a in agences_connues) else "Société"
    )

    # Fournisseurs / Décaissements prévus — bloc colonnes 7-11, données à partir de la ligne 28 (idx 27)
    fournisseurs = pd.DataFrame(
        _read_block(raw, 27, 7, 5),
        columns=["Fournisseur", "Montant TTC", "Montant payé", "Solde restant", "Commentaires"],
    )
    for col in ["Montant TTC", "Montant payé", "Solde restant"]:
        fournisseurs[col] = pd.to_numeric(fournisseurs[col], errors="coerce")
    fournisseurs["Montant payé"] = fournisseurs["Montant payé"].fillna(0)
    fournisseurs["Solde restant"] = fournisseurs["Solde restant"].fillna(
        fournisseurs["Montant TTC"] - fournisseurs["Montant payé"]
    )

    # ── POS sheet ─────────────────────────────────────────────────────────────
    pos_raw = pd.read_excel(path, sheet_name="POS", header=0)
    pos = pos_raw.iloc[:, :8].copy()
    pos.columns = ["Date", "Client", "Montant", "Statut", "Mode paiement",
                   "Date paiement", "Observation", "Tel"]
    pos = pos.dropna(subset=["Montant"])
    pos["Date"] = pd.to_datetime(pos["Date"], errors="coerce")
    pos["Montant"] = pd.to_numeric(pos["Montant"], errors="coerce")
    pos = pos.dropna(subset=["Montant", "Date"])

    # ── AR-AP sheet ───────────────────────────────────────────────────────────
    ar_raw = pd.read_excel(path, sheet_name="AR-AP", header=0)
    ar = ar_raw.iloc[:, :13].copy()
    ar.columns = ["Date","Type Compte","Type Partenaire","Nom","Ref Facture",
                  "Date Facturation","Montant TTC","Montant payé","Solde restant",
                  "Echeance","Mode paiement","Voucher","Statut"]
    ar = ar.dropna(subset=["Montant TTC"])
    ar["Date"] = pd.to_datetime(ar["Date"], errors="coerce")
    ar["Montant TTC"] = pd.to_numeric(ar["Montant TTC"], errors="coerce")

    # ── Credit Bar ────────────────────────────────────────────────────────────
    cb_raw = pd.read_excel(path, sheet_name="Credit Bar", header=None)
    credit_bar = pd.DataFrame(
        _read_block(cb_raw, 7, 0, 2),  # ligne 8 = premier client (saute l'en-tête "Non Payée")
        columns=["Client", "Montant"],
    )
    credit_bar["Montant"] = pd.to_numeric(credit_bar["Montant"], errors="coerce")
    credit_bar = credit_bar.dropna(subset=["Montant"])

    return enc_real, charges, enc_prev, fournisseurs, pos, ar, credit_bar

import os

# ─── CHARGEMENT DU FICHIER ─────────────────────────────────────────────────
st.sidebar.header("📂 Fichier Excel")
uploaded = st.sidebar.file_uploader("Charger le fichier Balance (.xlsx)", type=["xlsx"])

# Cherche aussi automatiquement dans le dossier courant
DEFAULT_NAMES = ["Balance_-_Juin_2026.xlsx", "Balance - Juin 2026.xlsx"]
auto_path = next((n for n in DEFAULT_NAMES if os.path.exists(n)), None)

if uploaded is not None:
    FILE_PATH = uploaded
    # signature basée sur le contenu réel du fichier -> force le rechargement
    # à chaque nouvel upload, même si le nom du fichier est identique
    file_signature = hash(uploaded.getvalue())
elif auto_path:
    FILE_PATH = auto_path
    file_signature = os.path.getmtime(auto_path)
else:
    st.warning("⬅️ Veuillez charger le fichier **Balance_-_Juin_2026.xlsx** dans la barre latérale.")
    st.stop()

enc_real, charges, enc_prev, fournisseurs, pos, ar, credit_bar = load_data(FILE_PATH, file_signature)

# ─── CALCULS GLOBAUX ──────────────────────────────────────────────────────────
from datetime import datetime
today = pd.Timestamp(datetime.now().date())

total_enc_real    = enc_real["Montant payé"].sum()
total_enc_prev    = enc_prev["Solde restant"].sum()
total_enc_attendu = total_enc_real + total_enc_prev   # budget encaissements

total_charges     = charges["Montant"].sum()
charges_payees    = charges[charges["Statut"]=="Payée"]["Montant"].sum()
charges_impayees  = charges[charges["Statut"]!="Payée"]["Montant"].sum()

total_fourn_ttc   = fournisseurs["Montant TTC"].sum()
total_fourn_paye  = fournisseurs["Montant payé"].sum()
total_fourn_du    = fournisseurs["Solde restant"].sum()

credit_bar_total  = credit_bar["Montant"].sum()

# ── Trésorerie ────────────────────────────────────────────────────────────────
tresorerie_nette        = total_enc_real - charges_payees - total_fourn_paye
tresorerie_previsionnelle = total_enc_attendu - total_charges - total_fourn_ttc

# ── Ratios de gestion ─────────────────────────────────────────────────────────
taux_realisation_enc   = (total_enc_real / total_enc_attendu * 100) if total_enc_attendu else 0
taux_paiement_charges  = (charges_payees / total_charges * 100) if total_charges else 0
taux_paiement_fourn    = (total_fourn_paye / total_fourn_ttc * 100) if total_fourn_ttc else 0
taux_couverture_charges = (total_enc_real / total_charges * 100) if total_charges else 0

# ── Échéances charges : conversion + statut temporel ──────────────────────────
charges["Date limite"] = pd.to_datetime(charges["Date limite"], errors="coerce")
charges_en_retard = charges[(charges["Statut"] != "Payée") & (charges["Date limite"] < today)]
charges_bientot   = charges[(charges["Statut"] != "Payée") & (charges["Date limite"] >= today) &
                            (charges["Date limite"] <= today + pd.Timedelta(days=5))]

# ── Alertes fournisseurs (gros encours impayés) ───────────────────────────────
SEUIL_FOURN = 5000
fourn_alerte = fournisseurs[fournisseurs["Solde restant"] >= SEUIL_FOURN].sort_values(
    "Solde restant", ascending=False)

# ── Alerte crédit bar ─────────────────────────────────────────────────────────
SEUIL_CREDIT_BAR = 3000

# ─── HEADER ───────────────────────────────────────────────────────────────────
st.title("📊 Contrôle de Gestion – Balance Juin 2026")
st.caption("Suivi budgétaire · Trésorerie · Alertes & écarts")

# ─── BANDEAU D'ALERTES ────────────────────────────────────────────────────────
alertes = []
if len(charges_en_retard) > 0:
    alertes.append(f"🔴 **{len(charges_en_retard)} charge(s) en retard** "
                    f"({charges_en_retard['Montant'].sum():,.0f} DT) : "
                    + ", ".join(charges_en_retard["Charge"].tolist()))
if len(charges_bientot) > 0:
    alertes.append(f"🟠 **{len(charges_bientot)} charge(s) à échéance ≤ 5 jours** "
                    f"({charges_bientot['Montant'].sum():,.0f} DT) : "
                    + ", ".join(charges_bientot["Charge"].tolist()))
if len(fourn_alerte) > 0:
    alertes.append(f"🟠 **{len(fourn_alerte)} fournisseur(s) avec encours ≥ {SEUIL_FOURN:,.0f} DT** "
                    f"({fourn_alerte['Solde restant'].sum():,.0f} DT au total)")
if credit_bar_total >= SEUIL_CREDIT_BAR:
    alertes.append(f"🟠 **Crédit bar élevé** : {credit_bar_total:,.0f} DT non réglés")
if tresorerie_nette < 0:
    alertes.append(f"🔴 **Trésorerie nette négative** : {tresorerie_nette:,.0f} DT")

if alertes:
    with st.container(border=True):
        st.markdown("#### 🚨 Alertes")
        for a in alertes:
            st.markdown(f"- {a}")
else:
    st.success("✅ Aucune alerte critique détectée.")

st.markdown("---")

# ─── KPI ROW — VOLUMES ────────────────────────────────────────────────────────
c1, c2, c3, c4, c5 = st.columns(5)
def kpi(col, label, value, style="", suffix=" DT"):
    col.markdown(f"""
    <div class="metric-card {style}">
        <div class="metric-label">{label}</div>
        <div class="metric-val">{value:,.0f}{suffix}</div>
    </div>""", unsafe_allow_html=True)

kpi(c1, "Encaissé Réalisé",     total_enc_real,    "green")
kpi(c2, "Encaissé Prévu (reste)", total_enc_prev,   "")
kpi(c3, "Charges Totales",      total_charges,      "red")
kpi(c4, "Dû Fournisseurs",      total_fourn_du,     "orange")
kpi(c5, "Trésorerie Nette",     tresorerie_nette,   "green" if tresorerie_nette>=0 else "red")

st.markdown("####")

# ─── KPI ROW — RATIOS DE GESTION ──────────────────────────────────────────────
r1, r2, r3, r4 = st.columns(4)
def kpi_pct(col, label, value, style=""):
    col.markdown(f"""
    <div class="metric-card {style}">
        <div class="metric-label">{label}</div>
        <div class="metric-val">{value:,.1f}%</div>
    </div>""", unsafe_allow_html=True)

kpi_pct(r1, "Taux réalisation encaissements", taux_realisation_enc, "" if taux_realisation_enc>=70 else "orange")
kpi_pct(r2, "Taux paiement charges",          taux_paiement_charges, "" if taux_paiement_charges>=70 else "orange")
kpi_pct(r3, "Taux paiement fournisseurs",     taux_paiement_fourn, "" if taux_paiement_fourn>=70 else "orange")
kpi_pct(r4, "Couverture charges / encaissé",  taux_couverture_charges, "green" if taux_couverture_charges>=100 else "red")

st.markdown("---")

# ─── TABS ─────────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 Vue générale", "📈 Suivi budgétaire & Trésorerie",
    "💸 Charges & Échéances", "🛒 Fournisseurs", "🍺 POS & Crédit Bar"
])

# ══════════════════════════════════════════════════════════════════════════════
with tab1:
    st.markdown('<div class="section-title">Synthèse financière</div>', unsafe_allow_html=True)

    col_left, col_right = st.columns(2)

    with col_left:
        fig = go.Figure(go.Waterfall(
            name="Balance",
            orientation="v",
            measure=["absolute","absolute","relative","relative","relative"],
            x=["Enc. Réalisés","Enc. Prévus","Charges fixes","Fourn. solde","Crédit Bar"],
            y=[total_enc_real, total_enc_prev,
               -charges_impayees, -total_fourn_du, -credit_bar_total],
            connector={"line":{"color":"rgb(63, 63, 63)"}},
            decreasing={"marker":{"color":"#e74c3c"}},
            increasing={"marker":{"color":"#27ae60"}},
            totals={"marker":{"color":"#2d6a9f"}},
        ))
        fig.update_layout(title="Flux financiers (DT)", height=380,
                          margin=dict(t=40,b=20))
        st.plotly_chart(fig, use_container_width=True)

    with col_right:
        labels = ["Enc. Réalisés","Enc. Prévus","Charges impayées",
                  "Solde Fournisseurs","Crédit Bar"]
        values = [total_enc_real, total_enc_prev, charges_impayees,
                  total_fourn_du, credit_bar_total]
        colors = ["#27ae60","#3498db","#e74c3c","#e67e22","#c0392b"]
        fig2 = px.pie(names=labels, values=values, color_discrete_sequence=colors,
                      title="Répartition des masses financières")
        fig2.update_layout(height=380, margin=dict(t=40,b=20))
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown('<div class="section-title">Encaissements réalisés – détail</div>',
                unsafe_allow_html=True)
    fig3 = px.bar(enc_real.sort_values("Montant TTC", ascending=True),
                  x="Montant TTC", y="Client", orientation="h",
                  color_discrete_sequence=["#27ae60"],
                  text="Montant TTC", title="Clients – Montants encaissés (DT)")
    fig3.update_traces(texttemplate="%{text:,.0f}")
    fig3.update_layout(height=280, margin=dict(t=40,b=20))
    st.plotly_chart(fig3, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
with tab2:
    st.markdown('<div class="section-title">Suivi budgétaire — Réalisé vs Prévu</div>',
                unsafe_allow_html=True)

    budget_df = pd.DataFrame({
        "Poste": ["Encaissements", "Charges fixes", "Fournisseurs"],
        "Réalisé / Payé": [total_enc_real, charges_payees, total_fourn_paye],
        "Reste / Prévu":  [total_enc_prev, charges_impayees, total_fourn_du],
    })
    budget_df["Budget total"] = budget_df["Réalisé / Payé"] + budget_df["Reste / Prévu"]
    budget_df["Écart (%)"] = (budget_df["Réalisé / Payé"] / budget_df["Budget total"] * 100).round(1)

    col_a, col_b = st.columns([2, 1])
    with col_a:
        fig = go.Figure()
        fig.add_trace(go.Bar(x=budget_df["Poste"], y=budget_df["Réalisé / Payé"],
                              name="Réalisé / Payé", marker_color="#27ae60"))
        fig.add_trace(go.Bar(x=budget_df["Poste"], y=budget_df["Reste / Prévu"],
                              name="Reste / Prévu", marker_color="#e74c3c"))
        fig.update_layout(barmode="stack", title="Réalisé vs Reste à percevoir/payer (DT)",
                           height=380, margin=dict(t=40, b=20))
        st.plotly_chart(fig, use_container_width=True)

    with col_b:
        bd_display = budget_df.copy()
        for c in ["Réalisé / Payé", "Reste / Prévu", "Budget total"]:
            bd_display[c] = bd_display[c].apply(lambda x: f"{x:,.0f} DT")
        bd_display["Écart (%)"] = bd_display["Écart (%)"].apply(lambda x: f"{x:.1f}%")
        st.dataframe(bd_display, use_container_width=True, hide_index=True)
        st.caption("Écart (%) = taux de réalisation par rapport au budget total du poste.")

    st.markdown('<div class="section-title">Trésorerie</div>', unsafe_allow_html=True)
    t1, t2, t3 = st.columns(3)
    t1.metric("Entrées réalisées (cash in)", f"{total_enc_real:,.0f} DT")
    t2.metric("Sorties réalisées (cash out)", f"{(charges_payees + total_fourn_paye):,.0f} DT")
    t3.metric("Solde de trésorerie réel", f"{tresorerie_nette:,.0f} DT",
              delta=None if tresorerie_nette >= 0 else "Négatif")

    fig_w = go.Figure(go.Waterfall(
        name="Trésorerie",
        orientation="v",
        measure=["absolute", "relative", "relative", "total"],
        x=["Encaissé réalisé", "Charges payées", "Fournisseurs payés", "Trésorerie nette"],
        y=[total_enc_real, -charges_payees, -total_fourn_paye, 0],
        connector={"line": {"color": "rgb(63, 63, 63)"}},
        decreasing={"marker": {"color": "#e74c3c"}},
        increasing={"marker": {"color": "#27ae60"}},
        totals={"marker": {"color": "#2d6a9f"}},
    ))
    fig_w.update_layout(title="Construction de la trésorerie réelle (DT)", height=380,
                         margin=dict(t=40, b=20))
    st.plotly_chart(fig_w, use_container_width=True)

    st.markdown('<div class="section-title">Trésorerie prévisionnelle (si tout est encaissé/payé)</div>',
                unsafe_allow_html=True)
    p1, p2, p3 = st.columns(3)
    p1.metric("Total attendu (encaissements)", f"{total_enc_attendu:,.0f} DT")
    p2.metric("Total engagé (charges + fourn.)", f"{(total_charges + total_fourn_ttc):,.0f} DT")
    p3.metric("Trésorerie prévisionnelle", f"{tresorerie_previsionnelle:,.0f} DT",
              delta=None if tresorerie_previsionnelle >= 0 else "Risque de déficit")

# ══════════════════════════════════════════════════════════════════════════════
with tab3:
    st.markdown('<div class="section-title">Charges fixes – Statut & échéances</div>',
                unsafe_allow_html=True)

    col_a, col_b = st.columns([2, 1])
    with col_a:
        fig = px.bar(charges.sort_values("Montant", ascending=True),
                     x="Montant", y="Charge", orientation="h",
                     color="Statut",
                     color_discrete_map={"Payée":"#27ae60","Non payée":"#e74c3c"},
                     text="Montant", title="Charges par poste (DT)")
        fig.update_traces(texttemplate="%{text:,.0f}")
        fig.update_layout(height=400, margin=dict(t=40,b=20))
        st.plotly_chart(fig, use_container_width=True)

    with col_b:
        fig2 = px.pie(
            names=["Payées","Non payées"],
            values=[charges_payees, charges_impayees],
            color_discrete_sequence=["#27ae60","#e74c3c"],
            title="Statut charges",
            hole=0.5
        )
        fig2.update_layout(height=400, margin=dict(t=40,b=20))
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown('<div class="section-title">Échéancier — détail des charges</div>',
                unsafe_allow_html=True)

    def _statut_echeance(row):
        if row["Statut"] == "Payée":
            return "Payée"
        if pd.isna(row["Date limite"]):
            return "Sans échéance"
        if row["Date limite"] < today:
            return "🔴 En retard"
        if row["Date limite"] <= today + pd.Timedelta(days=5):
            return "🟠 Échéance proche"
        return "🟢 À venir"

    display_ch = charges[["Charge","Montant","Statut","Date limite"]].copy()
    display_ch["Suivi échéance"] = charges.apply(_statut_echeance, axis=1)
    display_ch["Date limite"] = display_ch["Date limite"].dt.strftime("%d/%m/%Y")
    display_ch["Montant"] = display_ch["Montant"].apply(lambda x: f"{x:,.3f} DT")
    st.dataframe(display_ch, use_container_width=True, hide_index=True)

    if len(charges_en_retard) > 0:
        st.error(f"🔴 {len(charges_en_retard)} charge(s) en retard pour un total de "
                 f"{charges_en_retard['Montant'].sum():,.0f} DT.")
    if len(charges_bientot) > 0:
        st.warning(f"🟠 {len(charges_bientot)} charge(s) à échéance dans les 5 prochains jours "
                   f"pour {charges_bientot['Montant'].sum():,.0f} DT.")

# ══════════════════════════════════════════════════════════════════════════════
with tab4:
    st.markdown('<div class="section-title">Encaissements prévus – Clients (créances)</div>',
                unsafe_allow_html=True)

    col1, col2 = st.columns(2)
    with col1:
        fig = px.bar(enc_prev.sort_values("Solde restant", ascending=True),
                     x="Solde restant", y="Client", orientation="h",
                     color="Type",
                     color_discrete_map={"Agence de voyage":"#3498db","Société":"#9b59b6"},
                     text="Solde restant",
                     title="Solde restant par client (DT)")
        fig.update_traces(texttemplate="%{text:,.0f}")
        fig.update_layout(height=400, margin=dict(t=40,b=20))
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        type_sum = enc_prev.groupby("Type")["Solde restant"].sum().reset_index()
        fig2 = px.pie(type_sum, names="Type", values="Solde restant",
                      title="Répartition par type de client",
                      color_discrete_sequence=["#3498db","#9b59b6"])
        fig2.update_layout(height=400, margin=dict(t=40,b=20))
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown('<div class="section-title">AR-AP – Comptes clients & fournisseurs</div>',
                unsafe_allow_html=True)
    ar_display = ar[["Date","Type Compte","Nom","Montant TTC","Montant payé","Solde restant","Statut"]].copy()
    ar_display["Date"] = ar_display["Date"].dt.strftime("%d/%m/%Y")
    ar_display["Montant TTC"] = pd.to_numeric(ar_display["Montant TTC"], errors="coerce")

    statut_filter = st.selectbox("Filtrer par statut", ["Tous","Payé","Non Payé","En attente"])
    if statut_filter != "Tous":
        ar_display = ar_display[ar_display["Statut"].str.lower().str.contains(
            statut_filter.lower().replace(" ",""), na=False)]

    st.dataframe(ar_display, use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown('<div class="section-title">Solde dû par fournisseur (DT)</div>',
                unsafe_allow_html=True)

    if len(fourn_alerte) > 0:
        st.error(f"🔴 {len(fourn_alerte)} fournisseur(s) dépassent le seuil d'alerte de "
                 f"{SEUIL_FOURN:,.0f} DT — encours total {fourn_alerte['Solde restant'].sum():,.0f} DT.")

    top_fourn = fournisseurs.sort_values("Solde restant", ascending=False).head(12)
    fig = px.bar(top_fourn.sort_values("Solde restant", ascending=True),
                 x="Solde restant", y="Fournisseur", orientation="h",
                 color="Solde restant", color_continuous_scale="Reds",
                 text="Solde restant", title="Top fournisseurs – Solde à payer")
    fig.update_traces(texttemplate="%{text:,.0f}")
    fig.update_layout(height=500, margin=dict(t=40,b=20), coloraxis_showscale=False)
    st.plotly_chart(fig, use_container_width=True)

    col_left, col_right = st.columns(2)
    with col_left:
        fig2 = go.Figure(go.Bar(
            x=fournisseurs["Fournisseur"],
            y=fournisseurs["Montant TTC"],
            name="Total TTC",
            marker_color="#3498db"
        ))
        fig2.add_trace(go.Bar(
            x=fournisseurs["Fournisseur"],
            y=fournisseurs["Montant payé"],
            name="Payé",
            marker_color="#27ae60"
        ))
        fig2.update_layout(barmode="overlay", title="TTC vs Payé",
                           height=350, margin=dict(t=40,b=80),
                           xaxis_tickangle=-45)
        st.plotly_chart(fig2, use_container_width=True)

    with col_right:
        total_ttc   = fournisseurs["Montant TTC"].sum()
        total_paye  = fournisseurs["Montant payé"].sum()
        total_reste = fournisseurs["Solde restant"].sum()
        fig3 = px.pie(
            names=["Payé","Restant"],
            values=[total_paye, total_reste],
            color_discrete_sequence=["#27ae60","#e74c3c"],
            title="Taux de règlement fournisseurs",
            hole=0.55
        )
        fig3.update_layout(height=350, margin=dict(t=40,b=20))
        st.plotly_chart(fig3, use_container_width=True)

    st.markdown('<div class="section-title">Tableau fournisseurs</div>',
                unsafe_allow_html=True)
    fourn_display = fournisseurs.copy()
    fourn_display["Montant TTC"]     = fourn_display["Montant TTC"].apply(lambda x: f"{x:,.3f} DT")
    fourn_display["Montant payé"]    = fourn_display["Montant payé"].apply(lambda x: f"{x:,.3f} DT")
    fourn_display["Solde restant"]   = fourn_display["Solde restant"].apply(lambda x: f"{x:,.3f} DT")
    st.dataframe(fourn_display, use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════════
with tab5:
    col_pos, col_bar = st.columns(2)

    with col_pos:
        st.markdown('<div class="section-title">POS – Ventes par statut</div>',
                    unsafe_allow_html=True)
        pos_stat = pos.groupby("Statut")["Montant"].sum().reset_index()
        fig = px.pie(pos_stat, names="Statut", values="Montant",
                     color_discrete_sequence=["#27ae60","#e74c3c"],
                     hole=0.5, title="Ventes POS par statut")
        fig.update_layout(height=300, margin=dict(t=40,b=10))
        st.plotly_chart(fig, use_container_width=True)

        st.markdown('<div class="section-title">Évolution temporelle (POS)</div>',
                    unsafe_allow_html=True)
        pos_time = pos.set_index("Date").resample("ME")["Montant"].sum().reset_index()
        fig2 = px.line(pos_time, x="Date", y="Montant",
                       markers=True, title="Total mensuel POS (DT)",
                       color_discrete_sequence=["#2d6a9f"])
        fig2.update_layout(height=280, margin=dict(t=40,b=20))
        st.plotly_chart(fig2, use_container_width=True)

    with col_bar:
        st.markdown('<div class="section-title">Crédit Bar – Soldes impayés</div>',
                    unsafe_allow_html=True)
        fig3 = px.bar(credit_bar.sort_values("Montant", ascending=True),
                      x="Montant", y="Client", orientation="h",
                      color="Montant", color_continuous_scale="Reds",
                      text="Montant", title="Crédit bar non réglé (DT)")
        fig3.update_traces(texttemplate="%{text:,.1f}")
        fig3.update_layout(height=350, margin=dict(t=40,b=20),
                           coloraxis_showscale=False)
        st.plotly_chart(fig3, use_container_width=True)

        st.metric("Total crédit bar", f"{credit_bar_total:,.1f} DT")
        st.dataframe(credit_bar, use_container_width=True, hide_index=True)

    st.markdown('<div class="section-title">Détail POS</div>', unsafe_allow_html=True)
    pos_filter = st.selectbox("Filtrer POS", ["Tous","Payée","Non Payée"])
    pos_show = pos.copy()
    if pos_filter != "Tous":
        pos_show = pos_show[pos_show["Statut"] == pos_filter]
    pos_show["Date"] = pos_show["Date"].dt.strftime("%d/%m/%Y")
    pos_show["Montant"] = pos_show["Montant"].apply(lambda x: f"{x:,.2f} DT")
    st.dataframe(pos_show[["Date","Client","Montant","Statut","Mode paiement","Observation"]],
                 use_container_width=True, hide_index=True)
