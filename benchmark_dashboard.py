"""
Tableau de bord OPCVM — Vue par Benchmark Composite
====================================================
Lancement :
    pip install streamlit plotly openpyxl pandas
    streamlit run benchmark_dashboard.py

Toutes les données sont chargées via l'interface — aucun fichier local requis.
"""

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from io import BytesIO

# ─── Configuration de la page ────────────────────────────────────────────────
st.set_page_config(
    page_title="Portefeuille OPCVM · Benchmark Composite",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─── CSS ─────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .stMetric {
        background: #F0F7F2;
        border-radius: 10px;
        padding: 12px 16px;
        border: 1px solid #D0E4D8;
    }
    .stMetric label { color: #5A6B60 !important; font-size: 12px !important; }
    .stMetric [data-testid="stMetricValue"] {
        color: #1B4D2E !important;
        font-size: 22px !important;
        font-weight: 700 !important;
    }
    [data-testid="stMetricDelta"] { font-weight: 600 !important; }
    h1 { color: #1B4D2E !important; }
    h2, h3 { color: #2C7A4B !important; }
    .upload-box {
        border: 2px dashed #4CAF7A;
        border-radius: 12px;
        padding: 20px;
        background: #F5FCF7;
        margin-bottom: 12px;
    }
    .upload-label {
        font-weight: 700;
        color: #1B4D2E;
        font-size: 14px;
        margin-bottom: 4px;
    }
    .upload-hint {
        font-size: 12px;
        color: #5A6B60;
        margin-top: 2px;
    }
    .status-ok  { color: #1B6B3A; font-weight: 700; }
    .status-nok { color: #B71C1C; font-weight: 700; }
    .welcome-title {
        font-size: 28px; font-weight: 800;
        color: #1B4D2E; margin-bottom: 8px;
    }
    .welcome-sub {
        font-size: 15px; color: #5A6B60;
        margin-bottom: 32px; line-height: 1.6;
    }
    .step-card {
        background: #fff;
        border: 1px solid #D0E4D8;
        border-radius: 12px;
        padding: 20px 24px;
        margin-bottom: 12px;
    }
    .step-num {
        display: inline-block;
        background: #1B4D2E;
        color: #fff;
        font-weight: 700;
        font-size: 13px;
        border-radius: 50%;
        width: 26px; height: 26px;
        text-align: center;
        line-height: 26px;
        margin-right: 8px;
    }
</style>
""", unsafe_allow_html=True)

# ─── Constantes ──────────────────────────────────────────────────────────────
BENCHMARK_MAP = {
    "AFG GOV BOND FUND":        "95% MBI MLT + 5% MASI",
    "AD BALANCED FUND":         "70% MBI Global + 30% MASI",
    "AFG OPTIMAL FUND":         "70% MBI Global + 30% MASI",
    "CDG IZDIHAR":              "70% MBI Global + 30% MASI",
    "AD SELECT BANK":           "100% MBI CT",
    "ALPHA BANQUES FUND":       "100% MBI CT",
    "ALPHA SECURE FUND":        "95% MBI MLT + 5% MASI",
    "CAM OBLIBANQUES":          "75% MBI CT + 25% MBI MT",
    "CDG RENDEMENT":            "95% MBI MLT + 5% MASI",
    "OBLIG CT":                 "75% MBI CT + 25% MBI MT",
    "CDG TAWFIR":               "95% MBI MLT + 5% MASI",
    "EMERGENCE SERENITE":       "95% MBI MLT + 5% MASI",
    "CAPITAL TRUST EQUILIBRE":  "70% MBI Global + 30% MASI",
    "AD YIELD FUND":            "100% MBI CT",
}

BENCH_RETURNS = {
    "100% MBI CT":                2.48,
    "75% MBI CT + 25% MBI MT":   2.59,
    "95% MBI MLT + 5% MASI":     5.43,
    "70% MBI Global + 30% MASI": 10.56,
}

BENCH_COLORS = {
    "95% MBI MLT + 5% MASI":     "#1B4D2E",
    "75% MBI CT + 25% MBI MT":   "#065A82",
    "70% MBI Global + 30% MASI": "#7B3F00",
    "100% MBI CT":                "#3B6D11",
}

# ─── Fonctions de chargement ──────────────────────────────────────────────────
def _clean_pct(val):
    if pd.isna(val):
        return float("nan")
    return float(str(val).replace("%", "").replace("+", "").replace(",", ".").strip())

@st.cache_data
def load_csv(file) -> pd.DataFrame:
    df = pd.read_csv(file, encoding="utf-8-sig")
    df.columns = df.columns.str.strip()
    for col in ["Poids Actuel (%)", "Poids Courant (%)", "Performance (%)",
                "Volatilité (%)", "VaR 99% (%)", "CVaR 99% (%)",
                "Tracking Error (%)", "Drawdown Max (%)"]:
        if col in df.columns:
            df[col] = df[col].apply(_clean_pct)
    if "Alpha Jensen (%)" in df.columns:
        df["Alpha Jensen Num"] = df["Alpha Jensen (%)"].apply(_clean_pct)
    return df

@st.cache_data
def load_benchmark_xlsx(file) -> pd.DataFrame:
    df = pd.read_excel(file, sheet_name="Synthèse", header=1)
    df.columns = ["Benchmark", "Rendement Global", "Rend. Moy. Journalier",
                  "Volatilité", "Nb Jours"]
    df = df.dropna(subset=["Benchmark"])
    df["Rendement Global"] = pd.to_numeric(df["Rendement Global"], errors="coerce")
    return df

def build_portfolio(df: pd.DataFrame, weight_col: str) -> pd.DataFrame:
    df = df.copy()
    df["Benchmark"] = df["OPCVM"].map(BENCHMARK_MAP)
    df["Rendement Benchmark (%)"] = df["Benchmark"].map(BENCH_RETURNS)
    df["Poids Optim (%)"] = df[weight_col]
    return df

def agg_by_benchmark(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for bench, grp in df.groupby("Benchmark"):
        ta = grp["Poids Actuel (%)"].sum()
        to = grp["Poids Optim (%)"].sum()
        w  = grp["Poids Actuel (%)"] / ta
        rows.append({
            "Benchmark":           bench,
            "Nb OPCVM":            len(grp),
            "Alloc. Actuelle (%)": round(ta, 2),
            "Alloc. Optim. (%)":   round(to, 2),
            "Δ Alloc (pp)":        round(to - ta, 2),
            "Rend. Benchmark (%)": BENCH_RETURNS.get(bench, 0),
            "Perf. Pond. (%)":     round((grp["Performance (%)"] * w).sum(), 2),
            "Alpha vs Bench (%)":  round((grp["Performance (%)"] * w).sum() - BENCH_RETURNS.get(bench, 0), 2),
            "Sharpe Pond.":        round((grp["Sharpe"] * w).sum(), 3),
            "Sortino Pond.":       round((grp["Sortino"] * w).sum(), 3),
            "Vol. Pond. (%)":      round((grp["Volatilité (%)"] * w).sum(), 2),
        })
    return pd.DataFrame(rows).sort_values("Alloc. Actuelle (%)", ascending=False)

# ─── Sidebar : uploads ────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📂 Chargement des données")
    st.caption("Importez vos 4 fichiers pour activer le dashboard.")
    st.divider()

    csv_mv = st.file_uploader(
        "Min Variance", type="csv", key="mv",
        help="Export CSV de l'optimisation Min Variance")
    csv_ms = st.file_uploader(
        "Max Sharpe", type="csv", key="ms",
        help="Export CSV de l'optimisation Max Sharpe")
    csv_mc = st.file_uploader(
        "Min CVaR", type="csv", key="mc",
        help="Export CSV de l'optimisation Min CVaR")
    xlsx_b = st.file_uploader(
        "Benchmarks (XLSX)", type="xlsx", key="bx",
        help="Fichier Excel avec la feuille Synthèse des benchmarks")

    # Statut visuel des uploads
    st.divider()
    st.markdown("**Statut des fichiers**")
    for label, f in [("Min Variance", csv_mv), ("Max Sharpe", csv_ms),
                     ("Min CVaR", csv_mc), ("Benchmarks XLSX", xlsx_b)]:
        if f:
            st.markdown(f'<span class="status-ok">✓</span> {label}',
                        unsafe_allow_html=True)
        else:
            st.markdown(f'<span class="status-nok">○</span> {label}',
                        unsafe_allow_html=True)

    # Paramètres (visibles seulement si données chargées)
    if csv_mv or csv_ms or csv_mc:
        st.divider()
        st.markdown("### ⚙️ Paramètres")
        method = st.selectbox(
            "Méthode d'optimisation",
            ["Min Variance", "Max Sharpe", "Min CVaR"],
            index=0)
        rf = st.number_input(
            "Taux sans risque Rf (%)",
            value=2.25, step=0.05, format="%.2f")
        show_raw = st.checkbox("Afficher les données brutes", value=False)
    else:
        method = "Min Variance"
        rf = 2.25
        show_raw = False

    st.divider()
    st.caption("Analyse Portefeuille OPCVM 2025\nDirection Gestion des Risques")

# ─── Écran d'accueil si aucune donnée ─────────────────────────────────────────
files_loaded = {
    "Min Variance": csv_mv,
    "Max Sharpe":   csv_ms,
    "Min CVaR":     csv_mc,
}
n_loaded = sum(1 for f in files_loaded.values() if f is not None)

if n_loaded == 0:
    st.markdown('<div class="welcome-title">📊 Portefeuille OPCVM — Benchmark Composite</div>',
                unsafe_allow_html=True)
    st.markdown(
        '<div class="welcome-sub">'
        'Analysez et optimisez votre portefeuille de 14 OPCVM par benchmark composite.<br>'
        'Importez vos fichiers dans la barre latérale pour démarrer.'
        '</div>',
        unsafe_allow_html=True)

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("""
<div class="step-card">
<span class="step-num">1</span><strong>3 fichiers CSV</strong><br><br>
Un CSV par méthode d'optimisation :<br>
• Min Variance<br>
• Max Sharpe<br>
• Min CVaR<br><br>
<span style="font-size:12px;color:#5A6B60">
Colonnes attendues : OPCVM, Poids Actuel (%), Poids Courant (%),
Performance (%), Volatilité (%), Beta (β), Alpha Jensen (%),
Sharpe, Sortino, VaR 99% (%), CVaR 99% (%), Tracking Error (%),
Information Ratio, Drawdown Max (%)
</span>
</div>""", unsafe_allow_html=True)

    with col2:
        st.markdown("""
<div class="step-card">
<span class="step-num">2</span><strong>1 fichier XLSX (optionnel)</strong><br><br>
Fichier Excel des benchmarks avec une feuille <code>Synthèse</code> contenant :<br>
• Benchmark<br>
• Rendement Global<br>
• Rendement Moyen Journalier<br>
• Volatilité (σ)<br><br>
<span style="font-size:12px;color:#5A6B60">
Si non fourni, les rendements par défaut sont utilisés.
</span>
</div>""", unsafe_allow_html=True)

    st.info("👈 Utilisez les uploaders dans la barre latérale gauche pour charger vos fichiers.")
    st.stop()

# ─── Chargement des données actives ──────────────────────────────────────────
CSV_FILES = {
    "Min Variance": (csv_mv, "Poids Courant (%)"),
    "Max Sharpe":   (csv_ms, "Poids Courant (%)"),
    "Min CVaR":     (csv_mc, "Poids Courant (%)"),
}

file_obj, weight_col = CSV_FILES[method]

# Si la méthode sélectionnée n'a pas de fichier, prendre la première disponible
if file_obj is None:
    for m, (f, wc) in CSV_FILES.items():
        if f is not None:
            file_obj, weight_col, method = f, wc, m
            st.warning(f"⚠️ Fichier « {method} » non chargé — affichage de **{method}** à la place.")
            break

df_raw  = load_csv(file_obj)
df      = build_portfolio(df_raw, weight_col)
agg     = agg_by_benchmark(df)
bench_df = load_benchmark_xlsx(xlsx_b) if xlsx_b else None

# ─── En-tête ─────────────────────────────────────────────────────────────────
st.title("📊 Portefeuille OPCVM — Vue par Benchmark Composite")
st.caption(f"Méthode : **{method}** · Rf = {rf:.2f}% · {len(df)} OPCVM · 4 benchmarks composites"
           + (f" · {n_loaded}/3 méthodes chargées" if n_loaded < 3 else " · ✓ 3 méthodes chargées"))

# Badge méthodes manquantes
missing = [m for m, (f, _) in CSV_FILES.items() if f is None]
if missing:
    st.warning(f"Méthodes non chargées : {', '.join(missing)} — uploadez les CSV correspondants dans la sidebar.")

st.divider()

# ─── KPIs ─────────────────────────────────────────────────────────────────────
col1, col2, col3, col4, col5 = st.columns(5)
port_perf    = (df["Performance (%)"] * df["Poids Actuel (%)"] / 100).sum()
global_alpha = agg["Alpha vs Bench (%)"].mean()
best_bench   = agg.loc[agg["Alpha vs Bench (%)"].idxmax(), "Benchmark"].split()[0]

col1.metric("OPCVM analysés",        f"{len(df)}")
col2.metric("Perf. pondérée",        f"{port_perf:.2f}%",
            delta=f"{global_alpha:+.2f}% vs benches")
col3.metric("Benchmarks composites", "4")
col4.metric("Alpha global moyen",    f"{global_alpha:+.2f}%")
col5.metric("Meilleur groupe",       best_bench)

st.divider()

# ─── Onglets ──────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4 = st.tabs([
    "📈 Synthèse par benchmark",
    "🗂️ Détail par OPCVM",
    "📉 Comparaison allocations",
    "📋 Données & Export",
])

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — SYNTHÈSE
# ══════════════════════════════════════════════════════════════════════════════
with tab1:
    c1, c2 = st.columns([1, 1.5])

    with c1:
        st.subheader("Répartition actuelle")
        colors = [BENCH_COLORS.get(b, "#888") for b in agg["Benchmark"]]
        fig_donut = go.Figure(go.Pie(
            labels=agg["Benchmark"],
            values=agg["Alloc. Actuelle (%)"],
            hole=0.55,
            marker=dict(colors=colors, line=dict(color="white", width=2)),
            textinfo="percent",
            hovertemplate="<b>%{label}</b><br>%{value:.1f}%<extra></extra>",
        ))
        fig_donut.update_layout(
            showlegend=True,
            legend=dict(orientation="v", x=1.02, y=0.5, font=dict(size=10)),
            margin=dict(t=10, b=10, l=10, r=10),
            height=300,
            paper_bgcolor="rgba(0,0,0,0)",
        )
        st.plotly_chart(fig_donut, use_container_width=True)

    with c2:
        st.subheader("Alpha par groupe")
        agg_sorted  = agg.sort_values("Alpha vs Bench (%)", ascending=True)
        bar_colors  = ["#1B6B3A" if v >= 0 else "#B71C1C"
                       for v in agg_sorted["Alpha vs Bench (%)"]]
        fig_alpha = go.Figure(go.Bar(
            x=agg_sorted["Alpha vs Bench (%)"],
            y=agg_sorted["Benchmark"],
            orientation="h",
            marker_color=bar_colors,
            text=[f"{v:+.2f}%" for v in agg_sorted["Alpha vs Bench (%)"]],
            textposition="outside",
            hovertemplate="<b>%{y}</b><br>Alpha: %{x:.2f}%<extra></extra>",
        ))
        fig_alpha.update_layout(
            xaxis_title="Alpha vs benchmark (%)",
            margin=dict(t=10, b=10, l=10, r=80),
            height=300,
            paper_bgcolor="rgba(0,0,0,0)",
            xaxis=dict(zeroline=True, zerolinecolor="#999", gridcolor="#E8F0EB"),
            yaxis=dict(gridcolor="#E8F0EB"),
        )
        st.plotly_chart(fig_alpha, use_container_width=True)

    st.subheader("Tableau récapitulatif")

    def color_alpha(val):
        return f"color: {'#1B6B3A' if val > 0 else '#B71C1C'}; font-weight: bold"

    display_agg = agg.copy()
    display_agg.index = display_agg["Benchmark"]
    display_agg = display_agg.drop(columns=["Benchmark"])

    st.dataframe(
        display_agg.style
        .applymap(color_alpha, subset=["Alpha vs Bench (%)", "Δ Alloc (pp)"])
        .format({
            "Alloc. Actuelle (%)": "{:.1f}%",
            "Alloc. Optim. (%)":   "{:.1f}%",
            "Δ Alloc (pp)":        "{:+.1f}",
            "Rend. Benchmark (%)": "{:.2f}%",
            "Perf. Pond. (%)":     "{:.2f}%",
            "Alpha vs Bench (%)":  "{:+.2f}%",
            "Sharpe Pond.":        "{:.3f}",
            "Sortino Pond.":       "{:.3f}",
            "Vol. Pond. (%)":      "{:.2f}%",
        }),
        use_container_width=True, height=220,
    )

    if bench_df is not None:
        with st.expander("📘 Rendements des benchmarks (source XLSX)"):
            st.dataframe(
                bench_df.style.format({"Rendement Global": "{:.2%}",
                                       "Rend. Moy. Journalier": "{:.4%}",
                                       "Volatilité": "{:.4%}"}),
                use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — DÉTAIL PAR OPCVM
# ══════════════════════════════════════════════════════════════════════════════
with tab2:
    bench_filter = st.selectbox(
        "Filtrer par benchmark",
        ["Tous"] + list(BENCH_RETURNS.keys()),
        index=0, key="bench_filter")

    df_detail = df[df["Benchmark"] == bench_filter] if bench_filter != "Tous" else df.copy()

    display_cols = [
        "OPCVM", "Benchmark", "Poids Actuel (%)", "Poids Optim (%)",
        "Performance (%)", "Volatilité (%)", "Beta (β)",
        "Alpha Jensen (%)", "Sharpe", "Sortino",
        "VaR 99% (%)", "CVaR 99% (%)", "Tracking Error (%)",
        "Information Ratio", "Drawdown Max (%)",
    ]
    df_show = df_detail[[c for c in display_cols if c in df_detail.columns]].copy()
    df_show["Δ Poids (pp)"] = (df_show["Poids Optim (%)"] - df_show["Poids Actuel (%)"]).round(1)

    def color_delta_cell(val):
        if pd.isna(val): return ""
        return f"color: {'#1B6B3A' if val > 0 else '#B71C1C'}; font-weight: bold"

    pct_fmt = {c: "{:.2f}%" for c in ["Performance (%)", "Volatilité (%)",
                                       "VaR 99% (%)", "CVaR 99% (%)",
                                       "Tracking Error (%)", "Drawdown Max (%)"]}
    st.dataframe(
        df_show.style
        .applymap(color_delta_cell, subset=["Δ Poids (pp)"])
        .format({**pct_fmt,
                 "Poids Actuel (%)": "{:.1f}%", "Poids Optim (%)": "{:.1f}%",
                 "Δ Poids (pp)": "{:+.1f}",
                 "Sharpe": "{:.3f}", "Sortino": "{:.3f}",
                 "Beta (β)": "{:.2f}", "Information Ratio": "{:.3f}"}),
        use_container_width=True, height=500,
    )

    st.subheader("Sharpe vs Performance")
    fig_scatter = px.scatter(
        df_detail, x="Performance (%)", y="Sharpe",
        color="Benchmark", size="Poids Actuel (%)",
        hover_name="OPCVM",
        color_discrete_map=BENCH_COLORS,
        size_max=30,
    )
    fig_scatter.update_layout(
        height=400, paper_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(gridcolor="#E8F0EB"), yaxis=dict(gridcolor="#E8F0EB"),
        legend=dict(orientation="h", y=-0.2),
    )
    st.plotly_chart(fig_scatter, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 — COMPARAISON ALLOCATIONS
# ══════════════════════════════════════════════════════════════════════════════
with tab3:
    st.subheader(f"Allocations : Actuelle vs {method}")

    fig_bars = go.Figure()
    for bench, grp in df.groupby("Benchmark"):
        color = BENCH_COLORS.get(bench, "#888")
        fig_bars.add_trace(go.Bar(
            name=f"Actuelle — {bench}", x=grp["OPCVM"],
            y=grp["Poids Actuel (%)"], marker_color=color,
            opacity=0.85, legendgroup=bench,
        ))
        fig_bars.add_trace(go.Bar(
            name=f"{method} — {bench}", x=grp["OPCVM"],
            y=grp["Poids Optim (%)"], marker_color=color,
            opacity=0.4, marker_pattern_shape="/", legendgroup=bench,
        ))
    fig_bars.update_layout(
        barmode="group", height=480,
        xaxis_tickangle=-40,
        paper_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(gridcolor="#E8F0EB"), yaxis=dict(gridcolor="#E8F0EB"),
        legend=dict(orientation="v", x=1.01, font=dict(size=10)),
    )
    st.plotly_chart(fig_bars, use_container_width=True)

    st.subheader("Variations d'allocation (Δ pp)")
    df_s = df.copy()
    df_s["Delta"] = df_s["Poids Optim (%)"] - df_s["Poids Actuel (%)"]
    fig_delta = go.Figure(go.Bar(
        x=df_s["OPCVM"], y=df_s["Delta"],
        marker_color=["#1B6B3A" if d >= 0 else "#B71C1C" for d in df_s["Delta"]],
        text=[f"{d:+.1f}" for d in df_s["Delta"]], textposition="outside",
    ))
    fig_delta.update_layout(
        height=360, xaxis_tickangle=-40,
        yaxis_title="Variation (pp)",
        paper_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(gridcolor="#E8F0EB"),
        yaxis=dict(gridcolor="#E8F0EB", zeroline=True, zerolinecolor="#999"),
    )
    st.plotly_chart(fig_delta, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 — DONNÉES & EXPORT
# ══════════════════════════════════════════════════════════════════════════════
with tab4:
    if show_raw:
        st.subheader("Données brutes (CSV importé)")
        st.dataframe(df_raw, use_container_width=True)

    st.subheader("DataFrame enrichi")
    export_cols = [
        "OPCVM", "Benchmark", "Rendement Benchmark (%)",
        "Poids Actuel (%)", "Poids Optim (%)",
        "Performance (%)", "Volatilité (%)", "Beta (β)",
        "Alpha Jensen (%)", "Sharpe", "Sortino",
        "VaR 99% (%)", "CVaR 99% (%)", "Tracking Error (%)",
        "Information Ratio", "Drawdown Max (%)",
    ]
    export_df = df[[c for c in export_cols if c in df.columns]]
    st.dataframe(export_df, use_container_width=True, height=460)

    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Détail OPCVM", index=False)
        agg.to_excel(writer, sheet_name="Synthèse Benchmark", index=False)
    buf.seek(0)
    st.download_button(
        label="⬇️ Exporter en Excel",
        data=buf,
        file_name=f"benchmark_composite_{method.lower().replace(' ', '_')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )