import sys, os, warnings
warnings.filterwarnings("ignore")

import streamlit as st
import pandas as pd
import numpy as np
import joblib
import plotly.graph_objects as go
from pymongo import MongoClient
import shap
import matplotlib.pyplot as plt
import streamlit.components.v1 as components
from shap_explainer import get_shap_values

PLOTS_DIR = "plots"
MODEL_DIR = "models"
st.set_page_config(
    page_title="Fraud Shield | Fraud Detection",
    page_icon="🔐",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');

.stApp {
    background: linear-gradient(135deg, #07090f 0%, #0b1322 50%, #090e1a 100%);
    font-family: 'Inter', sans-serif;
}
#MainMenu, footer, header { visibility: hidden; }

[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #050910 0%, #0a1120 100%);
    border-right: 1px solid rgba(255,255,255,0.06);
}

/* KPI Cards */
.kpi-card {
    background: linear-gradient(135deg, rgba(255,255,255,0.055), rgba(255,255,255,0.018));
    border: 1px solid rgba(255,255,255,0.09);
    border-radius: 18px; padding: 22px 16px; text-align: center;
    transition: transform .25s ease, box-shadow .25s ease;
    margin-bottom: 4px;
}
.kpi-card:hover { transform: translateY(-4px); box-shadow: 0 16px 48px rgba(0,0,0,0.45); }
.kpi-val  { font-size: 2rem;  font-weight: 800; line-height: 1; margin-bottom: 5px; }
.kpi-lbl  { font-size: 0.7rem; color: rgba(255,255,255,0.38); text-transform: uppercase; letter-spacing: 1.3px; font-weight: 500; }

/* Gradient heading */
.grad-title {
    font-size: 2.1rem; font-weight: 800;
    background: linear-gradient(90deg, #60a5fa 0%, #a78bfa 55%, #34d399 100%);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    margin-bottom: 2px; line-height: 1.2;
}
.page-sub { color: rgba(255,255,255,0.32); font-size: 0.88rem; margin-bottom: 26px; letter-spacing: .2px; }

/* Section label */
.sec-lbl {
    font-size: 0.93rem; font-weight: 700; color: rgba(255,255,255,0.78);
    border-left: 3px solid #60a5fa; padding-left: 11px; margin: 26px 0 14px;
}

/* Divider */
.hr { height:1px; background:linear-gradient(90deg,transparent,rgba(255,255,255,.07),transparent); margin:22px 0; }

/* Metrics table */
.mtbl { width:100%; border-collapse:collapse; font-size:.86rem; border-radius:14px; overflow:hidden; }
.mtbl th {
    background: rgba(96,165,250,0.13); color: #93c5fd;
    padding: 11px 14px; text-align: center; font-weight: 600; letter-spacing: .4px;
    border-bottom: 1px solid rgba(96,165,250,0.22);
}
.mtbl td { padding:10px 14px; text-align:center; color:rgba(255,255,255,.82); border-bottom:1px solid rgba(255,255,255,.04); }
.mtbl tr:hover td { background: rgba(255,255,255,.025); }
.mtbl .brow td  { background: rgba(52,211,153,0.065); }
.mtbl .mname    { text-align:left !important; font-weight:700; color:white; }
.cg { color:#34d399; font-weight:700; }
.cy { color:#fbbf24; font-weight:700; }
.cr { color:#f87171; font-weight:700; }

/* Risk badges */
.badge-hi  { background:linear-gradient(135deg,#ef4444,#991b1b); color:#fff; padding:9px 24px; border-radius:999px; font-weight:800; font-size:1.05rem; display:inline-block; }
.badge-md  { background:linear-gradient(135deg,#f59e0b,#92400e); color:#fff; padding:9px 24px; border-radius:999px; font-weight:800; font-size:1.05rem; display:inline-block; }
.badge-lo  { background:linear-gradient(135deg,#10b981,#064e3b); color:#fff; padding:9px 24px; border-radius:999px; font-weight:800; font-size:1.05rem; display:inline-block; }

/* Feature row in sample view */
.fr { display:flex; justify-content:space-between; padding:5px 2px; border-bottom:1px solid rgba(255,255,255,.04); font-size:.8rem; }
.fn { color:rgba(255,255,255,.45); }
.fv { color:rgba(255,255,255,.88); font-weight:600; font-family: 'Courier New', monospace; }

/* Status dots */
.dot-g { display:inline-block; width:8px; height:8px; border-radius:50%; background:#34d399; margin-right:7px; box-shadow:0 0 8px #34d399; }
.dot-r { display:inline-block; width:8px; height:8px; border-radius:50%; background:#f87171; margin-right:7px; }

/* Plot wrapper */
.plt-wrap { background:rgba(255,255,255,.018); border:1px solid rgba(255,255,255,.07); border-radius:16px; padding:14px; margin:6px 0; }

/* Empty state */
.empty-state {
    display:flex; flex-direction:column; align-items:center; justify-content:center;
    height:320px; border:1px dashed rgba(255,255,255,0.1); border-radius:18px;
    color:rgba(255,255,255,0.22); font-size:.9rem;
}

/* Result card */
.res-card {
    background:linear-gradient(135deg,rgba(255,255,255,.05),rgba(255,255,255,.018));
    border:1px solid rgba(255,255,255,.09); border-radius:20px; padding:28px 20px; text-align:center;
}
</style>
""", unsafe_allow_html=True)


# ─── Cached Resources ─────────────────────────────────────────────────────────

@st.cache_resource
def get_mongo():
    try:
        c = MongoClient("mongodb://localhost:27017/", serverSelectionTimeoutMS=3000)
        c.server_info()
        return c
    except Exception:
        return None

@st.cache_resource
def load_rf_model():
    try:
        m = joblib.load(f"{MODEL_DIR}/random_forest_model.pkl")
        s = joblib.load(f"{MODEL_DIR}/scaler.pkl")
        f = joblib.load(f"{MODEL_DIR}/feature_names.pkl")
        return m, s, f
    except Exception:
        return None, None, None

@st.cache_data(ttl=600)
def fetch_db_stats():
    c = get_mongo()
    if c is None:
        return {"total": 0, "fraud": 0, "legit": 0, "rate": 0.0}
    col   = c.fraud_db.transactions
    total = col.count_documents({})
    fraud = col.count_documents({"Class": 1})
    return {"total": total, "fraud": fraud, "legit": total - fraud,
            "rate": fraud / total * 100 if total else 0.0}

@st.cache_data(ttl=600)
def fetch_model_results():
    c = get_mongo()
    if c is None:
        return pd.DataFrame()
    docs = list(c.fraud_db.model_results.find({}, {"_id": 0, "fpr": 0, "tpr": 0}))
    return pd.DataFrame(docs)

def fetch_random_tx(class_label=None):
    c = get_mongo()
    if c is None:
        return None
    q    = {} if class_label is None else {"Class": class_label}
    docs = list(c.fraud_db.transactions.aggregate([{"$match": q}, {"$sample": {"size": 1}}]))
    if docs:
        d = docs[0]; d.pop("_id", None)
        return d
    return None

def fetch_transactions(n=100, class_label=None):
    c = get_mongo()
    if c is None:
        return pd.DataFrame()
    q    = {} if class_label is None else {"Class": class_label}
    docs = list(c.fraud_db.transactions.aggregate([{"$match": q}, {"$sample": {"size": n}}]))
    for d in docs:
        d.pop("_id", None)
    return pd.DataFrame(docs)


# ─── Prediction helper ────────────────────────────────────────────────────────

def predict(row: dict, model, scaler, feature_names):
    df = pd.DataFrame([row])[feature_names].copy()
    df[["Time", "Amount"]] = scaler.transform(df[["Time", "Amount"]])
    prob = model.predict_proba(df)[0][1]
    pred = int(model.predict(df)[0])
    return float(prob), pred


# ─── Gauge chart ─────────────────────────────────────────────────────────────

def gauge_chart(prob: float) -> go.Figure:
    pct   = prob * 100
    color = "#10b981" if pct < 30 else ("#f59e0b" if pct < 70 else "#ef4444")
    fig   = go.Figure(go.Indicator(
        mode   = "gauge+number",
        value  = pct,
        number = {"suffix": "%", "font": {"size": 38, "color": "white", "family": "Inter"}},
        title  = {"text": "Fraud Probability", "font": {"size": 14, "color": "rgba(255,255,255,0.5)", "family": "Inter"}},
        gauge  = {
            "axis"      : {"range": [0,100], "tickcolor": "rgba(255,255,255,0.25)",
                           "tickfont": {"color": "rgba(255,255,255,0.4)"}},
            "bar"       : {"color": color, "thickness": 0.26},
            "bgcolor"   : "rgba(0,0,0,0)",
            "borderwidth": 0,
            "steps"     : [
                {"range": [0,  30], "color": "rgba(16,185,129,0.11)"},
                {"range": [30, 70], "color": "rgba(245,158,11,0.11)"},
                {"range": [70,100], "color": "rgba(239,68,68,0.11)"},
            ],
            "threshold" : {"line": {"color": "rgba(255,255,255,0.55)", "width": 3},
                           "thickness": 0.78, "value": 50},
        }
    ))
    fig.update_layout(height=250, margin=dict(l=28,r=28,t=38,b=8),
                      paper_bgcolor="rgba(0,0,0,0)", font={"family":"Inter"})
    return fig


# ─── Sidebar ──────────────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown("""
    <div style="text-align:center; padding:22px 0 18px;">
        <div style="font-size:3.2rem; filter:drop-shadow(0 0 18px rgba(96,165,250,0.6));">🔐</div>
        <div style="font-size:1.4rem; font-weight:800; color:white; letter-spacing:.6px; margin-top:6px;">Fraud Shield</div>
        <div style="font-size:0.72rem; color:rgba(255,255,255,0.28); margin-top:4px; letter-spacing:.5px;">CREDIT CARD FRAUD DETECTION</div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    page = st.radio(
        "nav", label_visibility="collapsed",
                options=["📊  Overview", "🤖  Model Performance", "🔍  Fraud Detector", "🗄️  Data Explorer", "🧩  SHAP Explanations"]
    )

    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    # Status section
    st.markdown('<div style="color:rgba(255,255,255,.3); font-size:.68rem; text-transform:uppercase; letter-spacing:1.2px; margin-bottom:10px;">System Status</div>', unsafe_allow_html=True)

    mc = get_mongo()
    if mc:
        stats = fetch_db_stats()
        st.markdown(f'<div style="font-size:.8rem;color:rgba(255,255,255,.7);margin-bottom:4px;"><span class="dot-g"></span>MongoDB Connected</div>', unsafe_allow_html=True)
        st.markdown(f'<div style="font-size:.73rem;color:rgba(255,255,255,.35);margin-left:15px;margin-bottom:8px;">{stats["total"]:,} transactions</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div style="font-size:.8rem;color:rgba(255,255,255,.7);margin-bottom:8px;"><span class="dot-r"></span>MongoDB Offline</div>', unsafe_allow_html=True)

    rf_model, rf_scaler, rf_feats = load_rf_model()
    if rf_model:
        st.markdown('<div style="font-size:.8rem;color:rgba(255,255,255,.7);margin-bottom:4px;"><span class="dot-g"></span>RF Model Loaded</div>', unsafe_allow_html=True)
        st.markdown('<div style="font-size:.73rem;color:rgba(255,255,255,.35);margin-left:15px;margin-bottom:8px;">100 trees · max_depth=12</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div style="font-size:.8rem;color:rgba(255,255,255,.7);margin-bottom:8px;"><span class="dot-r"></span>Model Not Found</div>', unsafe_allow_html=True)

    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)
    st.markdown('<div style="color:rgba(255,255,255,.16);font-size:.68rem;text-align:center;line-height:1.6;">Random Forest · ROC-AUC 0.9799<br>Trained on SMOTE-balanced data</div>', unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE — OVERVIEW
# ══════════════════════════════════════════════════════════════════════════════
if page == "📊  Overview":
    st.markdown('<div class="grad-title">Dataset Overview</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-sub">European cardholder transactions · September 2013 · 2-day observation window</div>', unsafe_allow_html=True)

    stats = fetch_db_stats()
    c1, c2, c3, c4 = st.columns(4)
    kpis = [
        (c1, stats["total"],  "#60a5fa", f"{stats['total']:,}",         "Total Transactions"),
        (c2, None,            "#f87171", f"{stats['fraud']:,}",          "Fraudulent Cases"),
        (c3, None,            "#fbbf24", f"{stats['rate']:.3f}%",        "Fraud Rate"),
        (c4, None,            "#34d399", "0.9799",                       "Best ROC-AUC (RF)"),
    ]
    for col, _, color, val, lbl in kpis:
        with col:
            st.markdown(f'<div class="kpi-card"><div class="kpi-val" style="color:{color};">{val}</div><div class="kpi-lbl">{lbl}</div></div>', unsafe_allow_html=True)

    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    # Row 1 plots
    st.markdown('<div class="sec-lbl">Class Distribution & Transaction Amounts</div>', unsafe_allow_html=True)
    p1, p2 = st.columns(2)
    for col, fname in zip([p1, p2], ["01_class_distribution.png", "02_amount_distribution.png"]):
        with col:
            path = f"{PLOTS_DIR}/{fname}"
            st.markdown('<div class="plt-wrap">', unsafe_allow_html=True)
            if os.path.exists(path):
                st.image(path, use_container_width=True)
            else:
                st.warning(f"Plot not found: {fname}")
            st.markdown('</div>', unsafe_allow_html=True)

    # Row 2 plots
    st.markdown('<div class="sec-lbl">Feature Correlation Analysis</div>', unsafe_allow_html=True)
    p3, p4 = st.columns(2)
    for col, fname in zip([p3, p4], ["03_correlation_heatmap.png", "04_feature_correlation_fraud.png"]):
        with col:
            path = f"{PLOTS_DIR}/{fname}"
            st.markdown('<div class="plt-wrap">', unsafe_allow_html=True)
            if os.path.exists(path):
                st.image(path, use_container_width=True)
            else:
                st.warning(f"Plot not found: {fname}")
            st.markdown('</div>', unsafe_allow_html=True)

    # Dataset info card
    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)
    st.markdown('<div class="sec-lbl">Dataset Information</div>', unsafe_allow_html=True)
    i1, i2, i3 = st.columns(3)
    info_cards = [
        ("#a78bfa", "30 Features", "Time, Amount + V1–V28 (PCA-anonymised)"),
        ("#60a5fa", "Severe Imbalance", "0.17% fraud vs 99.83% legitimate"),
        ("#34d399", "SMOTE Applied", "Synthetic oversampling used for training"),
    ]
    for col, (color, title, desc) in zip([i1,i2,i3], info_cards):
        with col:
            st.markdown(f'<div class="kpi-card"><div class="kpi-val" style="color:{color}; font-size:1.1rem;">{title}</div><div style="color:rgba(255,255,255,.45); font-size:.78rem; margin-top:6px;">{desc}</div></div>', unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE — MODEL PERFORMANCE
# ══════════════════════════════════════════════════════════════════════════════
elif page == "🤖  Model Performance":
    st.markdown('<div class="grad-title">Model Performance</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-sub">Comparative evaluation: Logistic Regression · Decision Tree · Random Forest</div>', unsafe_allow_html=True)

    # Why RF is Best banner
    b1, b2, b3, b4 = st.columns(4)
    bests = [
        (b1, "#34d399", "Random Forest", "Best Model"),
        (b2, "#34d399", "99.85%",        "Accuracy"),
        (b3, "#34d399", "0.6535",        "F1-Score"),
        (b4, "#34d399", "0.9799",        "ROC-AUC"),
    ]
    for col, color, val, lbl in bests:
        with col:
            st.markdown(f'<div class="kpi-card"><div class="kpi-val" style="color:{color}; font-size:{"1.1rem" if lbl=="Best Model" else "2rem"};">{val}</div><div class="kpi-lbl">{lbl}</div></div>', unsafe_allow_html=True)

    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    # Metrics table
    st.markdown('<div class="sec-lbl">Full Evaluation Metrics</div>', unsafe_allow_html=True)
    df_res = fetch_model_results()

    if not df_res.empty:
        def c_cls(val, m):
            if m == "mae":
                return "cg" if val <= 0.01 else ("cy" if val <= 0.05 else "cr")
            if m == "r2_score":
                return "cg" if val >= 0.0 else ("cy" if val >= -5 else "cr")
            return "cg" if val >= 0.8 else ("cy" if val >= 0.5 else "cr")

        best_model = df_res.loc[df_res["f1_score"].idxmax(), "model"]
        metrics    = ["accuracy","precision","recall","f1_score","r2_score","mae","roc_auc"]
        heads      = ["Accuracy","Precision","Recall","F1-Score","R² Score","MAE","ROC-AUC"]

        tbl = '<table class="mtbl"><tr><th style="text-align:left">Model</th>'
        for h in heads:
            tbl += f"<th>{h}</th>"
        tbl += "</tr>"
        for _, row in df_res.iterrows():
            is_best = row["model"] == best_model
            rc      = "brow" if is_best else ""
            star    = " ★" if is_best else ""
            tbl    += f'<tr class="{rc}"><td class="mname">{row["model"]}{star}</td>'
            for m in metrics:
                v   = row[m]
                cls = c_cls(v, m)
                tbl += f'<td class="{cls}">{v:.4f}</td>'
            tbl += "</tr>"
        tbl += "</table>"
        st.markdown(tbl, unsafe_allow_html=True)
        st.markdown('<div style="color:rgba(255,255,255,.25); font-size:.72rem; margin-top:8px; margin-left:2px;">★ Best by F1-Score &nbsp;·&nbsp; Green ≥ 0.8 &nbsp;·&nbsp; Yellow ≥ 0.5 &nbsp;·&nbsp; Red &lt; 0.5</div>', unsafe_allow_html=True)
    else:
        st.warning("Could not load results from MongoDB. Ensure `fraud_detection.py` was run.")

    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)

    # Tabbed visualizations
    st.markdown('<div class="sec-lbl">Visualizations</div>', unsafe_allow_html=True)
    t1, t2, t3, t4, t5 = st.tabs([
        "📉 Confusion Matrices",
        "📈 ROC Curves",
        "🌲 Feature Importance",
        "📊 Metrics Comparison",
        "🎯 Score Distribution",
    ])
    tab_plots = [
        (t1, "06_confusion_matrices.png"),
        (t2, "05_roc_curves.png"),
        (t3, "07_feature_importance.png"),
        (t4, "08_metrics_comparison.png"),
        (t5, "09_fraud_score_distribution.png"),
    ]
    for tab, fname in tab_plots:
        with tab:
            path = f"{PLOTS_DIR}/{fname}"
            st.markdown('<div class="plt-wrap">', unsafe_allow_html=True)
            if os.path.exists(path):
                st.image(path, use_container_width=True)
            else:
                st.warning(f"Plot not found: {fname}. Run fraud_detection.py first.")
            st.markdown('</div>', unsafe_allow_html=True)

    # Insight cards
    st.markdown('<div class="hr"></div>', unsafe_allow_html=True)
    st.markdown('<div class="sec-lbl">Key Insights</div>', unsafe_allow_html=True)
    ins1, ins2, ins3 = st.columns(3)
    insights = [
        ("#60a5fa", "🎯 Precision vs Recall",
         "LR has the highest recall (0.918) — catches most fraud but triggers many false alarms. RF balances both with F1=0.654."),
        ("#a78bfa", "📉 Negative R² Score",
         "Negative R² for LR & DT is expected in classification. R² is a regression metric — only RF approaches a positive value (0.10)."),
        ("#34d399", "🌲 Why Random Forest?",
         "Ensemble of 100 decision trees — each tree catches different fraud patterns. Aggregating reduces variance and overfitting."),
    ]
    for col, (color, title, body) in zip([ins1,ins2,ins3], insights):
        with col:
            st.markdown(f'<div class="kpi-card" style="text-align:left;padding:18px;"><div style="color:{color};font-weight:700;font-size:.92rem;margin-bottom:8px;">{title}</div><div style="color:rgba(255,255,255,.45);font-size:.78rem;line-height:1.6;">{body}</div></div>', unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE — FRAUD DETECTOR
# ══════════════════════════════════════════════════════════════════════════════
elif page == "🔍  Fraud Detector":
    st.markdown('<div class="grad-title">Fraud Detector</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-sub">Real-time prediction using the trained Random Forest model · ROC-AUC 0.9799</div>', unsafe_allow_html=True)

    if rf_model is None:
        st.error("Model not loaded. Run `python train_save.py` first to save the Random Forest model to disk.")
        st.code("python train_save.py", language="bash")
        st.stop()

    tab_sample, tab_custom = st.tabs(["🎲  Test with Real Transaction", "✏️  Custom Transaction Input"])

    # ── Tab 1: Random sample from MongoDB ─────────────────────────────────────
    with tab_sample:
        st.markdown("")
        ctrl_col, res_col = st.columns([1, 1.4], gap="large")

        with ctrl_col:
            st.markdown("**Select which type of transaction to fetch:**")
            type_choice = st.radio(
                "tx_type", label_visibility="collapsed",
                options=["🔀  Random (any)", "🟢  Legitimate only", "🔴  Fraudulent only"]
            )
            class_map = {"🔀  Random (any)": None, "🟢  Legitimate only": 0, "🔴  Fraudulent only": 1}
            cls_val   = class_map[type_choice]

            if st.button("🔄  Fetch Transaction from MongoDB", use_container_width=True, type="primary"):
                with st.spinner("Querying MongoDB..."):
                    tx = fetch_random_tx(cls_val)
                st.session_state["sample_tx"] = tx
                st.session_state.pop("sample_pred", None)   # clear old prediction

            tx = st.session_state.get("sample_tx")
            if tx:
                actual = tx.get("Class", -1)
                lbl    = "🔴 FRAUD" if actual == 1 else "🟢 LEGITIMATE"
                st.markdown(f"**Actual Label:** {lbl}")

                st.markdown(f"""
                <div style="display:flex; gap:16px; margin: 10px 0 14px;">
                    <div style="background:rgba(255,255,255,.05);border-radius:10px;padding:10px 16px;flex:1;text-align:center;">
                        <div style="color:rgba(255,255,255,.4);font-size:.7rem;text-transform:uppercase;letter-spacing:1px;">Amount</div>
                        <div style="color:#fbbf24;font-weight:700;font-size:1.1rem;">€{tx.get('Amount',0):.2f}</div>
                    </div>
                    <div style="background:rgba(255,255,255,.05);border-radius:10px;padding:10px 16px;flex:1;text-align:center;">
                        <div style="color:rgba(255,255,255,.4);font-size:.7rem;text-transform:uppercase;letter-spacing:1px;">Time</div>
                        <div style="color:#60a5fa;font-weight:700;font-size:1.1rem;">{tx.get('Time',0):.0f}s</div>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                # Feature table (scrollable)
                feat_html = '<div style="max-height:280px;overflow-y:auto;padding-right:4px;">'
                for k, v in tx.items():
                    if k != "Class":
                        feat_html += f'<div class="fr"><span class="fn">{k}</span><span class="fv">{float(v):+.5f}</span></div>'
                feat_html += "</div>"
                st.markdown(feat_html, unsafe_allow_html=True)

                if st.button("🔍  Predict Fraud Risk", use_container_width=True):
                    row  = {k: v for k, v in tx.items() if k != "Class"}
                    prob, pred = predict(row, rf_model, rf_scaler, rf_feats)
                    st.session_state["sample_pred"] = (prob, pred, actual)

        with res_col:
            pred_data = st.session_state.get("sample_pred")
            if pred_data:
                prob, pred, actual = pred_data
                pct = prob * 100

                st.plotly_chart(gauge_chart(prob), use_container_width=True, config={"displayModeBar": False})

                if pct >= 70:
                    badge, rec = "badge-hi", "⚠️  HIGH RISK — FRAUD DETECTED"
                elif pct >= 30:
                    badge, rec = "badge-md", "🟡  MEDIUM RISK — REVIEW NEEDED"
                else:
                    badge, rec = "badge-lo", "✅  LOW RISK — LEGITIMATE"

                st.markdown(f'<div style="text-align:center; margin:6px 0 14px;"><span class="{badge}">{rec}</span></div>', unsafe_allow_html=True)

                # Accuracy vs actual
                if actual in [0, 1]:
                    correct = pred == actual
                    icon  = "✓ Correct Prediction" if correct else "✗ Wrong Prediction"
                    color = "#34d399" if correct else "#f87171"
                    act_s = "FRAUD" if actual == 1 else "LEGITIMATE"
                    st.markdown(f'<div style="text-align:center;color:{color};font-size:.84rem;font-weight:600;">{icon} &nbsp;·&nbsp; Actual: {act_s}</div>', unsafe_allow_html=True)

                st.markdown(f'<div style="text-align:center;color:rgba(255,255,255,.25);font-size:.72rem;margin-top:8px;">Prob: {pct:.2f}% · Threshold: 50% · Model: Random Forest</div>', unsafe_allow_html=True)
            else:
                st.markdown("""<div class="empty-state">
                    <div style="font-size:3rem;margin-bottom:14px;">🔍</div>
                    <div>Fetch a transaction and click Predict</div>
                </div>""", unsafe_allow_html=True)

    # ── Tab 2: Custom Input ────────────────────────────────────────────────────
    with tab_custom:
        st.markdown("")
        st.markdown('<div style="color:rgba(255,255,255,.38);font-size:.83rem;margin-bottom:18px;">Enter transaction details. V1–V28 are anonymised PCA components — leave at 0.0 (dataset mean) unless you have specific values.</div>', unsafe_allow_html=True)

        # Main inputs
        r1c1, r1c2, r1c3 = st.columns(3)
        with r1c1:
            amount   = st.number_input("💰 Amount (€)",   min_value=0.0,   max_value=25691.16, value=100.0, step=0.01)
        with r1c2:
            time_val = st.number_input("⏱️ Time (seconds)", min_value=0.0, max_value=172792.0,  value=43200.0, step=1.0,
                                       help="Seconds elapsed since first transaction in the dataset")
        with r1c3:
            st.markdown("")

        # V features in expander
        v_ranges = {
            "V1":(-56.4,2.45),"V2":(-72.7,22.1),"V3":(-48.3,9.38),"V4":(-5.68,16.9),
            "V5":(-113.7,34.8),"V6":(-26.2,73.3),"V7":(-43.6,120.6),"V8":(-73.2,20.0),
            "V9":(-13.4,15.6),"V10":(-24.6,23.7),"V11":(-4.8,12.0),"V12":(-18.7,7.8),
            "V13":(-5.8,7.1),"V14":(-19.2,10.5),"V15":(-4.5,8.9),"V16":(-14.1,17.3),
            "V17":(-25.2,9.3),"V18":(-9.5,5.0),"V19":(-7.2,5.6),"V20":(-54.5,39.4),
            "V21":(-34.8,27.2),"V22":(-10.9,10.5),"V23":(-44.8,22.5),"V24":(-2.8,4.6),
            "V25":(-10.3,7.5),"V26":(-2.6,3.5),"V27":(-22.6,31.6),"V28":(-15.4,33.8),
        }
        v_vals = {}
        with st.expander("⚙️  Advanced — Set V1–V28 PCA Features (default = 0.0)"):
            st.markdown('<div style="color:rgba(255,255,255,.3);font-size:.76rem;margin-bottom:12px;">These are PCA-transformed and anonymised. Default 0.0 = dataset mean.</div>', unsafe_allow_html=True)
            grid = st.columns(4)
            for idx, (vname, (lo, hi)) in enumerate(v_ranges.items()):
                with grid[idx % 4]:
                    v_vals[vname] = st.slider(vname, float(lo), float(hi), 0.0, key=f"v_{vname}")

        if st.button("🔍  Predict Fraud Risk", key="custom_pred", use_container_width=True, type="primary"):
            row = {"Time": time_val, "Amount": amount}
            row.update({f"V{i}": v_vals.get(f"V{i}", 0.0) for i in range(1, 29)})
            prob, pred = predict(row, rf_model, rf_scaler, rf_feats)
            pct = prob * 100

            st.markdown('<div class="hr"></div>', unsafe_allow_html=True)
            g_col, r_col, d_col = st.columns([1.1, 1.1, 0.9])

            with g_col:
                st.plotly_chart(gauge_chart(prob), use_container_width=True, config={"displayModeBar": False})

            with r_col:
                if pct >= 70:
                    badge, risk_label = "badge-hi", "HIGH RISK"
                    rec = "🚨 Block transaction immediately. Escalate for manual review."
                    tip = "High probability of fraud detected. Do not approve."
                elif pct >= 30:
                    badge, risk_label = "badge-md", "MEDIUM RISK"
                    rec = "📋 Request additional authentication (OTP / CVV challenge)."
                    tip = "Ambiguous transaction. Request further verification."
                else:
                    badge, risk_label = "badge-lo", "LOW RISK"
                    rec = "✅ Transaction appears legitimate. Safe to approve."
                    tip = "Low fraud probability. Normal processing recommended."

                st.markdown(f"""
                <div style="padding:16px 0;">
                    <div style="color:rgba(255,255,255,.35);font-size:.7rem;text-transform:uppercase;letter-spacing:1.1px;margin-bottom:10px;">Risk Assessment</div>
                    <span class="{badge}">{risk_label}</span>
                    <div style="color:rgba(255,255,255,.5);font-size:.82rem;margin-top:18px;line-height:1.6;">{rec}</div>
                    <div style="color:rgba(255,255,255,.28);font-size:.75rem;margin-top:12px;font-style:italic;">{tip}</div>
                </div>
                """, unsafe_allow_html=True)

            with d_col:
                pred_label = "🔴 FRAUD" if pred == 1 else "🟢 LEGIT"
                st.markdown(f"""
                <div style="padding:16px 0;">
                    <div style="color:rgba(255,255,255,.35);font-size:.7rem;text-transform:uppercase;letter-spacing:1.1px;margin-bottom:14px;">Transaction Details</div>
                    <div class="fr"><span class="fn">Amount</span>     <span class="fv">€{amount:.2f}</span></div>
                    <div class="fr"><span class="fn">Fraud Prob</span>  <span class="fv">{pct:.2f}%</span></div>
                    <div class="fr"><span class="fn">Prediction</span>  <span class="fv" style="color:{'#f87171' if pred==1 else '#34d399'};">{pred_label}</span></div>
                    <div class="fr"><span class="fn">Threshold</span>   <span class="fv">50%</span></div>
                    <div class="fr"><span class="fn">Model</span>       <span class="fv">Random Forest</span></div>
                    <div class="fr"><span class="fn">Trees</span>       <span class="fv">100</span></div>
                    <div class="fr"><span class="fn">ROC-AUC</span>     <span class="fv">0.9799</span></div>
                    <div class="fr"><span class="fn">Accuracy</span>    <span class="fv">99.85%</span></div>
                </div>
                """, unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE — DATA EXPLORER
# ══════════════════════════════════════════════════════════════════════════════
elif page == "🧩  SHAP Explanations":
    st.markdown('<div class="grad-title">SHAP Explanations</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-sub">Model-agnostic feature impact visualizations</div>', unsafe_allow_html=True)

    # Load a random transaction for SHAP analysis
    if st.button("🔄  Load Random Transaction for SHAP", use_container_width=True):
        with st.spinner("Fetching transaction from MongoDB..."):
            tx = fetch_random_tx()
        st.session_state["shap_tx"] = tx
        st.session_state.pop("shap_plot", None)

    tx = st.session_state.get("shap_tx")
    if tx:
        # Display basic transaction info
        st.markdown(f"**Actual Label:** {'🔴 FRAUD' if tx.get('Class') == 1 else '🟢 LEGITIMATE'}")
        # Prepare data for SHAP
        df_tx = pd.DataFrame([tx])
        shap_vals_fraud, base_value, scaled_df = get_shap_values(
            df_tx.drop(columns=["Class"], errors="ignore")
        )

        # ── Summary bar plot ─────────────────────────────────────────
        st.subheader("SHAP Summary (Feature Importance)")
        fig_summary, _ = plt.subplots(figsize=(7, 4))
        shap.summary_plot(
            shap_vals_fraud, scaled_df,
            plot_type="bar", show=False, max_display=15,
        )
        fig_summary = plt.gcf()
        fig_summary.set_size_inches(7, 4)
        fig_summary.tight_layout()
        st.pyplot(fig_summary)
        plt.close(fig_summary)

        # ── Waterfall plot for the single instance ───────────────────
        st.subheader("SHAP Waterfall (Individual Feature Impact)")
        explanation = shap.Explanation(
            values=shap_vals_fraud[0],
            base_values=base_value,
            data=scaled_df.iloc[0].values,
            feature_names=list(scaled_df.columns),
        )
        fig_wf, _ = plt.subplots(figsize=(7, 5))
        shap.plots.waterfall(explanation, show=False, max_display=15)
        fig_wf = plt.gcf()
        fig_wf.set_size_inches(7, 5)
        fig_wf.tight_layout()
        st.pyplot(fig_wf)
        plt.close(fig_wf)

        # ── Force plot for the single instance ───────────────────────
        st.subheader("SHAP Force Plot (Push Toward Fraud / Legitimate)")
        shap.force_plot(
            base_value, shap_vals_fraud[0], scaled_df.iloc[0],
            matplotlib=True, show=False,
        )
        fig_force = plt.gcf()
        fig_force.set_size_inches(9, 2.5)
        fig_force.tight_layout()
        st.pyplot(fig_force)
        plt.close(fig_force)
    else:
        st.info("Click the button to load a random transaction and view SHAP explanations.")

elif page == "🗄️  Data Explorer":
    st.markdown('<div class="grad-title">Data Explorer</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-sub">Browse transactions stored in MongoDB · fraud_db.transactions</div>', unsafe_allow_html=True)

    f1, f2, f3 = st.columns([1.2, 0.8, 1])
    with f1:
        flt_cls = st.selectbox("Filter by Class", ["All transactions", "Legitimate (Class=0)", "Fraudulent (Class=1)"])
    with f2:
        n_show = st.selectbox("Records to sample", [50, 100, 200, 500])
    with f3:
        st.markdown('<div style="padding-top:28px;">', unsafe_allow_html=True)
        load_btn = st.button("🔄  Load from MongoDB", type="primary")
        st.markdown('</div>', unsafe_allow_html=True)

    cls_map2 = {"All transactions": None, "Legitimate (Class=0)": 0, "Fraudulent (Class=1)": 1}

    if load_btn:
        with st.spinner(f"Fetching {n_show} records..."):
            df_exp = fetch_transactions(n_show, cls_map2[flt_cls])
        st.session_state["exp_df"] = df_exp

    df_exp = st.session_state.get("exp_df", pd.DataFrame())

    if not df_exp.empty:
        # Stats row
        st.markdown('<div class="hr"></div>', unsafe_allow_html=True)
        s1, s2, s3, s4 = st.columns(4)
        stat_cards = [
            (s1, "#60a5fa", f"{len(df_exp):,}",          "Records Sampled"),
            (s2, "#f87171", f"{int(df_exp['Class'].sum())}", "Fraud in Sample"),
            (s3, "#fbbf24", f"€{df_exp['Amount'].mean():.2f}", "Avg Amount"),
            (s4, "#a78bfa", f"€{df_exp['Amount'].max():.2f}", "Max Amount"),
        ]
        for col, color, val, lbl in stat_cards:
            with col:
                st.markdown(f'<div class="kpi-card"><div class="kpi-val" style="color:{color};">{val}</div><div class="kpi-lbl">{lbl}</div></div>', unsafe_allow_html=True)

        st.markdown('<div class="hr"></div>', unsafe_allow_html=True)
        st.markdown('<div class="sec-lbl">Transaction Records (V8–V28 hidden for readability)</div>', unsafe_allow_html=True)

        disp_cols = ["Time","Amount","V1","V2","V3","V4","V5","V6","V7","Class"]
        df_show   = df_exp[disp_cols].copy()
        df_show["Class"] = df_show["Class"].map({0: "✅ Legit", 1: "🚨 Fraud"})
        fmt_dict  = {c: "{:.4f}" for c in disp_cols if c not in ["Time","Class"]}
        fmt_dict["Time"] = "{:.0f}"

        try:
            styled = (df_show.style
                      .map(lambda v: "color:#f87171;font-weight:700;" if v == "🚨 Fraud" else "color:#34d399;", subset=["Class"])
                      .format(fmt_dict))
        except AttributeError:
            styled = (df_show.style
                      .applymap(lambda v: "color:#f87171;font-weight:700;" if v == "🚨 Fraud" else "color:#34d399;", subset=["Class"])
                      .format(fmt_dict))

        st.dataframe(styled, use_container_width=True, height=420)
        st.markdown(f'<div style="color:rgba(255,255,255,.22);font-size:.72rem;margin-top:6px;">{len(df_exp):,} randomly sampled from MongoDB · fraud_db.transactions</div>', unsafe_allow_html=True)

        # Quick interactive chart
        st.markdown('<div class="sec-lbl">Amount Distribution in Sample</div>', unsafe_allow_html=True)
        df_l = df_exp[df_exp["Class"] == 0]["Amount"]
        df_f = df_exp[df_exp["Class"] == 1]["Amount"]
        fig  = go.Figure()
        fig.add_trace(go.Histogram(x=df_l, name="Legitimate", marker_color="#60a5fa", opacity=0.75, nbinsx=50))
        fig.add_trace(go.Histogram(x=df_f, name="Fraudulent", marker_color="#f87171", opacity=0.9,  nbinsx=30))
        fig.update_layout(
            barmode="overlay",
            paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
            font={"color":"rgba(255,255,255,0.7)","family":"Inter"},
            xaxis={"title":"Amount (€)","gridcolor":"rgba(255,255,255,0.05)","range":[0,3000]},
            yaxis={"title":"Count","gridcolor":"rgba(255,255,255,0.05)"},
            legend={"bgcolor":"rgba(0,0,0,0)"},
            margin=dict(l=10,r=10,t=20,b=10),
            height=300,
        )
        st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    else:
        st.markdown("""<div class="empty-state">
            <div style="font-size:3rem;margin-bottom:14px;">🗄️</div>
            <div>Click 'Load from MongoDB' to browse transactions</div>
        </div>""", unsafe_allow_html=True)
