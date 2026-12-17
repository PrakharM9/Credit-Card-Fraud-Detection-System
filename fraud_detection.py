# -*- coding: utf-8 -*-
"""
============================================================
  CREDIT CARD FRAUD DETECTION SYSTEM
  - MongoDB + PyMongo for data storage
  - Models: Logistic Regression, Decision Tree, Random Forest
  - Metrics: Accuracy, R², MAE, Precision, Recall, F1-Score
  - Visualizations: ROC curves, Confusion Matrices, Feature Importance
============================================================
"""

import os
import warnings
import time
import numpy as np
import pandas as pd
import sys
sys.stdout.reconfigure(encoding="utf-8")

import matplotlib
matplotlib.use('Agg')   # non-interactive backend - safe on all OSes
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
import seaborn as sns

from pymongo import MongoClient, ASCENDING
from pymongo.errors import BulkWriteError

from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler
from sklearn.linear_model import LogisticRegression
from sklearn.tree import DecisionTreeClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    r2_score, mean_absolute_error, confusion_matrix,
    roc_curve, auc, classification_report
)
from imblearn.over_sampling import SMOTE

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
#  CONFIGURATION
# ─────────────────────────────────────────────
CSV_PATH        = "creditcard.csv"
MONGO_URI       = "mongodb://localhost:27017/"
DB_NAME         = "fraud_db"
COLLECTION_DATA = "transactions"
COLLECTION_RES  = "model_results"
PLOTS_DIR       = "plots"
BATCH_SIZE      = 5000          # batch size for MongoDB inserts
TEST_SIZE       = 0.20
RANDOM_STATE    = 42

os.makedirs(PLOTS_DIR, exist_ok=True)

# ─────────────────────────────────────────────
#  PRETTY PRINT HELPERS
# ─────────────────────────────────────────────
SEP  = "=" * 65
SEP2 = "-" * 65

def banner(title: str):
    print(f"\n{SEP}")
    print(f"  {title}")
    print(SEP)

def section(title: str):
    print(f"\n{SEP2}")
    print(f"  {title}")
    print(SEP2)


# ══════════════════════════════════════════════════════════════
#  PHASE 1 — MongoDB CONNECTION & DATA INGESTION
# ══════════════════════════════════════════════════════════════
banner("PHASE 1 — MongoDB Connection & Data Ingestion")

# ── 1-A  Load CSV ────────────────────────────────────────────
section("Loading dataset from CSV")
print(f"  Reading: {CSV_PATH}  …")
t0 = time.time()
df_raw = pd.read_csv(CSV_PATH)
print(f"  ✓  Loaded {len(df_raw):,} rows × {df_raw.shape[1]} cols  ({time.time()-t0:.1f}s)")
print(f"  Columns : {df_raw.columns.tolist()}")
print(f"  Dtypes  :\n{df_raw.dtypes}")
print(f"\n  Class distribution (raw):")
print(df_raw["Class"].value_counts().to_string())

# ── 1-B  Connect to MongoDB ──────────────────────────────────
section("Connecting to MongoDB")
try:
    client  = MongoClient(MONGO_URI, serverSelectionTimeoutMS=5000)
    client.server_info()                # will raise if not reachable
    db      = client[DB_NAME]
    col_tx  = db[COLLECTION_DATA]
    col_res = db[COLLECTION_RES]
    print(f"  ✓  Connected  →  {MONGO_URI}  /  DB: {DB_NAME}")
except Exception as e:
    print(f"\n  [ERROR] Cannot connect to MongoDB: {e}")
    print("  Make sure 'mongod' is running on localhost:27017")
    raise SystemExit(1)

# ── 1-C  Insert data (idempotent) ────────────────────────────
section("Inserting transactions into MongoDB")
existing = col_tx.count_documents({})
if existing >= len(df_raw):
    print(f"  ✓  Collection already has {existing:,} docs — skipping insert.")
else:
    col_tx.drop()
    records = df_raw.to_dict(orient="records")
    total   = len(records)
    inserted = 0
    for i in range(0, total, BATCH_SIZE):
        batch = records[i : i + BATCH_SIZE]
        col_tx.insert_many(batch, ordered=False)
        inserted += len(batch)
        pct = inserted / total * 100
        print(f"  Inserted {inserted:>7,} / {total:,}  ({pct:.1f}%)", end="\r")
    print(f"\n  ✓  All {inserted:,} documents inserted into '{COLLECTION_DATA}'.")

col_tx.create_index([("Class", ASCENDING)])

# ── 1-D  Fetch back from MongoDB ────────────────────────────
section("Fetching data back from MongoDB")
t0 = time.time()
cursor = col_tx.find({}, {"_id": 0})
df     = pd.DataFrame(list(cursor))
print(f"  ✓  Fetched {len(df):,} records from MongoDB  ({time.time()-t0:.1f}s)")
print(f"  Sample (first 3 rows):\n{df.head(3)}\n")


# ══════════════════════════════════════════════════════════════
#  PHASE 2 — EXPLORATORY DATA ANALYSIS
# ══════════════════════════════════════════════════════════════
banner("PHASE 2 — Exploratory Data Analysis")

section("Basic statistics")
print(df.describe().T.to_string())

fraud_count = df["Class"].sum()
legit_count = len(df) - fraud_count
fraud_pct   = fraud_count / len(df) * 100
print(f"\n  Legitimate  : {legit_count:,}  ({100 - fraud_pct:.4f}%)")
print(f"  Fraudulent  : {fraud_count:,}  ({fraud_pct:.4f}%)")

# ── Plot 1: Class Distribution ───────────────────────────────
fig, axes = plt.subplots(1, 2, figsize=(14, 5))
fig.suptitle("Credit Card Fraud — Class Distribution", fontsize=15, fontweight="bold", y=1.02)

colors = ["#2196F3", "#F44336"]
bars = axes[0].bar(["Legitimate", "Fraudulent"], [legit_count, fraud_count], color=colors, edgecolor="white", width=0.5)
axes[0].set_title("Transaction Count by Class", fontsize=12, fontweight="bold")
axes[0].set_ylabel("Count")
for bar, val in zip(bars, [legit_count, fraud_count]):
    axes[0].text(bar.get_x() + bar.get_width() / 2, bar.get_height() * 1.01,
                 f"{val:,}", ha="center", va="bottom", fontweight="bold", fontsize=10)
axes[0].set_yscale("log")
axes[0].grid(axis="y", alpha=0.4)

wedges, texts, autotexts = axes[1].pie(
    [legit_count, fraud_count],
    labels=["Legitimate", "Fraudulent"],
    autopct="%1.3f%%",
    colors=colors,
    startangle=140,
    wedgeprops=dict(edgecolor="white", linewidth=2),
    textprops=dict(fontsize=11)
)
autotexts[1].set_fontsize(9)
axes[1].set_title("Proportion", fontsize=12, fontweight="bold")

plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/01_class_distribution.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"\n  ✓  Saved → {PLOTS_DIR}/01_class_distribution.png")

# ── Plot 2: Transaction Amount Distribution ──────────────────
fig, axes = plt.subplots(1, 2, figsize=(14, 5))
fig.suptitle("Transaction Amount Distribution: Fraud vs Legitimate", fontsize=13, fontweight="bold")

df_legit = df[df["Class"] == 0]["Amount"]
df_fraud = df[df["Class"] == 1]["Amount"]

axes[0].hist(df_legit, bins=80, color="#2196F3", alpha=0.7, label="Legitimate")
axes[0].hist(df_fraud, bins=80, color="#F44336", alpha=0.85, label="Fraudulent")
axes[0].set_xlim(0, 2000)
axes[0].set_xlabel("Amount (€)")
axes[0].set_ylabel("Frequency")
axes[0].set_title("Amount Histogram (≤ €2000)", fontsize=11)
axes[0].legend()
axes[0].grid(alpha=0.3)

axes[1].boxplot([df_legit, df_fraud], labels=["Legitimate", "Fraudulent"],
                patch_artist=True,
                boxprops=dict(facecolor="#2196F3", alpha=0.6),
                medianprops=dict(color="black", linewidth=2),
                flierprops=dict(marker="o", markersize=2, alpha=0.4))
axes[1].set_ylabel("Amount (€)")
axes[1].set_title("Amount Box Plot", fontsize=11)
axes[1].grid(axis="y", alpha=0.3)

plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/02_amount_distribution.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/02_amount_distribution.png")

# ── Plot 3: Correlation Heatmap (top features) ───────────────
section("Correlation heatmap")
corr_features = ["V1","V2","V3","V4","V7","V9","V10","V11","V12","V14","V16","V17","Amount","Class"]
corr = df[corr_features].corr()

fig, ax = plt.subplots(figsize=(12, 10))
mask = np.triu(np.ones_like(corr, dtype=bool), k=1)
sns.heatmap(corr, annot=True, fmt=".2f", cmap="RdYlGn",
            center=0, vmin=-1, vmax=1,
            linewidths=0.5, linecolor="white",
            ax=ax, cbar_kws={"shrink": 0.8})
ax.set_title("Feature Correlation Matrix (Selected Features)", fontsize=13, fontweight="bold", pad=12)
plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/03_correlation_heatmap.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/03_correlation_heatmap.png")

# ── Plot 4: Top features correlated with fraud ───────────────
section("Features most correlated with fraud")
feat_corr = df.corr()["Class"].drop("Class").abs().sort_values(ascending=False)
top_feats  = feat_corr.head(15)
print(f"\n  Top 15 features by |correlation| with Class:\n{top_feats.to_string()}")

fig, ax = plt.subplots(figsize=(10, 6))
top_feats.plot(kind="barh", ax=ax,
               color=plt.cm.RdYlGn_r(np.linspace(0.2, 0.9, len(top_feats))))
ax.set_xlabel("|Pearson Correlation| with Class (Fraud)")
ax.set_title("Top 15 Features Correlated with Fraud", fontsize=13, fontweight="bold")
ax.invert_yaxis()
ax.grid(axis="x", alpha=0.4)
plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/04_feature_correlation_fraud.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/04_feature_correlation_fraud.png")


# ══════════════════════════════════════════════════════════════
#  PHASE 3 — PREPROCESSING
# ══════════════════════════════════════════════════════════════
banner("PHASE 3 — Preprocessing")

section("Feature Engineering & Scaling")
X = df.drop(columns=["Class"])
y = df["Class"]

# Scale Time and Amount (V1-V28 are already PCA-scaled)
scaler = StandardScaler()
X[["Time", "Amount"]] = scaler.fit_transform(X[["Time", "Amount"]])
print("  ✓  StandardScaler applied to 'Time' and 'Amount'.")

section("Train / Test Split  (80 / 20)")
X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=TEST_SIZE, random_state=RANDOM_STATE, stratify=y
)
print(f"  Train set : {X_train.shape[0]:,} samples  (fraud: {y_train.sum():,})")
print(f"  Test  set : {X_test.shape[0]:,} samples  (fraud: {y_test.sum():,})")

section("SMOTE — Handling Class Imbalance (train set only)")
print("  Applying SMOTE …")
t0 = time.time()
smote = SMOTE(random_state=RANDOM_STATE)
X_train_res, y_train_res = smote.fit_resample(X_train, y_train)
print(f"  ✓  Resampled in {time.time()-t0:.1f}s")
print(f"  Before SMOTE → Legit: {(y_train==0).sum():,}  |  Fraud: {(y_train==1).sum():,}")
print(f"  After  SMOTE → Legit: {(y_train_res==0).sum():,}  |  Fraud: {(y_train_res==1).sum():,}")


# ══════════════════════════════════════════════════════════════
#  PHASE 4 — MODEL TRAINING
# ══════════════════════════════════════════════════════════════
banner("PHASE 4 — Model Training")

models = {
    "Logistic Regression": LogisticRegression(
        max_iter=1000, solver="lbfgs", C=1.0, random_state=RANDOM_STATE
    ),
    "Decision Tree": DecisionTreeClassifier(
        max_depth=10, min_samples_split=20, random_state=RANDOM_STATE
    ),
    "Random Forest": RandomForestClassifier(
        n_estimators=100, max_depth=12, n_jobs=-1, random_state=RANDOM_STATE
    ),
}

trained_models  = {}
predictions     = {}
pred_probas     = {}

for name, model in models.items():
    section(f"Training — {name}")
    t0 = time.time()
    model.fit(X_train_res, y_train_res)
    elapsed = time.time() - t0
    print(f"  ✓  Trained in {elapsed:.1f}s")

    y_pred      = model.predict(X_test)
    y_proba     = model.predict_proba(X_test)[:, 1]

    trained_models[name] = model
    predictions[name]    = y_pred
    pred_probas[name]    = y_proba


# ══════════════════════════════════════════════════════════════
#  PHASE 5 — EVALUATION METRICS
# ══════════════════════════════════════════════════════════════
banner("PHASE 5 — Evaluation Metrics")

results_list = []

for name in models:
    y_pred  = predictions[name]
    y_proba = pred_probas[name]

    acc       = accuracy_score(y_test, y_pred)
    prec      = precision_score(y_test, y_pred, zero_division=0)
    rec       = recall_score(y_test, y_pred, zero_division=0)
    f1        = f1_score(y_test, y_pred, zero_division=0)
    r2        = r2_score(y_test, y_pred)
    mae       = mean_absolute_error(y_test, y_pred)
    fpr, tpr, _ = roc_curve(y_test, y_proba)
    roc_auc   = auc(fpr, tpr)

    section(f"Results — {name}")
    print(f"  Accuracy   : {acc:.4f}  ({acc*100:.2f}%)")
    print(f"  Precision  : {prec:.4f}")
    print(f"  Recall     : {rec:.4f}")
    print(f"  F1-Score   : {f1:.4f}")
    print(f"  R² Score   : {r2:.4f}")
    print(f"  MAE        : {mae:.4f}")
    print(f"  ROC-AUC    : {roc_auc:.4f}")
    print(f"\n  Classification Report:\n{classification_report(y_test, y_pred, target_names=['Legitimate','Fraudulent'])}")

    results_list.append({
        "model"      : name,
        "accuracy"   : round(acc,  4),
        "precision"  : round(prec, 4),
        "recall"     : round(rec,  4),
        "f1_score"   : round(f1,   4),
        "r2_score"   : round(r2,   4),
        "mae"        : round(mae,  4),
        "roc_auc"    : round(roc_auc, 4),
        "fpr"        : fpr.tolist(),
        "tpr"        : tpr.tolist(),
    })

# ── Summary comparison table ─────────────────────────────────
section("Model Comparison Summary")
df_results = pd.DataFrame([{k: v for k, v in r.items() if k not in ("fpr","tpr")}
                            for r in results_list])
df_results = df_results.set_index("model")
print(df_results.to_string())


# ══════════════════════════════════════════════════════════════
#  PHASE 6 — STORE RESULTS IN MONGODB
# ══════════════════════════════════════════════════════════════
banner("PHASE 6 — Storing Results in MongoDB")

col_res.drop()
col_res.insert_many(results_list)
print(f"  ✓  {len(results_list)} model results stored in '{DB_NAME}.{COLLECTION_RES}'")

section("Verifying stored results")
for doc in col_res.find({}, {"_id": 0, "fpr": 0, "tpr": 0}):
    print(f"\n  Model    : {doc['model']}")
    print(f"  Accuracy : {doc['accuracy']}   |  F1: {doc['f1_score']}   |  ROC-AUC: {doc['roc_auc']}")
    print(f"  Precision: {doc['precision']}  |  Recall: {doc['recall']}")
    print(f"  R² Score : {doc['r2_score']}  |  MAE: {doc['mae']}")


# ══════════════════════════════════════════════════════════════
#  PHASE 7 — VISUALIZATIONS
# ══════════════════════════════════════════════════════════════
banner("PHASE 7 — Visualizations")

# ── Plot 5: ROC Curves ───────────────────────────────────────
section("ROC Curve (all models)")
fig, ax = plt.subplots(figsize=(9, 7))
roc_colors = ["#2196F3", "#FF9800", "#4CAF50"]
for res, color in zip(results_list, roc_colors):
    fpr = np.array(res["fpr"])
    tpr = np.array(res["tpr"])
    ax.plot(fpr, tpr, lw=2.5, color=color,
            label=f"{res['model']}  (AUC = {res['roc_auc']:.4f})")

ax.plot([0, 1], [0, 1], "k--", lw=1.5, label="Random Classifier (AUC = 0.5000)")
ax.fill_between(fpr, tpr, alpha=0.03, color=roc_colors[-1])
ax.set_xlabel("False Positive Rate", fontsize=12)
ax.set_ylabel("True Positive Rate (Recall)", fontsize=12)
ax.set_title("ROC Curve Comparison — All Models", fontsize=14, fontweight="bold")
ax.legend(loc="lower right", fontsize=10)
ax.grid(alpha=0.3)
ax.set_xlim([-0.01, 1.01])
ax.set_ylim([-0.01, 1.05])
plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/05_roc_curves.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/05_roc_curves.png")

# ── Plot 6: Confusion Matrices (3-panel) ─────────────────────
section("Confusion Matrices")
fig, axes = plt.subplots(1, 3, figsize=(18, 5))
fig.suptitle("Confusion Matrices — All Models", fontsize=14, fontweight="bold", y=1.02)

cm_colors = ["Blues", "Oranges", "Greens"]
for ax, name, cmap in zip(axes, models.keys(), cm_colors):
    cm = confusion_matrix(y_test, predictions[name])
    cm_norm = cm.astype(float) / cm.sum(axis=1)[:, np.newaxis]

    sns.heatmap(cm, annot=True, fmt="d", cmap=cmap, ax=ax,
                xticklabels=["Legitimate", "Fraudulent"],
                yticklabels=["Legitimate", "Fraudulent"],
                linewidths=1, linecolor="white",
                cbar=False, annot_kws={"size": 13, "weight": "bold"})

    # Add percentage annotations
    for i in range(2):
        for j in range(2):
            ax.text(j + 0.5, i + 0.72, f"({cm_norm[i,j]*100:.1f}%)",
                    ha="center", va="center", fontsize=9, color="grey")

    acc = accuracy_score(y_test, predictions[name])
    ax.set_title(f"{name}\nAccuracy: {acc*100:.2f}%", fontsize=11, fontweight="bold")
    ax.set_xlabel("Predicted Label", fontsize=10)
    ax.set_ylabel("True Label", fontsize=10)

plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/06_confusion_matrices.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/06_confusion_matrices.png")

# ── Plot 7: Feature Importance (Random Forest) ──────────────
section("Feature Importance (Random Forest)")
rf_model     = trained_models["Random Forest"]
importances  = rf_model.feature_importances_
feat_names   = X.columns.tolist()
feat_imp_df  = pd.Series(importances, index=feat_names).sort_values(ascending=False).head(20)

fig, ax = plt.subplots(figsize=(11, 7))
palette = plt.cm.viridis(np.linspace(0.2, 0.85, len(feat_imp_df)))
feat_imp_df.plot(kind="barh", ax=ax, color=palette[::-1])
ax.invert_yaxis()
ax.set_xlabel("Feature Importance Score (Gini)", fontsize=12)
ax.set_title("Top 20 Feature Importances — Random Forest", fontsize=13, fontweight="bold")
ax.grid(axis="x", alpha=0.4)
for i, (val, name) in enumerate(zip(feat_imp_df.values, feat_imp_df.index)):
    ax.text(val + 0.001, i, f"{val:.4f}", va="center", fontsize=8)
plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/07_feature_importance.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/07_feature_importance.png")

# ── Plot 8: Metrics Comparison Bar Chart ─────────────────────
section("Model Metrics Comparison")
metric_cols  = ["accuracy", "precision", "recall", "f1_score", "r2_score", "roc_auc"]
metric_labels= ["Accuracy", "Precision", "Recall", "F1-Score", "R² Score", "ROC-AUC"]
model_names  = df_results.index.tolist()
bar_colors   = ["#2196F3", "#FF9800", "#4CAF50"]

x     = np.arange(len(metric_labels))
width = 0.25

fig, ax = plt.subplots(figsize=(14, 6))
for i, (mname, color) in enumerate(zip(model_names, bar_colors)):
    vals = [df_results.loc[mname, col] for col in metric_cols]
    bars = ax.bar(x + i * width, vals, width, label=mname, color=color, alpha=0.85, edgecolor="white")
    for bar in bars:
        ax.text(bar.get_x() + bar.get_width() / 2,
                bar.get_height() + 0.005,
                f"{bar.get_height():.3f}",
                ha="center", va="bottom", fontsize=7.5, rotation=45)

ax.set_xticks(x + width)
ax.set_xticklabels(metric_labels, fontsize=11)
ax.set_ylim(0, 1.18)
ax.set_ylabel("Score", fontsize=12)
ax.set_title("Model Performance Comparison — All Metrics", fontsize=13, fontweight="bold")
ax.legend(fontsize=10)
ax.grid(axis="y", alpha=0.35)
plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/08_metrics_comparison.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/08_metrics_comparison.png")

# ── Plot 9: Fraud Prediction Score Distribution ──────────────
section("Fraud Score Distribution (Random Forest probabilities)")
rf_probas_legit = pred_probas["Random Forest"][y_test == 0]
rf_probas_fraud = pred_probas["Random Forest"][y_test == 1]

fig, ax = plt.subplots(figsize=(10, 5))
ax.hist(rf_probas_legit, bins=80, color="#2196F3", alpha=0.7, label="Legitimate (actual)", density=True)
ax.hist(rf_probas_fraud, bins=40, color="#F44336", alpha=0.85, label="Fraudulent (actual)", density=True)
ax.axvline(0.5, color="black", linestyle="--", lw=2, label="Decision Threshold (0.5)")
ax.set_xlabel("Predicted Fraud Probability", fontsize=12)
ax.set_ylabel("Density", fontsize=12)
ax.set_title("Fraud Probability Score Distribution — Random Forest", fontsize=13, fontweight="bold")
ax.legend(fontsize=10)
ax.grid(alpha=0.3)
plt.tight_layout()
plt.savefig(f"{PLOTS_DIR}/09_fraud_score_distribution.png", dpi=150, bbox_inches="tight")
plt.close()
print(f"  ✓  Saved → {PLOTS_DIR}/09_fraud_score_distribution.png")


# ══════════════════════════════════════════════════════════════
#  FINAL SUMMARY
# ══════════════════════════════════════════════════════════════
banner("FINAL SUMMARY")
print(f"\n{'Model':<22} {'Accuracy':>9} {'Precision':>10} {'Recall':>8} {'F1':>8} {'R²':>8} {'MAE':>8} {'AUC':>8}")
print("─" * 83)
for _, row in df_results.iterrows():
    print(f"{row.name:<22} {row.accuracy:>9.4f} {row.precision:>10.4f} {row.recall:>8.4f} "
          f"{row.f1_score:>8.4f} {row.r2_score:>8.4f} {row.mae:>8.4f} {row.roc_auc:>8.4f}")

best_f1   = df_results["f1_score"].idxmax()
best_auc  = df_results["roc_auc"].idxmax()
print(f"\n  [BEST] Best F1-Score  : {best_f1}  ({df_results.loc[best_f1, 'f1_score']:.4f})")
print(f"  [BEST] Best ROC-AUC   : {best_auc}  ({df_results.loc[best_auc, 'roc_auc']:.4f})")

print(f"\n  MongoDB Collections:")
print(f"    • {DB_NAME}.{COLLECTION_DATA}   — {col_tx.count_documents({}):,} transaction records")
print(f"    • {DB_NAME}.{COLLECTION_RES} — {col_res.count_documents({})} model evaluation results")

print(f"\n  Saved Plots ({PLOTS_DIR}/):")
for f in sorted(os.listdir(PLOTS_DIR)):
    if f.endswith(".png"):
        print(f"    • {f}")

print(f"\n{SEP}")
print("  [DONE]  Credit Card Fraud Detection System - COMPLETE")
print(f"{SEP}\n")
