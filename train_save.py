# -*- coding: utf-8 -*-
"""
train_save.py
Trains the Random Forest model from MongoDB data and saves it to disk.
Run this once before launching the Streamlit dashboard.
"""

import sys
sys.stdout.reconfigure(encoding="utf-8")

import os
import time
import numpy as np
import pandas as pd
import joblib

from pymongo import MongoClient
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler
from sklearn.ensemble import RandomForestClassifier
from imblearn.over_sampling import SMOTE

MONGO_URI    = "mongodb://localhost:27017/"
DB_NAME      = "fraud_db"
MODEL_DIR    = "models"
RANDOM_STATE = 42

os.makedirs(MODEL_DIR, exist_ok=True)

print("=" * 60)
print("  Random Forest — Train & Save")
print("=" * 60)

# ── 1. Load from MongoDB ─────────────────────────────────────
print("\n[1/5] Connecting to MongoDB and loading data...")
t0 = time.time()
client = MongoClient(MONGO_URI, serverSelectionTimeoutMS=5000)
client.server_info()
df = pd.DataFrame(list(client[DB_NAME].transactions.find({}, {"_id": 0})))
print(f"      Loaded {len(df):,} records  ({time.time()-t0:.1f}s)")

# ── 2. Preprocess ─────────────────────────────────────────────
print("\n[2/5] Preprocessing...")
X = df.drop(columns=["Class"])
y = df["Class"]
feature_names = X.columns.tolist()

scaler = StandardScaler()
X[["Time", "Amount"]] = scaler.fit_transform(X[["Time", "Amount"]])
print(f"      StandardScaler applied. Features: {len(feature_names)}")

# ── 3. Split ──────────────────────────────────────────────────
print("\n[3/5] Splitting train/test (80/20, stratified)...")
X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.20, random_state=RANDOM_STATE, stratify=y
)
print(f"      Train: {len(X_train):,}  |  Test: {len(X_test):,}")

# ── 4. SMOTE ──────────────────────────────────────────────────
print("\n[4/5] Applying SMOTE on training set...")
t0 = time.time()
smote = SMOTE(random_state=RANDOM_STATE)
X_train_res, y_train_res = smote.fit_resample(X_train, y_train)
print(f"      Balanced: {(y_train_res==0).sum():,} legit  |  {(y_train_res==1).sum():,} fraud  ({time.time()-t0:.1f}s)")

# ── 5. Train Random Forest ────────────────────────────────────
print("\n[5/5] Training Random Forest (100 trees, max_depth=12)...")
print("      This may take ~5 minutes...")
t0 = time.time()
rf = RandomForestClassifier(
    n_estimators=100, max_depth=12,
    n_jobs=-1, random_state=RANDOM_STATE
)
rf.fit(X_train_res, y_train_res)
elapsed = time.time() - t0
print(f"      Trained in {elapsed:.1f}s")

# ── Save ──────────────────────────────────────────────────────
joblib.dump(rf,           f"{MODEL_DIR}/random_forest_model.pkl")
joblib.dump(scaler,       f"{MODEL_DIR}/scaler.pkl")
joblib.dump(feature_names, f"{MODEL_DIR}/feature_names.pkl")

print(f"\n[DONE] Saved to '{MODEL_DIR}/':")
print(f"       - random_forest_model.pkl")
print(f"       - scaler.pkl")
print(f"       - feature_names.pkl")
print("\n  You can now launch the dashboard:  streamlit run dashboard.py")
print("=" * 60)
