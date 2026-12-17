import joblib
import shap
import numpy as np
import pandas as pd
from pathlib import Path

MODEL_DIR = Path(__file__).parent / "models"

# Load model, scaler, and feature names (these are saved by train_save.py)
model = joblib.load(MODEL_DIR / "random_forest_model.pkl")
scaler = joblib.load(MODEL_DIR / "scaler.pkl")
feature_names = joblib.load(MODEL_DIR / "feature_names.pkl")

# SHAP explainer for tree models
explainer = shap.TreeExplainer(model)


def get_shap_values(df: pd.DataFrame) -> tuple:
    """Return SHAP values for the provided DataFrame (fraud class only).

    The DataFrame should contain the raw features (including 'Time' and 'Amount').
    The function scales 'Time' and 'Amount' using the saved scaler before computing SHAP.

    Returns
    -------
    shap_vals_fraud : np.ndarray
        SHAP values for the fraud class, shape (n_samples, n_features).
    base_value : float
        Expected value (base prediction) for the fraud class.
    scaled_df : pd.DataFrame
        The scaled input data used for SHAP computation.
    """
    df = df.copy()
    # Scale Time and Amount as done during training
    df[["Time", "Amount"]] = scaler.transform(df[["Time", "Amount"]])
    # Ensure column order matches training features
    df = df[feature_names]
    sv = explainer.shap_values(df)

    # TreeExplainer returns shape (n_samples, n_features, n_classes) as a 3-D
    # numpy array for binary classification in shap >=0.43.  Older versions
    # may return a list of two 2-D arrays.
    if isinstance(sv, np.ndarray) and sv.ndim == 3:
        shap_vals_fraud = sv[:, :, 1]           # fraud class
        base_value = float(explainer.expected_value[1])
    elif isinstance(sv, list):
        shap_vals_fraud = sv[1]                 # fraud class
        base_value = float(explainer.expected_value[1])
    else:
        shap_vals_fraud = sv
        base_value = float(explainer.expected_value)

    return shap_vals_fraud, base_value, df
