import joblib
import shap
import numpy as np
import pandas as pd
from pathlib import Path
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

MODEL_DIR = Path('models')
model = joblib.load(MODEL_DIR / 'random_forest_model.pkl')
scaler = joblib.load(MODEL_DIR / 'scaler.pkl')
feature_names = joblib.load(MODEL_DIR / 'feature_names.pkl')
explainer = shap.TreeExplainer(model)

from shap_explainer import get_shap_values

# Test with 1 sample row
df = pd.DataFrame([{f"V{i}": 0.0 for i in range(1, 29)} | {"Time": 100.0, "Amount": 50.0}])
shap_vals_fraud, base_value, scaled_df = get_shap_values(df)

print("Base value:", base_value)
print("shap_vals_fraud shape:", shap_vals_fraud.shape)

# Plot 1: Summary
plt.clf()
plt.close('all')
shap.summary_plot(shap_vals_fraud, scaled_df, plot_type="bar", show=False, max_display=15)
fig_summary = plt.gcf()
fig_summary.savefig('test_plot1_summary.png', bbox_inches='tight')
plt.close(fig_summary)
print("Saved summary")

# Plot 2: Waterfall
plt.clf()
plt.close('all')
explanation = shap.Explanation(
    values=shap_vals_fraud[0],
    base_values=base_value,
    data=scaled_df.iloc[0].values,
    feature_names=list(scaled_df.columns),
)
shap.plots.waterfall(explanation, show=False, max_display=15)
fig_wf = plt.gcf()
fig_wf.savefig('test_plot2_waterfall.png', bbox_inches='tight')
plt.close(fig_wf)
print("Saved waterfall")

# Plot 3: Force
plt.clf()
plt.close('all')
shap.force_plot(base_value, shap_vals_fraud[0], scaled_df.iloc[0], matplotlib=True, show=False)
fig_force = plt.gcf()
fig_force.savefig('test_plot3_force.png', bbox_inches='tight')
plt.close(fig_force)
print("Saved force")
