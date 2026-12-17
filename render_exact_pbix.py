import glob
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as patches

# 1. Load exact data
sp_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/shortest_path/*.csv')[0]
deg_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/degree_results/*.csv')[0]
edges_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/edges/*.csv')[0]

df_sp = pd.read_csv(sp_file)
df_deg = pd.read_csv(deg_file).sort_values(by='total_connections', ascending=False)
df_edges = pd.read_csv(edges_file)

# Aggregate routes
route_trips = df_edges.groupby('route_id')['trip_count'].sum().sort_values(ascending=False).head(12)
route_dist = df_edges.groupby('route_id')['distance_km'].mean().sort_values(ascending=False).head(10)

# 2. Canvas setup matching Power BI 1280x720 (16:9 ratio)
fig = plt.figure(figsize=(16, 9), facecolor='#F4F6F9', dpi=220)

# Title Text Box: "Bus Route Optimization using GraphX" (pos: x=313, y=15, w=710, h=103)
# In normalized figure coords (top is 1.0, bottom 0.0)
fig.text(0.5, 0.94, "Bus Route Optimization using GraphX",
         color="#142D4E", fontsize=24, fontweight='bold', fontfamily='Arial', ha='center', va='center')

# Function to draw container box
def draw_card_box(ax_coords, title=None):
    rect = patches.FancyBboxPatch((ax_coords[0], ax_coords[1]), ax_coords[2], ax_coords[3],
                                  boxstyle="round,pad=0.005,rounding_size=0.01",
                                  facecolor="#FFFFFF", edgecolor="#D1D5DB", linewidth=1.2,
                                  transform=fig.transFigure, figure=fig, zorder=1)
    fig.patches.append(rect)
    if title:
        fig.text(ax_coords[0] + 0.015, ax_coords[1] + ax_coords[3] - 0.025, title,
                 color="#142D4E", fontsize=11, fontweight='bold', fontfamily='Arial', va='top')

# Coordinates mapping from 1280x720 to figure (0 to 1)
# X_norm = X / 1280, Y_norm = (720 - Y - H) / 720, W_norm = W / 1280, H_norm = H / 720
def pbi_to_norm(x, y, w, h):
    return (x / 1280.0, (720.0 - y - h) / 720.0, w / 1280.0, h / 720.0)

# VISUAL 0: Top 10 Most Connected Bus Stops (Degree Centrality)
# pos: (36.6, 132.2, 488.8, 263.3)
v0_box = pbi_to_norm(36.6, 132.2, 488.8, 263.3)
draw_card_box(v0_box, "Top 10 Most Connected Bus Stops (Degree Centrality)")
ax0 = fig.add_axes([v0_box[0] + 0.02, v0_box[1] + 0.02, v0_box[2] - 0.04, v0_box[3] - 0.06])
ax0.set_facecolor('#FFFFFF')
top10 = df_deg.head(10).iloc[::-1]
names = [n[:22] for n in top10['stop_name']]
bars0 = ax0.barh(names, top10['total_connections'], color='#1E40AF', height=0.65)
ax0.tick_params(colors='#374151', labelsize=8)
ax0.spines['top'].set_visible(False)
ax0.spines['right'].set_visible(False)
ax0.spines['left'].set_color('#9CA3AF')
ax0.spines['bottom'].set_color('#9CA3AF')
ax0.grid(axis='x', color='#E5E7EB', linestyle='--', alpha=0.8)
for b in bars0:
    ax0.text(b.get_width() + 1.2, b.get_y() + b.get_height()/2, f"{int(b.get_width())}",
             va='center', color='#1E40AF', fontsize=8, fontweight='bold')

# VISUAL 1: Total Trips Across Bus Routes
# pos: (26.6, 423.3, 498.8, 261.1)
v1_box = pbi_to_norm(26.6, 423.3, 498.8, 261.1)
draw_card_box(v1_box, "Total Trips Across Bus Routes")
ax1 = fig.add_axes([v1_box[0] + 0.02, v1_box[1] + 0.02, v1_box[2] - 0.04, v1_box[3] - 0.06])
ax1.set_facecolor('#FFFFFF')
bars1 = ax1.bar(route_trips.index, route_trips.values, color='#0284C7', width=0.6)
ax1.tick_params(colors='#374151', labelsize=7.5)
ax1.tick_params(axis='x', rotation=45)
ax1.spines['top'].set_visible(False)
ax1.spines['right'].set_visible(False)
ax1.spines['left'].set_color('#9CA3AF')
ax1.spines['bottom'].set_color('#9CA3AF')
ax1.grid(axis='y', color='#E5E7EB', linestyle='--', alpha=0.8)
for b in bars1:
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 8, f"{int(b.get_height())}",
             ha='center', color='#1F2937', fontsize=7, fontweight='bold')

# VISUAL 3: Table: Optimized Route: Hospital de Cascais → Cascais Estação
# pos: (780, 134.4, 453.3, 261.1)
v3_box = pbi_to_norm(780, 134.4, 453.3, 261.1)
draw_card_box(v3_box, "Optimized Route: Hospital de Cascais → Cascais Estação")
ax3 = fig.add_axes([v3_box[0] + 0.015, v3_box[1] + 0.015, v3_box[2] - 0.03, v3_box[3] - 0.06])
ax3.axis('off')

table_rows = []
for _, r in df_sp.iterrows():
    sname = str(r['stop_name'])[:24]
    table_rows.append([int(r['sequence']), sname, f"{r['distance_from_source_km']:.3f} km"])

tbl = ax3.table(cellText=table_rows, colLabels=["Seq", "Stop Name", "Cumulative Distance"],
                loc='center', cellLoc='left')
tbl.auto_set_font_size(False)
tbl.set_fontsize(8)
tbl.scale(1.0, 1.15)
for (row, col), cell in tbl.get_celld().items():
    if row == 0:
        cell.set_facecolor('#1E3A8A')
        cell.set_text_props(color='#FFFFFF', weight='bold')
    else:
        cell.set_facecolor('#F9FAFB' if row % 2 == 1 else '#FFFFFF')
        cell.set_text_props(color='#1F2937')
    cell.set_edgecolor('#E5E7EB')

# VISUAL 2: Average Connection Distance by Route
# pos: (780, 423.3, 453.3, 261.1)
v2_box = pbi_to_norm(780, 423.3, 453.3, 261.1)
draw_card_box(v2_box, "Average Connection Distance by Route")
ax2 = fig.add_axes([v2_box[0] + 0.02, v2_box[1] + 0.02, v2_box[2] - 0.04, v2_box[3] - 0.06])
ax2.set_facecolor('#FFFFFF')
top_dist = route_dist.iloc[::-1]
bars2 = ax2.barh(top_dist.index, top_dist.values, color='#0D9488', height=0.6)
ax2.tick_params(colors='#374151', labelsize=8)
ax2.spines['top'].set_visible(False)
ax2.spines['right'].set_visible(False)
ax2.spines['left'].set_color('#9CA3AF')
ax2.spines['bottom'].set_color('#9CA3AF')
ax2.grid(axis='x', color='#E5E7EB', linestyle='--', alpha=0.8)
for b in bars2:
    ax2.text(b.get_width() + 0.02, b.get_y() + b.get_height()/2, f"{b.get_width():.2f} km",
             va='center', color='#0F766E', fontsize=7.5, fontweight='bold')

# 5 CENTER KPI CARDS:
# pos: x=552.2, w=211.1, h=83.3, y = [132.2, 244.4, 360, 471.1, 588.9]
cards_info = [
    (132.2, "5.43", "Optimized Route Distance (KM)", "#1E40AF"),
    (244.4, "1,083", "Total Bus Stops", "#059669"),
    (360.0, "162", "Total Routes", "#D97706"),
    (471.1, "0.32", "Average Distance (KM)", "#7C3AED"),
    (588.9, "7,677", "Total Connections", "#DC2626")
]

for y_val, metric, label, color in cards_info:
    c_box = pbi_to_norm(552.2, y_val, 211.1, 83.3)
    rect = patches.FancyBboxPatch((c_box[0], c_box[1]), c_box[2], c_box[3],
                                  boxstyle="round,pad=0.005,rounding_size=0.008",
                                  facecolor="#FFFFFF", edgecolor="#CBD5E1", linewidth=1.2,
                                  transform=fig.transFigure, figure=fig, zorder=2)
    fig.patches.append(rect)
    fig.text(c_box[0] + c_box[2]/2, c_box[1] + c_box[3]*0.6, metric,
             color=color, fontsize=19, fontweight='bold', ha='center', va='center', fontfamily='Arial')
    fig.text(c_box[0] + c_box[2]/2, c_box[1] + c_box[3]*0.24, label,
             color="#6B7280", fontsize=8, fontweight='bold', ha='center', va='center', fontfamily='Arial')

out_pbi = 'E:/Academics/Mongo/powerbi_dashboard.png'
plt.savefig(out_pbi, facecolor=fig.get_facecolor(), edgecolor='none', bbox_inches='tight')
plt.close()
print("Faithful Scala Dashboard layout generated successfully!")
