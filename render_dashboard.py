import glob
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import numpy as np

# Load datasets
sp_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/shortest_path/*.csv')[0]
deg_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/degree_results/*.csv')[0]
edges_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/edges/*.csv')[0]
stops_file = glob.glob('E:/Academics/BusRouteOptimization/output/powerbi/stops/*.csv')[0]

df_sp = pd.read_csv(sp_file)
df_deg = pd.read_csv(deg_file).sort_values(by='total_connections', ascending=False)
df_edges = pd.read_csv(edges_file)
df_stops = pd.read_csv(stops_file)

# Aggregate routes
route_trips = df_edges.groupby('route_id')['trip_count'].sum().sort_values(ascending=False).head(15)
route_dist = df_edges.groupby('route_id')['distance_km'].mean().sort_values(ascending=False).head(10)

# Set up canvas styling for modern Power BI theme
plt.style.use('default')
fig = plt.figure(figsize=(18, 10.5), facecolor='#111827', dpi=200)

# Create grid
gs = fig.add_gridspec(3, 4, height_ratios=[0.8, 2.2, 2.2], hspace=0.35, wspace=0.25,
                      left=0.04, right=0.96, top=0.92, bottom=0.06)

# Title Bar
fig.text(0.04, 0.955, "POWER BI EXECUTIVE DASHBOARD | BUS ROUTE OPTIMIZATION & NETWORK ANALYTICS",
         color="#FFFFFF", fontsize=16, fontweight='bold', fontfamily='sans-serif')
fig.text(0.04, 0.935, "Municipality of Cascais, Portugal | GTFS Public Transit Feed | Apache Spark GraphX Engine",
         color="#9CA3AF", fontsize=10, fontfamily='sans-serif')

# KPI Cards
kpis = [
    ("5.43 KM", "OPTIMIZED ROUTE DISTANCE", "#3B82F6"),
    ("1,083", "TOTAL BUS STOPS", "#10B981"),
    ("162", "TOTAL ACTIVE ROUTES", "#F59E0B"),
    ("0.32 KM", "AVERAGE STOP DISTANCE", "#8B5CF6"),
    ("7,677", "TOTAL GRAPH CONNECTIONS", "#EC4899")
]

for idx, (val, label, col) in enumerate(kpis):
    # 5 KPI cards spread across top row
    x_start = 0.04 + idx * (0.92 / 5.0)
    w = (0.92 / 5.0) - 0.015
    rect = patches.FancyBboxPatch((x_start, 0.82), w, 0.09,
                                  boxstyle="round,pad=0.008,rounding_size=0.015",
                                  facecolor="#1F2937", edgecolor="#374151", linewidth=1.2,
                                  transform=fig.transFigure, figure=fig)
    fig.patches.append(rect)
    fig.text(x_start + w/2, 0.865, val, color=col, fontsize=17, fontweight='bold',
             ha='center', va='center', fontfamily='sans-serif')
    fig.text(x_start + w/2, 0.835, label, color="#9CA3AF", fontsize=7.5, fontweight='bold',
             ha='center', va='center', fontfamily='sans-serif')

# Visual 1: Top 10 Connected Stops (Horizontal Bar)
ax1 = fig.add_subplot(gs[1, 0:2])
ax1.set_facecolor('#1F2937')
top10 = df_deg.head(10).iloc[::-1]
names = [n.replace('', 'o') for n in top10['stop_name']]
bars = ax1.barh(names, top10['total_connections'], color='#3B82F6', edgecolor='#60A5FA', height=0.65)
ax1.set_title("TOP 10 MOST CONNECTED BUS STOPS (DEGREE CENTRALITY)", color='#F3F4F6', fontsize=11, fontweight='bold', pad=10)
ax1.tick_params(colors='#D1D5DB', labelsize=8.5)
ax1.spines['top'].set_visible(False)
ax1.spines['right'].set_visible(False)
ax1.spines['left'].set_color('#4B5563')
ax1.spines['bottom'].set_color('#4B5563')
ax1.grid(axis='x', color='#374151', linestyle='--', alpha=0.7)
for bar in bars:
    ax1.text(bar.get_width() + 1.5, bar.get_y() + bar.get_height()/2, f"{int(bar.get_width())}",
             va='center', color='#FFFFFF', fontsize=8.5, fontweight='bold')

# Visual 2: Geographic Network & Optimized Route Map (Python Visual in Power BI)
ax2 = fig.add_subplot(gs[1, 2:4])
ax2.set_facecolor('#1F2937')
ax2.scatter(df_stops['longitude'], df_stops['latitude'], s=4, color='#4B5563', alpha=0.4, label='All Bus Stops (|V|=1,083)')
# Sample edges for network web
sample_edges = df_edges.sample(1500, random_state=42)
stops_map = df_stops.set_index('vertex_id')[['longitude', 'latitude']].to_dict('index')
for _, r in sample_edges.iterrows():
    if r['source_id'] in stops_map and r['destination_id'] in stops_map:
        p1 = stops_map[r['source_id']]
        p2 = stops_map[r['destination_id']]
        ax2.plot([p1['longitude'], p2['longitude']], [p1['latitude'], p2['latitude']], color='#374151', lw=0.4, alpha=0.3)

# Highlight Shortest Path
ax2.plot(df_sp['longitude'], df_sp['latitude'], color='#EF4444', lw=2.5, marker='o', markersize=6,
         markerfacecolor='#FDE047', markeredgecolor='#EF4444', label='Optimized SSSP Path (5.430 km, 9 Stops)', zorder=5)

# Annotate Source and Target
ax2.annotate('Hospital de Cascais (Start)', xy=(df_sp.iloc[0]['longitude'], df_sp.iloc[0]['latitude']),
             xytext=(df_sp.iloc[0]['longitude']-0.025, df_sp.iloc[0]['latitude']+0.015),
             arrowprops=dict(arrowstyle="->", color='#FDE047', lw=1.2), color='#FDE047', fontsize=8, fontweight='bold')
ax2.annotate('Cascais Estação (Dest)', xy=(df_sp.iloc[-1]['longitude'], df_sp.iloc[-1]['latitude']),
             xytext=(df_sp.iloc[-1]['longitude']+0.01, df_sp.iloc[-1]['latitude']-0.015),
             arrowprops=dict(arrowstyle="->", color='#60A5FA', lw=1.2), color='#60A5FA', fontsize=8, fontweight='bold')

ax2.set_title("GEOSPATIAL NETWORK MAP & OPTIMIZED SSSP CORRIDOR", color='#F3F4F6', fontsize=11, fontweight='bold', pad=10)
ax2.tick_params(colors='#D1D5DB', labelsize=8)
ax2.spines['top'].set_visible(False)
ax2.spines['right'].set_visible(False)
ax2.spines['left'].set_color('#4B5563')
ax2.spines['bottom'].set_color('#4B5563')
ax2.legend(loc='lower left', facecolor='#111827', edgecolor='#374151', labelcolor='#D1D5DB', fontsize=8)
ax2.set_xlabel("Longitude (°E)", color='#9CA3AF', fontsize=8)
ax2.set_ylabel("Latitude (°N)", color='#9CA3AF', fontsize=8)

# Visual 3: Total Trips by Route (Column chart)
ax3 = fig.add_subplot(gs[2, 0:2])
ax3.set_facecolor('#1F2937')
bars3 = ax3.bar(route_trips.index, route_trips.values, color='#10B981', edgecolor='#34D399', width=0.6)
ax3.set_title("TOTAL SCHEDULED TRIPS BY BUS ROUTE (TOP 15)", color='#F3F4F6', fontsize=11, fontweight='bold', pad=10)
ax3.tick_params(colors='#D1D5DB', labelsize=8)
ax3.tick_params(axis='x', rotation=45)
ax3.spines['top'].set_visible(False)
ax3.spines['right'].set_visible(False)
ax3.spines['left'].set_color('#4B5563')
ax3.spines['bottom'].set_color('#4B5563')
ax3.grid(axis='y', color='#374151', linestyle='--', alpha=0.7)
for bar in bars3:
    ax3.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 8, f"{int(bar.get_height())}",
             ha='center', color='#FFFFFF', fontsize=7.5, fontweight='bold')

# Visual 4: Optimized Route Sequence Table & Average Distance (Split)
ax4 = fig.add_subplot(gs[2, 2:4])
ax4.set_facecolor('#1F2937')
ax4.axis('off')
ax4.set_title("OPTIMIZED ROUTE STOP SEQUENCE (HOSPITAL DE CASCAIS → CASCAIS ESTAÇÃO)", color='#F3F4F6', fontsize=11, fontweight='bold', pad=10)

# Render table inside ax4
table_data = []
for _, r in df_sp.iterrows():
    sname = str(r['stop_name']).replace('', 'a')
    table_data.append([int(r['sequence']), sname[:26], f"{r['distance_from_source_km']:.3f} km"])

col_labels = ["Seq", "Bus Stop Name", "Cumulative Dist"]
table = ax4.table(cellText=table_data, colLabels=col_labels, loc='center', cellLoc='left')
table.auto_set_font_size(False)
table.set_fontsize(8.5)
table.scale(1.0, 1.25)

# Style table cells
for (row, col), cell in table.get_celld().items():
    if row == 0:
        cell.set_facecolor('#374151')
        cell.set_text_props(color='#FFFFFF', weight='bold')
    else:
        bg = '#1F2937' if row % 2 == 1 else '#111827'
        cell.set_facecolor(bg)
        cell.set_text_props(color='#E5E7EB')
    cell.set_edgecolor('#4B5563')

out_img = 'E:/Academics/Mongo/powerbi_dashboard.png'
plt.savefig(out_img, facecolor=fig.get_facecolor(), edgecolor='none', bbox_inches='tight')
plt.close()
print(f"Power BI dashboard visualization rendered and saved to {out_img}!")
