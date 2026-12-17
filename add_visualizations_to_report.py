# add_visualizations_to_report.py
import re

with open('e:/Academics/Mongo/edit_report_to_cli.py', 'r', encoding='utf-8') as f:
    code = f.read()

# 1. Update Chapter 10 with Section 10.3 and 10.4
ch10_replacement = '''    # Table 10.1
    t101 = doc.add_table(rows=6, cols=3)
    set_table_styling(t101)
    headers = ["Dashboard KPI Metric", "Dashboard Value", "Operational Significance"]
    for j, h in enumerate(headers):
        t101.cell(0, j).paragraphs[0].text = h
    kpi_data = [
        ("Optimized Route Distance", "5.43 KM", "Minimum geographic traversal between Hospital and Station."),
        ("Total Bus Stops", "1,083", "Total active physical vertices across Cascais municipality."),
        ("Total Active Routes", "162", "Active bus transit lines possessing connected graph segments."),
        ("Average Distance (KM)", "0.32 KM", "Mean inter-stop spacing reflecting pedestrian catchment density."),
        ("Total Connections", "7,677", "Total directed road-segment traversals modeled in GraphX.")
    ]
    for i, row in enumerate(kpi_data):
        for j, val in enumerate(row):
            t101.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 10.1: Power BI Executive Dashboard Key Performance Indicators (KPIs)")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_h2("10.3 Power BI Charts and Visual Components")
    add_p(
        "In addition to the high-level KPI cards, the Power BI dashboard consolidates four interactive analytical charts: "
        "1. Top 10 Most Connected Bus Stops: Horizontal bar chart visualizing the degree centrality ranking established in GraphX, highlighting Hospital de Cascais (112) and Terminal (79). "
        "2. Optimized Route Sequence: Interactive tabular matrix detailing the 9-stop shortest path, showing cumulative distances and leg-by-leg spacing. "
        "3. Total Trips by Bus Route: Vertical column chart ranking bus lines by scheduled operational volume across the transit network. "
        "4. Average Distance by Bus Route: Horizontal bar chart comparing mean inter-stop distances, identifying urban dense corridors versus longer suburban express links."
    )
    add_p(
        "Geospatial visualization was initially attempted using the native Power BI Azure Maps visual; however, corporate tenant administrative policies restricted external map key authentication. "
        "To resolve this restriction, an integrated Python visual script (utilizing matplotlib and geopandas coordinate projections) was embedded directly onto the report canvas, plotting the complete transit vertex cloud and tracing the 5.430 km SSSP corridor."
    )

    add_h2("10.4 In-Shell Terminal Visualizations (CLI Graph Visualization Suite)")
    add_p(
        "To provide instantaneous visual verification without relying on external business intelligence software, an interactive visualization suite was executed directly in Apache Spark Shell using Scala :paste mode. "
        "This terminal suite collects graph topology directly to the driver memory and renders four native CLI visual outputs: "
        "1. Terminal ASCII Degree Centrality Bar Chart: Generates horizontal hash-mark ('#') bar graphs ranking the top 10 degree centrality hubs. "
        "2. Trip Congestion Volume Chart: Groups edges by source vertex to compute total outgoing scheduled trips, comparing connectivity against trip density. "
        "3. Hub Interconnection Tree Diagrams: Renders ASCII branch trees for the top 3 hubs (Hospital de Cascais, Cascais Terminal, and Rua Eng. António Castelo Branco), displaying outgoing route codes, target names, and physical road distances. "
        "4. Sequential Route Flow Diagram: Renders a vertical ASCII flow diagram linking each consecutive vertex in the SSSP solution with route IDs and cumulative distances. "
        "5. 2D Geospatial Network Projection: Computes Mercator-scaled geographic bounds (latitude and longitude) and projects a 110-column ASCII terminal grid where dots ('.') represent standard stops, 'H' represents top-10 centrality hubs, 'S' and 'E' mark the route terminals, and asterisks ('*') trace the physical corridor traversal through the municipality."
    )
'''

# Replace Table 10.1 area in Chapter 10
target_t101 = '''    # Table 10.1
    t101 = doc.add_table(rows=6, cols=3)
    set_table_styling(t101)
    headers = ["Dashboard KPI Metric", "Dashboard Value", "Operational Significance"]
    for j, h in enumerate(headers):
        t101.cell(0, j).paragraphs[0].text = h
    kpi_data = [
        ("Optimized Route Distance", "5.43 KM", "Minimum geographic traversal between Hospital and Station."),
        ("Total Bus Stops", "1,083", "Total active physical vertices across Cascais municipality."),
        ("Total Active Routes", "162", "Active bus transit lines possessing connected graph segments."),
        ("Average Distance (KM)", "0.32 KM", "Mean inter-stop spacing reflecting pedestrian catchment density."),
        ("Total Connections", "7,677", "Total directed road-segment traversals modeled in GraphX.")
    ]
    for i, row in enumerate(kpi_data):
        for j, val in enumerate(row):
            t101.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 10.1: Power BI Executive Dashboard Key Performance Indicators (KPIs)")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True'''

if target_t101 in code:
    code = code.replace(target_t101, ch10_replacement)
    print("Chapter 10 successfully updated with Section 10.3 and 10.4!")
else:
    print("Warning: target_t101 not found!")

# 2. Update appendix_screenshots list with all 20 figures
old_appendix_pattern = re.search(r'appendix_screenshots = \[.*?\]\n', code, re.DOTALL)
if old_appendix_pattern:
    new_appendix_screenshots = '''appendix_screenshots = [
        (
            os.path.join(user_uploaded_dir, "media_1794948838819_76e2f641.png"),
            "Figure A.1: Windows Environment Verification (Java, Python, Spark, Scala, and GraphX JAR)",
            "Terminal verification validating Java 1.8.0_481 (64-bit), Python 3.12.4, Apache Spark shell 3.5.9 (Scala 2.13.8), and PySpark 3.5.9, confirming spark-graphx_2.13-3.5.9.jar in the driver and executor classpath."
        ),
        (
            os.path.join(user_uploaded_dir, "media_1794948838780_b0e0853a.png"),
            "Figure A.2: GTFS Data Ingestion and Schema Inspection (Stops and Routes)",
            "Spark CLI execution loading stops.txt (1,083 records) and routes.txt (163 records), inspecting relational schemas, stop identifiers, and geographical coordinates."
        ),
        (
            os.path.join(user_uploaded_dir, "media_1794948838733_0c71292c.png"),
            "Figure A.3: GTFS Data Ingestion and Schema Inspection (Trips and Stop Times)",
            "Spark CLI output inspecting trips.txt (6,049 records) and stop_times.txt (185,426 records), verifying foreign key linkages (trip_id, stop_id) for edge generation."
        ),
        (
            os.path.join(img_dir_png, "media_1795197277773_48d05f53.png"),
            "Figure A.4: Spark Shell CLI Data Ingestion & Cleaning Execution",
            "Spark Shell CLI log executing 'LOADING GTFS DATA' (1,083 stops, 6,049 trips, 185,426 stop times), displaying top 5 rows, and 'CLEANING STOP DATA' isolating 1,083 valid vertices with Spark WindowExec."
        ),
        (
            os.path.join(img_dir_png, "media_1795197276589_45a5bb95.png"),
            "Figure A.5: CLI Pipeline Execution: Saving Prepared Data & Initial Graph Construction",
            "Spark Shell execution confirming 'SAVING GRAPH DATA' to output_cli/vertices and output_cli/edges, followed by 'CREATING GRAPHX DATA' and 'CONSTRUCTING GRAPH' validating 1,083 vertices and 7,677 directed edges."
        ),
        (
            os.path.join(img_dir_png, "media_1795197180793_3d5f1d70.png"),
            "Figure A.6: Loading Output CLI Datasets in Spark Shell (vertexDF2 and edgeDF2)",
            "Spark Shell CLI execution reading output_cli/vertices and output_cli/edges back into DataFrames, validating row counts (1,083 vertices, 7,677 edges) and edge attributes (src_id, dst_id, route_id, weight_km, trip_count)."
        ),
        (
            os.path.join(img_dir_png, "media_1795197180749_5adfe261.png"),
            "Figure A.7: CLI GraphX Property Graph Instantiation (vertices2, edges2, and graph2)",
            "Spark Shell :paste mode defining strongly-typed vertices2 RDD and edges2 RDD, instantiating graph2 = Graph(vertices2, edges2), confirming 1,083 vertices and 7,677 directed edges."
        ),
        (
            os.path.join(img_dir_png, "media_1795197277833_57c4cc83.png"),
            "Figure A.8: GraphX Structural Analysis & Sampling Execution",
            "Spark Shell output executing :load graphx/graphx_analysis.scala, displaying Vertex and Edge schemas, sampling vertices (e.g., Chafariz de Caparide), sampling edges, and initializing degree RDDs."
        ),
        (
            os.path.join(img_dir_png, "media_1795197277774_e1c78cbd.png"),
            "Figure A.9: CLI Degree Centrality Execution & Top 10 Hubs Ranking",
            "Spark Shell terminal log executing :load graphx/degree_analysis.scala, computing in-degree and out-degree metrics, joining with vertex metadata, and ranking the Top 10 Most Connected Bus Stops led by Hospital de Cascais (112) and Terminal (79)."
        ),
        (
            os.path.join(img_dir_png, "media_1795197180716_05a4a204.png"),
            "Figure A.10: Interactive :paste Mode Degree Centrality Computation",
            "Direct interactive Spark Shell :paste mode execution computing inDegrees2, outDegrees2, and totalDegrees2, joining with vertex names and displaying degree centrality rankings."
        ),
        (
            os.path.join(img_dir_png, "media_1795197276602_5eaabb9f.png"),
            "Figure A.11: Pregel Shortest Path Utility Definition (object ShortestPathUtils)",
            "Spark Shell :paste mode compiling object ShortestPathUtils extends Serializable, specifying vertexProgram, sendMessage with Haversine distance relaxation, and mergeMessages min-distance tie-breaking."
        ),
        (
            os.path.join(img_dir_png, "media_1795197277738_2621e8ee.png"),
            "Figure A.12: Interactive Pregel SSSP Execution Setup (sourceId2=4L, targetId2=6L)",
            "Spark Shell :paste mode setting query parameters for Source Vertex 4L (Hospital de Cascais) and Target Vertex 6L (Cascais Estação - Largo), mapping initial vertex distances, and launching initialGraph2.pregel(...)."
        ),
        (
            os.path.join(img_dir_png, "media_1795197277734_c968a4e6.png"),
            "Figure A.13: SSSP Console Result Interpretation & ID Path Trace",
            "Terminal execution output confirming 'Shortest distance: 5.4298540692756925 km', 'Number of stops: 9', and 'Path IDs: 4 -> 41 -> 228 -> 229 -> 74 -> 75 -> 122 -> 123 -> 6'."
        ),
        (
            os.path.join(img_dir_png, "media_1795197277639_682f299a.png"),
            "Figure A.14: Complete SSSP Sequence & Named Route Reconstruction",
            "Spark Shell execution of :load graphx/shortest_path.scala, reconstructing the human-readable 9-stop itinerary from Hospital de Cascais to Cascais Estação - Largo with total distance of 5.430 km."
        ),
        (
            os.path.join(img_dir_png, "media_1795199209887_f4ee2bb5.png"),
            "Figure A.15: CLI In-Shell Visualization Suite: Compilation & Data Collection",
            "Spark Shell :paste mode compiling the in-shell visualizer script: collecting vertices, edges, degree maps, and SSSP path to driver, setting up ASCII bar chart generators and trip congestion counters."
        ),
        (
            os.path.join(img_dir_png, "media_1795199209840_bfd18aeb.png"),
            "Figure A.16: CLI 2D Geospatial Network Projection & ASCII Mapping Routine",
            "Spark Shell :paste mode compiling the 2D coordinate transformation algorithm: Mercator aspect ratio scaling, bounding box calculation, and grid array plotting for all 1,083 transit stops and corridor nodes."
        ),
        (
            os.path.join(img_dir_png, "media_1795199210199_8b05556e.png"),
            "Figure A.17: CLI Text Bar Charts: Degree Centrality & Busiest Stops by Trips",
            "Terminal output executing Sections 1 and 2 of the visual suite: horizontal ASCII bar charts ranking the top 10 degree hubs alongside the top 10 busiest stops by scheduled outgoing trips (Hospital: 1,161 trips, Alcabideche: 1,106 trips)."
        ),
        (
            os.path.join(img_dir_png, "media_1795199209806_c602ecdb.png"),
            "Figure A.18: CLI Hub Interconnection Trees & Optimized Route Flow Diagram (Part 1)",
            "Terminal execution output displaying branch trees for top 3 hubs with outgoing route codes, distances, and targets, followed by Part 1 of the sequential route diagram (Stops 4 -> 41 -> 228 -> 229 -> 74)."
        ),
        (
            os.path.join(img_dir_png, "media_1795199209784_dd12a4a4.png"),
            "Figure A.19: CLI Optimized Route Flow Diagram (Part 2) & Full 2D Terminal Network Map",
            "Terminal output showing Part 2 of route diagram (Stops 74 -> 75 -> 122 -> 123 -> 6) and the complete 2D ASCII geospatial network map of Cascais, plotting all stops ('.'), hubs ('H'), route corridor ('*'), start ('S'), and end ('E')."
        )
    ]
'''
    code = code[:old_appendix_pattern.start()] + new_appendix_screenshots + code[old_appendix_pattern.end():]
    print("Appendix screenshots updated to include all 19 CLI figures!")
else:
    print("Warning: old_appendix_pattern not found!")

# 3. Update Figure A.15 in Power BI dashboard appendix to Figure A.20
code = code.replace('add_h2("Figure A.15: Executive Power BI Analytics & Geospatial Dashboard")', 'add_h2("Figure A.20: Executive Power BI Analytics & Geospatial Dashboard")')
code = code.replace('r_cap = p_cap.add_run("Figure A.15: Final Power BI Executive Analytics & Geospatial Dashboard")', 'r_cap = p_cap.add_run("Figure A.20: Final Power BI Executive Analytics & Geospatial Dashboard")')

# 4. Update LIST OF FIGURES in front matter
old_lof_pattern = re.search(r'lof_items = \[.*?\]\n', code, re.DOTALL)
if old_lof_pattern:
    new_lof_items = '''lof_items = [
        ("Figure 10.1: Completed Power BI Executive Dashboard Layout (Scala Dashboard.pbix)", "23"),
        ("Figure A.1: Windows Environment Verification (Java, Python, Spark, Scala, and GraphX JAR)", "29"),
        ("Figure A.2: GTFS Data Ingestion and Schema Inspection (Stops and Routes)", "30"),
        ("Figure A.3: GTFS Data Ingestion and Schema Inspection (Trips and Stop Times)", "31"),
        ("Figure A.4: Spark Shell CLI Data Ingestion & Cleaning Execution", "32"),
        ("Figure A.5: CLI Pipeline Execution: Saving Prepared Data & Initial Graph Construction", "33"),
        ("Figure A.6: Loading Output CLI Datasets in Spark Shell (vertexDF2 and edgeDF2)", "34"),
        ("Figure A.7: CLI GraphX Property Graph Instantiation (vertices2, edges2, and graph2)", "35"),
        ("Figure A.8: GraphX Structural Analysis & Sampling Execution", "36"),
        ("Figure A.9: CLI Degree Centrality Execution & Top 10 Hubs Ranking", "37"),
        ("Figure A.10: Interactive :paste Mode Degree Centrality Computation", "38"),
        ("Figure A.11: Pregel Shortest Path Utility Definition (object ShortestPathUtils)", "39"),
        ("Figure A.12: Interactive Pregel SSSP Execution Setup (sourceId2=4L, targetId2=6L)", "40"),
        ("Figure A.13: SSSP Console Result Interpretation & ID Path Trace", "41"),
        ("Figure A.14: Complete SSSP Sequence & Named Route Reconstruction", "42"),
        ("Figure A.15: CLI In-Shell Visualization Suite: Compilation & Data Collection", "43"),
        ("Figure A.16: CLI 2D Geospatial Network Projection & ASCII Mapping Routine", "44"),
        ("Figure A.17: CLI Text Bar Charts: Degree Centrality & Busiest Stops by Trips", "45"),
        ("Figure A.18: CLI Hub Interconnection Trees & Optimized Route Flow Diagram (Part 1)", "46"),
        ("Figure A.19: CLI Optimized Route Flow Diagram (Part 2) & 2D Terminal Network Map", "47"),
        ("Figure A.20: Final Power BI Executive Analytics & Geospatial Dashboard", "48")
    ]
'''
    code = code[:old_lof_pattern.start()] + new_lof_items + code[old_lof_pattern.end():]
    print("List of Figures updated with all 20 figures!")
else:
    print("Warning: old_lof_pattern not found!")

# 5. Update Table of Contents in front matter
old_toc_ch10 = '        ("10. Power BI Dashboard and Visualization", "22"),\n        ("    10.1 Purpose and Data Import", "22"),\n        ("    10.2 Dashboard Layout & KPIs", "22"),'
new_toc_ch10 = '''        ("10. Power BI Dashboard and Visualization", "22"),
        ("    10.1 Purpose and Data Import", "22"),
        ("    10.2 Dashboard Layout & KPIs", "22"),
        ("    10.3 Power BI Charts and Visual Components", "23"),
        ("    10.4 In-Shell Terminal Visualizations (CLI Graph Suite)", "23"),'''

if old_toc_ch10 in code:
    code = code.replace(old_toc_ch10, new_toc_ch10)
    print("Table of Contents updated with 10.3 and 10.4!")
else:
    print("Warning: old_toc_ch10 not found!")

with open('e:/Academics/Mongo/edit_report_to_cli.py', 'w', encoding='utf-8') as f:
    f.write(code)

print("Saved updated edit_report_to_cli.py successfully!")
