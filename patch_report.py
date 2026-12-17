# patch_report.py
import re

with open('e:/Academics/Mongo/edit_report_to_cli.py', 'r', encoding='utf-8') as f:
    code = f.read()

# 1. Front matter insertion: ABSTRACT, TABLE OF CONTENTS, LIST OF FIGURES, LIST OF TABLES
front_matter_insert = '''    add_h1("ABSTRACT")
    add_p(
        "Urban public bus networks are complex distributed graphs where vertices represent bus stops and directed edges represent scheduled vehicular "
        "traversals. Conventional tabular schedule inspection fails to expose critical structural properties such as interchange bottlenecks, degree centrality hubs, "
        "and distance-minimized transit paths. This capstone project designs and implements an interactive Command-Line Interface (CLI) distributed graph analytics "
        "framework utilizing Apache Spark Shell 3.5.9, Scala 2.13.8, and Apache Spark GraphX. Using real-world General Transit Feed Specification (GTFS) data from the municipality "
        "of Cascais, Portugal (Cascais Próxima, obtained via Mobility Database), the pipeline ingests 1,083 bus stops, 163 bus routes, 6,049 trips, and 185,426 stop times."
    )
    add_p(
        "The entire pipeline is executed natively inside Spark Shell using CLI commands and :paste mode, bypassing traditional script files. Windowed lag transformations "
        "extract consecutive stop pairs per trip, and vector Haversine calculations compute geographical distance weights (mean segment spacing: 0.32 km). The resulting "
        "directed property graph comprises 1,083 vertices and 7,677 directed edges. Degree centrality analysis isolates the top interchange hubs, identifying Hospital de Cascais "
        "(112 connections, Vertex ID: 4) and Cascais - Terminal (79 connections, Vertex ID: 74) as the most connected transit points. A custom vertex program implementing the "
        "Pregel Single-Source Shortest Path (SSSP) algorithm computes the optimal distance-minimized route between Hospital de Cascais and Cascais Estação - Largo (Vertex ID: 6), "
        "yielding an optimal 9-stop corridor spanning 5.430 km. Analytical findings are synthesized into an interactive Power BI dashboard featuring KPI cards, centrality distributions, "
        "and a Python-rendered geospatial network map. The report provides clear academic distinctions separating topological connectivity from physical passenger congestion, and "
        "geographic distance minimization from scheduled journey time."
    )

    doc.add_page_break()

    add_h1("TABLE OF CONTENTS")
    toc_items = [
        ("DECLARATION", "ii"),
        ("CERTIFICATE", "iii"),
        ("ACKNOWLEDGEMENT", "iv"),
        ("ABSTRACT", "v"),
        ("LIST OF FIGURES", "vii"),
        ("LIST OF TABLES", "viii"),
        ("1. Introduction", "1"),
        ("    1.1 Background", "1"),
        ("    1.2 Motivation", "1"),
        ("    1.3 Scope of the Project", "2"),
        ("    1.4 Organisation of the Report", "2"),
        ("2. Problem Statement and Objectives", "3"),
        ("    2.1 Problem Statement", "3"),
        ("    2.2 Assigned Tasks (The 14 Completed Project Tasks)", "3"),
        ("    2.3 Objectives", "5"),
        ("3. Dataset Description", "6"),
        ("    3.1 Source of the Data", "6"),
        ("    3.2 Files Used & Dataset Size", "6"),
        ("    3.3 Relational Schema and Route Reconciliation (163 vs 162 Routes)", "7"),
        ("4. Technologies and Tools", "8"),
        ("    4.1 Software Environment", "8"),
        ("    4.2 CLI :paste Mode Architecture in Spark Shell", "8"),
        ("5. System Architecture and Methodology", "10"),
        ("    5.1 Overall Architecture", "10"),
        ("    5.2 CLI Project Structure", "11"),
        ("6. Data Preparation Using Spark Shell CLI", "12"),
        ("    6.1 Purpose & Workflow", "12"),
        ("    6.2 Step-by-Step Operations", "12"),
        ("    6.3 Output Datasets (output_cli/)", "14"),
        ("7. Graph Construction in Spark Shell", "15"),
        ("    7.1 Loading Prepared Datasets (vertexDF2, edgeDF2)", "15"),
        ("    7.2 Creating the Graph (graph2 = Graph(vertices2, edges2))", "15"),
        ("8. Degree Centrality Analysis", "17"),
        ("    8.1 Objective and CLI Implementation", "17"),
        ("    8.2 Top 10 Most Connected Bus Stops", "17"),
        ("9. Weighted Shortest-Path Analysis", "19"),
        ("    9.1 Objective & CLI :paste Implementation", "19"),
        ("    9.2 Result: 5.430 km Path Across 9 Stops", "20"),
        ("10. Power BI Dashboard and Visualization", "22"),
        ("    10.1 Purpose and Data Import", "22"),
        ("    10.2 Dashboard Layout & KPIs", "22"),
        ("11. Results and Discussion", "24"),
        ("    11.1 Verification of the 14 Completed Tasks", "24"),
        ("    11.2 Final Implementation Results", "25"),
        ("12. Limitations", "26"),
        ("13. Conclusion and Future Scope", "27"),
        ("    13.1 Conclusion", "27"),
        ("    13.2 Future Scope", "27"),
        ("References", "28"),
        ("Appendix A: CLI Implementation Screenshots", "29")
    ]
    for title, page in toc_items:
        p_toc = doc.add_paragraph()
        p_toc.paragraph_format.line_spacing = 1.15
        p_toc.paragraph_format.space_after = Pt(3)
        r_t = p_toc.add_run(title)
        r_t.font.name = "Times New Roman"
        r_t.font.size = Pt(11)
        r_dots = p_toc.add_run(" " + "." * max(5, 75 - len(title) * 2) + " ")
        r_dots.font.name = "Times New Roman"
        r_dots.font.size = Pt(10)
        r_dots.font.color.rgb = RGBColor(128, 128, 128)
        r_p = p_toc.add_run(page)
        r_p.font.name = "Times New Roman"
        r_p.font.size = Pt(11)
        r_p.font.bold = True

    doc.add_page_break()

    add_h1("LIST OF FIGURES")
    lof_items = [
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
        ("Figure A.15: Final Power BI Executive Analytics & Geospatial Dashboard", "43")
    ]
    for title, page in lof_items:
        p_lof = doc.add_paragraph()
        p_lof.paragraph_format.line_spacing = 1.15
        p_lof.paragraph_format.space_after = Pt(3)
        r_t = p_lof.add_run(title)
        r_t.font.name = "Times New Roman"
        r_t.font.size = Pt(11)
        r_dots = p_lof.add_run(" " + "." * max(5, 75 - len(title) * 2) + " ")
        r_dots.font.name = "Times New Roman"
        r_dots.font.size = Pt(10)
        r_dots.font.color.rgb = RGBColor(128, 128, 128)
        r_p = p_lof.add_run(page)
        r_p.font.name = "Times New Roman"
        r_p.font.size = Pt(11)
        r_p.font.bold = True

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(12)

    add_h1("LIST OF TABLES")
    lot_items = [
        ("Table 2.1: Assigned Tasks and Implementation Status (The 14 Completed Tasks)", "4"),
        ("Table 3.1: Cascais GTFS Relational Text Files Used in the Project", "6"),
        ("Table 3.2: Record Counts Observed in Cascais GTFS Dataset", "7"),
        ("Table 4.1: Software Development and Execution Environment Specifications", "8"),
        ("Table 5.1: Project Directory Organization and CLI File Artifacts", "11"),
        ("Table 6.1: Fields of the Vertices Dataset (output_cli/vertices)", "14"),
        ("Table 6.2: Fields of the Edges Dataset (output_cli/edges)", "14"),
        ("Table 7.1: GraphX Property Graph Core Topological Statistics", "16"),
        ("Table 8.1: Top 10 Most Connected Bus Stops in Cascais Network", "18"),
        ("Table 9.1: Sequential Node Itinerary for Distance-Optimized Bus Route", "21"),
        ("Table 10.1: Summary of High-Level Key Performance Indicators on Power BI Dashboard", "23"),
        ("Table 11.1: Complete Verification Matrix of the 14 Completed Project Tasks", "25")
    ]
    for title, page in lot_items:
        p_lot = doc.add_paragraph()
        p_lot.paragraph_format.line_spacing = 1.15
        p_lot.paragraph_format.space_after = Pt(3)
        r_t = p_lot.add_run(title)
        r_t.font.name = "Times New Roman"
        r_t.font.size = Pt(11)
        r_dots = p_lot.add_run(" " + "." * max(5, 75 - len(title) * 2) + " ")
        r_dots.font.name = "Times New Roman"
        r_dots.font.size = Pt(10)
        r_dots.font.color.rgb = RGBColor(128, 128, 128)
        r_p = p_lot.add_run(page)
        r_p.font.name = "Times New Roman"
        r_p.font.size = Pt(11)
        r_p.font.bold = True

    doc.add_page_break()

'''

ack_end = 'during the semester."\n    )\n\n    doc.add_page_break()'
if ack_end in code:
    code = code.replace(ack_end, ack_end + '\n\n' + front_matter_insert)
    print("Front matter inserted successfully!")
else:
    print("Warning: ack_end not found exactly!")

# 2. Complete Appendix A with all 15 figures
appendix_block_old_start = '    appendix_screenshots = ['
appendix_block_old_end = '    # Append Power BI Dashboard Figure'

idx_start = code.find(appendix_block_old_start)
idx_end = code.find(appendix_block_old_end)

if idx_start != -1 and idx_end != -1:
    new_appendix = '''    appendix_screenshots = [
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
        )
    ]

'''
    code = code[:idx_start] + new_appendix + code[idx_end:]
    print("Appendix A figures updated successfully!")
else:
    print("Warning: appendix_screenshots block not found!")

# Update Figure A.11 to Figure A.15 for the dashboard
code = code.replace('add_h2("Figure A.11: Executive Power BI Analytics & Geospatial Dashboard")', 'add_h2("Figure A.15: Executive Power BI Analytics & Geospatial Dashboard")')
code = code.replace('r_cap = p_cap.add_run("Figure A.11: Final Power BI Executive Analytics & Geospatial Dashboard")', 'r_cap = p_cap.add_run("Figure A.15: Final Power BI Executive Analytics & Geospatial Dashboard")')

with open('e:/Academics/Mongo/edit_report_to_cli.py', 'w', encoding='utf-8') as f:
    f.write(code)

print("Saved updated edit_report_to_cli.py successfully!")
