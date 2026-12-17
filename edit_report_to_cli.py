import os
import glob
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def generate_cli_thesis_report():
    doc = docx.Document()

    # 1-inch margins
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Base typography
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Times New Roman'
    normal_style.font.size = Pt(12)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(6)
    normal_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(13.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_h3(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_p(text, bold_prefix=None, space_after=6, italic_prefix=None):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(space_after)
        if bold_prefix:
            run_b = p.add_run(bold_prefix)
            run_b.font.name = 'Times New Roman'
            run_b.font.size = Pt(12)
            run_b.font.bold = True
        if italic_prefix:
            run_i = p.add_run(italic_prefix)
            run_i.font.name = 'Times New Roman'
            run_i.font.size = Pt(12)
            run_i.font.italic = True
        run_t = p.add_run(text)
        run_t.font.name = 'Times New Roman'
        run_t.font.size = Pt(12)
        return p

    def add_callout(text, title="IMPORTANT CLARIFICATION"):
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F6F9"/>')
        cell._tc.get_or_add_tcPr().append(shd)
        tcMar = OxmlElement('w:tcMar')
        for m, val in [('top', 120), ('bottom', 120), ('left', 180), ('right', 180)]:
            node = OxmlElement(f'w:{m}')
            node.set(qn('w:w'), str(val))
            node.set(qn('w:type'), 'dxa')
            tcMar.append(node)
        cell._tc.get_or_add_tcPr().append(tcMar)
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="003366"/>'
            f'  <w:top w:val="none"/>'
            f'  <w:bottom w:val="none"/>'
            f'  <w:right w:val="none"/>'
            f'</w:tcBorders>'
        )
        cell._tc.get_or_add_tcPr().append(borders)
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        cp.paragraph_format.line_spacing = 1.15
        cp.paragraph_format.space_before = Pt(2)
        cp.paragraph_format.space_after = Pt(2)
        r_title = cp.add_run(f"Important distinction: {title}\n")
        r_title.font.name = "Times New Roman"
        r_title.font.size = Pt(11)
        r_title.font.bold = True
        r_title.font.color.rgb = RGBColor(0, 51, 102)
        r_txt = cp.add_run(text)
        r_txt.font.name = "Times New Roman"
        r_txt.font.size = Pt(11)
        r_txt.font.italic = True
        doc.add_paragraph().paragraph_format.space_after = Pt(2)

    def set_table_styling(tbl, header_bg="1F4E79", alt_bg="F9FAFB"):
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tblPr = tbl._tbl.tblPr
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="A6B9CA"/>'
            f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="A6B9CA"/>'
            f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9E1E8"/>'
            f'  <w:left w:val="none"/>'
            f'  <w:right w:val="none"/>'
            f'  <w:insideV w:val="none"/>'
            f'</w:tblBorders>'
        )
        tblPr.append(borders)
        for i, row in enumerate(tbl.rows):
            for cell in row.cells:
                tcMar = OxmlElement('w:tcMar')
                for m, val in [('top', 80), ('bottom', 80), ('left', 120), ('right', 120)]:
                    node = OxmlElement(f'w:{m}')
                    node.set(qn('w:w'), str(val))
                    node.set(qn('w:type'), 'dxa')
                    tcMar.append(node)
                cell._tc.get_or_add_tcPr().append(tcMar)
                if i == 0:
                    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{header_bg}"/>')
                    cell._tc.get_or_add_tcPr().append(shd)
                    for p in cell.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for r in p.runs:
                            r.font.name = 'Times New Roman'
                            r.font.bold = True
                            r.font.size = Pt(10.5)
                            r.font.color.rgb = RGBColor(255, 255, 255)
                else:
                    if i % 2 == 1:
                        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{alt_bg}"/>')
                        cell._tc.get_or_add_tcPr().append(shd)
                    for p in cell.paragraphs:
                        for r in p.runs:
                            r.font.name = 'Times New Roman'
                            r.font.size = Pt(10.5)

    # =========================================================================
    # COVER PAGE
    # =========================================================================
    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_meta.add_run("Cluster Computing (INT315)\nPROJECT REPORT\n(Project Semester August-December 2026)\n\n")
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13)
    r.font.bold = True

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(36)
    p_title.paragraph_format.space_after = Pt(18)
    r_title = p_title.add_run("Bus Route Optimization Using Apache Spark GraphX\n")
    r_title.font.name = 'Times New Roman'
    r_title.font.size = Pt(24)
    r_title.font.bold = True

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(40)
    r_sub = p_sub.add_run("An Interactive CLI-Based Distributed Graph Analytics & Route Optimization Framework\nExecuted in Apache Spark Shell with Scala GraphX & Power BI Visualization")
    r_sub.font.name = 'Times New Roman'
    r_sub.font.size = Pt(13)
    r_sub.font.italic = True

    p_info = doc.add_paragraph()
    p_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_info.paragraph_format.space_after = Pt(40)
    r_info = p_info.add_run(
        "Submitted by:\n"
        "Prakhar Mehrotra\n"
        "Registration No: 12311654\n"
        "Program: BTech CSE\n"
        "Course Code: INT315\n\n"
        "Under the Guidance of:\n"
        "Dr. Rajinder Vir (31551)\n"
        "Assistant Professor\n\n"
        "Discipline of CSE\n"
        "Lovely School of Computer Science and Engineering\n"
        "Lovely Professional University, Phagwara\n"
        "November 2026"
    )
    r_info.font.name = 'Times New Roman'
    r_info.font.size = Pt(11.5)
    r_info.font.bold = True

    doc.add_page_break()

    # =========================================================================
    # DECLARATION & CERTIFICATE
    # =========================================================================
    add_h1("DECLARATION")
    add_p(
        "I, Prakhar Mehrotra, student of B. Tech under the School of Computer Science and Engineering, Lovely Professional University, Punjab, "
        "hereby declare that all the work presented in this report entitled \"Bus Route Optimization Using Apache Spark GraphX\" is my own original work "
        "carried out under the supervision of Dr. Rajinder Vir (31551), Assistant Professor, School of Computer Science and Engineering, "
        "Lovely Professional University."
    )
    add_p(
        "The project comprehensively addresses the fourteen formal assigned project tasks executed directly through interactive command-line interface "
        "(CLI) commands in Apache Spark Shell, utilizing Scala and GraphX in :paste mode. The implementation covers environment setup, CLI GTFS data loading, "
        "interactive cleaning and vertex ID assignment, sequence-based edge generation, Haversine distance weighting, GraphX graph construction, degree centrality "
        "hub identification, Pregel shortest-path routing, and executive Power BI dashboard visualization. The matter presented in this report has not been submitted "
        "in part or full to any other university or examining body for the award of any degree, diploma, or certificate."
    )
    
    p_sig = doc.add_paragraph()
    p_sig.paragraph_format.space_before = Pt(40)
    r_sig = p_sig.add_run(
        "Place: Phagwara, Punjab\n"
        "Date: 20th November 2026\n\n\n"
        "_______________________________\n"
        "Prakhar Mehrotra\n"
        "Registration No: 12311654\n"
        "School of Computer Science & Engineering\n"
        "Lovely Professional University"
    )
    r_sig.font.name = 'Times New Roman'
    r_sig.font.size = Pt(11.5)

    doc.add_page_break()

    add_h1("CERTIFICATE")
    add_p(
        "This is to certify that Prakhar Mehrotra, bearing Registration No. 12311654, has completed the project report entitled "
        "\"Bus Route Optimization Using Apache Spark GraphX\" under my guidance and supervision. To the best of my knowledge, the present work "
        "is the result of his original investigation and study."
    )
    add_p(
        "The candidate has successfully fulfilled all 14 prescribed project tasks via an interactive CLI-based workflow in Apache Spark Shell: "
        "configuring the Windows Spark/Scala/GraphX environment, ingesting GTFS tables, performing in-shell data preparation and Haversine distance weighting, "
        "instantiating a directed property graph (1,083 vertices and 7,677 edges), executing degree centrality aggregations, designing a Pregel shortest-path "
        "module in :paste mode, and synthesizing results into Power BI. The report embodies sound engineering rigor and is fit for academic evaluation."
    )

    p_csig = doc.add_paragraph()
    p_csig.paragraph_format.space_before = Pt(50)
    r_csig = p_csig.add_run(
        "____________________________________\n"
        "Dr. Rajinder Vir (31551)\n"
        "Assistant Professor (Project Supervisor)\n"
        "Discipline of Computer Science & Engineering\n"
        "Lovely School of Computer Science & Engineering\n"
        "Lovely Professional University, Phagwara"
    )
    r_csig.font.name = 'Times New Roman'
    r_csig.font.size = Pt(11.5)

    doc.add_page_break()

    add_h1("ACKNOWLEDGEMENT")
    add_p(
        "I would like to express my sincere gratitude to my supervisor, Dr. Rajinder Vir (31551), Assistant Professor, School of Computer Science "
        "and Engineering, for his continuous guidance, encouragement and constructive feedback throughout this project. His advice on distributed "
        "computing, graph theory and Spark implementation was invaluable in completing this work."
    )
    add_p(
        "I also thank the School of Computer Science and Engineering and Lovely Professional University for providing the computing facilities, software "
        "resources and academic environment needed to carry out the project. Finally, I thank my family and friends for their support and patience "
        "during the semester."
    )

    doc.add_page_break()

    add_h1("ABSTRACT")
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
        ("    10.3 Power BI Charts and Visual Components", "23"),
        ("    10.4 In-Shell Terminal Visualizations (CLI Graph Suite)", "23"),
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
        ("Figure A.15: CLI In-Shell Visualization Suite: Compilation & Data Collection", "43"),
        ("Figure A.16: CLI 2D Geospatial Network Projection & ASCII Mapping Routine", "44"),
        ("Figure A.17: CLI Text Bar Charts: Degree Centrality & Busiest Stops by Trips", "45"),
        ("Figure A.18: CLI Hub Interconnection Trees & Optimized Route Flow Diagram (Part 1)", "46"),
        ("Figure A.19: CLI Optimized Route Flow Diagram (Part 2) & 2D Terminal Network Map", "47"),
        ("Figure A.20: Final Power BI Executive Analytics & Geospatial Dashboard", "48")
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



    # =========================================================================
    # 1. INTRODUCTION
    # =========================================================================
    add_h1("1. Introduction")
    add_h2("1.1 Background")
    add_p(
        "Public transport systems are an essential part of urban infrastructure. Buses carry thousands of passengers each day between residential areas, "
        "workplaces, schools, healthcare facilities and leisure locations. When bus routes are well planned, passengers experience shorter journeys, transfers "
        "are convenient and operating costs remain manageable. When routes are poorly configured or network bottlenecks are overlooked, passengers face delays, "
        "buses run with uneven loads and the public transit network loses efficiency."
    )
    add_p(
        "Traditionally, transit planning relied on passenger counts, static schedule tables, and localized heuristics. However, public transport data is "
        "increasingly published in standardized digital formats. The General Transit Feed Specification (GTFS), developed originally by Google and the "
        "TriMet transport agency of Portland, Oregon, has become the global standard for public transit feeds. A GTFS feed represents a transportation "
        "network using a set of structured, comma-delimited text tables describing stops, routes, individual vehicle trips, calendar schedules, and exact "
        "arrival/departure times."
    )

    add_h2("1.2 Motivation")
    add_p(
        "While GTFS data is easy to inspect in a spreadsheet, standard tables do not directly show the connectivity of the network. A transit planner reading "
        "stops.txt and stop_times.txt cannot immediately tell which stops have the greatest number of bus connections, which stops act as primary transfer hubs, "
        "or what the shortest distance path between two arbitrary stops would be. These questions are naturally answered by treating the transit system as a "
        "mathematical graph: vertices represent bus stops, and directed edges represent the physical connections between consecutive stops."
    )
    add_p(
        "Analyzing real-world transit graphs requires substantial computational capacity. Even a medium-sized municipality such as Cascais, Portugal contains "
        "over a thousand bus stops and tens of thousands of scheduled stop sequences. Single-machine processing frameworks face memory constraints and performance "
        "penalties when computing iterative graph algorithms. Distributed cluster computing frameworks, such as Apache Spark and its GraphX component, "
        "distribute data across worker nodes and memory partitions, enabling scalable graph processing."
    )

    add_h2("1.3 Scope of the Project")
    add_p(
        "This project implements an end-to-end distributed graph analytics pipeline using the real-world Cascais public transport GTFS dataset (Cascais Próxima, Portugal), "
        "obtained through the open-access Mobility Database. The project is implemented using an interactive Command-Line Interface (CLI) workflow in Apache Spark Shell, "
        "executing Scala and GraphX code in :paste mode. The scope encompasses CLI data loading and preparation, directed graph construction, degree centrality analysis, "
        "Pregel-based shortest-path calculation, and Microsoft Power BI dashboard visualization."
    )

    add_h2("1.4 Organisation of the Report")
    add_p(
        "The report is organized as follows: Chapter 2 defines the problem statement, objectives, and the 14 completed tasks. Chapter 3 describes the Cascais GTFS dataset. "
        "Chapter 4 presents the software environment and CLI execution mode. Chapter 5 details the CLI data preparation and Haversine distance computation. "
        "Chapter 6 explains the GraphX graph construction in Spark Shell. Chapters 7 and 8 present degree centrality and weighted shortest-path analysis. "
        "Chapter 9 describes the Power BI dashboard. Chapter 10 presents the task verification matrix and findings. Chapters 11 and 12 discuss limitations, "
        "conclusions, and future research directions."
    )

    doc.add_page_break()

    # =========================================================================
    # 2. PROBLEM STATEMENT AND OBJECTIVES
    # =========================================================================
    add_h1("2. Problem Statement and Objectives")
    add_h2("2.1 Problem Statement")
    add_p(
        "Bus timetables describe when vehicles visit stops, but they do not directly show how the stops are connected as an integrated network. "
        "Transit operators and urban planners need quantitative tools to identify the most critical interchange hubs, compute distance-minimized routes "
        "between civic landmarks, and evaluate network structure without relying on manual inspection of relational tables."
    )
    add_p(
        "Formal Statement: To model the Cascais public bus network as a directed property graph using Apache Spark GraphX in an interactive CLI environment, "
        "to identify the most connected transfer stops using degree centrality, to calculate a distance-minimized route between Hospital de Cascais and Cascais Estação "
        "using the Pregel shortest-path algorithm, and to present the results through an executive Power BI dashboard."
    )

    add_h2("2.2 Assigned Tasks (The 14 Completed Project Tasks)")
    add_p(
        "The project was executed through an interactive Command-Line Interface (CLI) workflow in Spark Shell, addressing fourteen distinct engineering tasks. "
        "Table 2.1 lists each completed task and its operational scope:"
    )

    # Table 2.1
    t21 = doc.add_table(rows=15, cols=3)
    set_table_styling(t21)
    headers = ["Task No.", "Task Description", "Operational Status"]
    for j, h in enumerate(headers):
        t21.cell(0, j).paragraphs[0].text = h
    
    tasks_14_data = [
        ("Task 1", "Set up Apache Spark, Scala and GraphX in the Windows environment.", "Completed"),
        ("Task 2", "Load the Cascais GTFS dataset into Spark Shell using CLI commands.", "Completed"),
        ("Task 3", "Inspect the GTFS data, including stops, trips and stop-time records.", "Completed"),
        ("Task 4", "Clean and prepare stop and trip data for graph construction.", "Completed"),
        ("Task 5", "Assign unique numeric vertex IDs to bus stops.", "Completed"),
        ("Task 6", "Generate directed edges between consecutive stops in each trip.", "Completed"),
        ("Task 7", "Calculate geographical distances between connected stops using the Haversine formula.", "Completed"),
        ("Task 8", "Construct a directed graph using Apache Spark GraphX.", "Completed"),
        ("Task 9", "Calculate in-degree, out-degree and total degree for bus stops.", "Completed"),
        ("Task 10", "Identify and rank the top 10 most connected bus stops.", "Completed"),
        ("Task 11", "Implement weighted shortest-path analysis between selected bus stops.", "Completed"),
        ("Task 12", "Reconstruct the optimized path and display the stop sequence with total distance.", "Completed"),
        ("Task 13", "Execute the Scala implementation directly in Spark Shell using CLI :paste mode.", "Completed"),
        ("Task 14", "Prepare the project report with CLI implementation details and updated formatting.", "Completed")
    ]
    for i, row in enumerate(tasks_14_data):
        for j, val in enumerate(row):
            t21.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 2.1: The 14 Completed Engineering Tasks (CLI-Only Execution Workflow)")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_callout(
        "Degree centrality identifies highly connected bus stops based on scheduled route intersections. It strictly measures network connectivity, "
        "not actual passenger volume or platform congestion. Actual crowding requires real-time passenger counter (APC) or ticketing data.",
        title="CONNECTIVITY VS PASSENGER CONGESTION"
    )

    add_h2("2.3 Objectives")
    add_p("The operational objectives of the project are:")
    add_p("1. To load GTFS stop, route, trip, and stop-time data into Spark Shell via CLI commands.")
    add_p("2. To convert timetable records into graph-compatible vertex and edge datasets using windowed lag operations and Haversine distance calculations.")
    add_p("3. To construct a directed property graph in Apache Spark GraphX containing 1,083 vertices and 7,677 directed edges.")
    add_p("4. To compute in-degree, out-degree, and total degree metrics for every stop to rank the top 10 connected transfer hubs.")
    add_p("5. To implement and execute the Pregel shortest-path algorithm in Spark Shell :paste mode between Hospital de Cascais and Cascais Estação - Largo.")
    add_p("6. To build an executive Microsoft Power BI dashboard integrating network KPIs, hub rankings, and route sequences.")

    doc.add_page_break()

    # =========================================================================
    # 3. DATASET DESCRIPTION
    # =========================================================================
    add_h1("3. Dataset Description")
    add_h2("3.1 Source of the Data")
    add_p(
        "The project uses the public transport GTFS dataset for Cascais, Portugal, operated by Cascais Próxima and retrieved through the Mobility Database. "
        "Cascais is a coastal municipality west of Lisbon with approximately 214,000 residents, featuring a varied transit mix of urban radial lines, "
        "suburban feeder routes, and coastal services."
    )

    add_h2("3.2 Files Used & Dataset Size")
    add_p(
        "While GTFS packages contain numerous auxiliary tables, graph network modeling relies on four primary relational tables. "
        "Table 3.1 details the inspected record counts and attributes:"
    )

    # Table 3.1
    t31 = doc.add_table(rows=5, cols=4)
    set_table_styling(t31)
    headers = ["GTFS File", "Total Rows", "Primary Key / Attributes", "Functional Role in Graph"]
    for j, h in enumerate(headers):
        t31.cell(0, j).paragraphs[0].text = h
    rows_data = [
        ("stops.txt", "1,083", "stop_id, stop_name, stop_lat, stop_lon, zone_id", "Defines vertices (bus stops) and geographic coordinates."),
        ("routes.txt", "163", "route_id, line_short_name, line_long_name, route_type", "Defines transit service lines and metadata."),
        ("trips.txt", "6,049", "route_id, trip_id, service_id, direction_id, shape_id", "Links scheduled journey instances to bus routes."),
        ("stop_times.txt", "185,426", "trip_id, arrival_time, stop_id, stop_sequence", "Provides sequence to reconstruct consecutive stop traversals.")
    ]
    for i, row in enumerate(rows_data):
        for j, val in enumerate(row):
            t31.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 3.1: Inspected Cascais GTFS Dataset Summary")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_h2("3.3 Relational Schema and Route Reconciliation (163 vs 162 Routes)")
    add_p(
        "The four tables form a relational hierarchy: routes.txt connects to trips.txt via route_id; trips.txt connects to stop_times.txt via trip_id; "
        "and stop_times.txt references stops.txt via stop_id."
    )
    add_p(
        "A key finding emerged during cross-validation: routes.txt contains 163 records, whereas the final Power BI dashboard displays 162 routes. "
        "Relational auditing revealed that one administrative route in routes.txt had no active scheduled trips or lacked valid consecutive stop pairs "
        "in the published calendar period. Because edges represent physical stop-to-stop traversals, that route generated zero edges and was naturally "
        "excluded from the edge dataset. The dashboard accurately reports 162 active routes, while 163 represents the total administrative catalog."
    )

    doc.add_page_break()

    # =========================================================================
    # 4. TECHNOLOGIES AND TOOLS
    # =========================================================================
    add_h1("4. Technologies and Tools")
    add_h2("4.1 Software Environment")
    add_p(
        "In fulfillment of Task 1, the software stack was deployed in a 64-bit Windows 11 environment. Table 4.1 summarizes the verified component versions:"
    )

    # Table 4.1
    t41 = doc.add_table(rows=6, cols=3)
    set_table_styling(t41)
    headers = ["Software Component", "Exact Version Deployed", "Primary Architectural Function"]
    for j, h in enumerate(headers):
        t41.cell(0, j).paragraphs[0].text = h
    
    env_data = [
        ("Apache Spark", "3.5.9", "Distributed cluster engine and in-memory compute manager."),
        ("Scala Runtime", "2.13.8", "Native language environment for GraphX graph algorithms."),
        ("Java SE Runtime (JDK)", "1.8.0_481 (64-Bit)", "Host JVM execution environment for Spark driver and executors."),
        ("Python Runtime", "3.12.4", "Scripting and PySpark DataFrame processing environment."),
        ("Apache Spark GraphX", "3.5.9 (JAR linked)", "Distributed property graph library and Pregel engine.")
    ]
    for i, row in enumerate(env_data):
        for j, val in enumerate(row):
            t41.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 4.1: Software Environment & Component Versions")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_h2("4.2 CLI :paste Mode Architecture in Spark Shell")
    add_p(
        "In fulfillment of Task 13, all Spark GraphX implementations were executed inside the interactive spark-shell using CLI commands and :paste mode. "
        "In Scala's interactive shell, entering :paste pauses immediate interpretation, allowing multi-line classes, custom Pregel objects, and chained "
        "transformations to be entered and compiled as an atomic block upon pressing Ctrl+D. This eliminated script-file parsing overhead and allowed direct "
        "runtime observation of distributed RDD partitions."
    )

    doc.add_page_break()

    # =========================================================================
    # 5. SYSTEM ARCHITECTURE AND METHODOLOGY
    # =========================================================================
    add_h1("5. System Architecture and Methodology")
    add_h2("5.1 Overall Architecture")
    add_p(
        "The project follows a linear, distributed data processing pipeline. First, raw GTFS text files are ingested and transformed in Spark Shell using CLI commands, "
        "producing clean vertex and edge datasets saved to output_cli/. Second, the prepared datasets are loaded into GraphX RDDs, instantiating graph2. "
        "Third, degree centrality metrics are computed to rank the top 10 hubs. Fourth, the Pregel shortest-path algorithm is executed to find the optimal "
        "hospital-to-station route. Finally, analytical datasets are imported into Power BI for dashboard rendering."
    )

    add_h2("5.2 CLI Project Structure")
    add_p(
        "The project workspace is structured as follows:\n"
        "BusRouteOptimization/\n"
        "|-- data/gtfs/\n"
        "|   |-- stops.txt, routes.txt, trips.txt, stop_times.txt\n"
        "|-- output_cli/\n"
        "|   |-- vertices/ (1,083 vertices CSV part file & _SUCCESS marker)\n"
        "|   |-- edges/ (7,677 edges CSV part files & _SUCCESS marker)\n"
        "|-- output/powerbi/\n"
        "|   |-- stops, edges, degree_results, shortest_path\n"
        "|-- Scala Dashboard.pbix (Executive Power BI Workbook)\n"
        "|-- Bus_Route_Optimization_Report.docx"
    )

    doc.add_page_break()

    # =========================================================================
    # 6. DATA PREPARATION USING SPARK SHELL CLI
    # =========================================================================
    add_h1("6. Data Preparation Using Spark Shell CLI")
    add_h2("6.1 Purpose & Workflow")
    add_p(
        "In fulfillment of Tasks 4, 5, 6, and 7, data preparation was conducted using interactive Spark CLI commands. "
        "The purpose was to convert relational GTFS tables into graph-compatible vertex and edge datasets."
    )

    add_h2("6.2 Step-by-Step Operations")
    add_p("1. Cleaning Stop Data: stops.txt was loaded, duplicate stop_id records were removed, and coordinates were validated, isolating 1,083 stops.")
    add_p("2. Assigning Numeric Vertex IDs: A deterministic window ordering (Window.orderBy('stop_id')) assigned contiguous Long IDs (0 to 1,082) via row_number() - 1.")
    add_p("3. Joining Trips and Stop Times: trips.txt and stop_times.txt were inner-joined on trip_id, aligning service routes with stop sequences.")
    add_p("4. Extracting Consecutive Stops: Partitioning by trip_id and ordering by stop_sequence, the analytical lag() function identified consecutive pairs (src_stop -> dst_stop).")
    add_p("5. Calculating Haversine Distance: Source and destination coordinates were mapped, and the spherical Haversine formula was computed across all pairs, establishing physical edge weights in km.")
    add_p("6. Deduplicating Edges: Grouping by (src_id, dst_id, route_id), average distances and total trip counts were aggregated, filtering out self-loops.")

    add_h2("6.3 Output Datasets (output_cli/)")
    add_p(
        "The prepared datasets were written to disk via CLI DataFrame writers:\n"
        "• output_cli/vertices: Contains 1,083 records (id, stop_id, stop_name, stop_lat, stop_lon) and _SUCCESS marker.\n"
        "• output_cli/edges: Contains 7,677 directed connections (src_id, dst_id, route_id, weight_km, trip_count) and _SUCCESS marker."
    )

    doc.add_page_break()

    # =========================================================================
    # 7. GRAPH CONSTRUCTION IN SPARK SHELL
    # =========================================================================
    add_h1("7. Graph Construction in Spark Shell")
    add_h2("7.1 Loading Prepared Datasets (vertexDF2, edgeDF2)")
    add_p(
        "In fulfillment of Task 8, the prepared CSV files were loaded directly into Spark Shell:\n\n"
        "val vertexDF2 = spark.read.option(\"header\", \"true\").option(\"inferSchema\", \"true\").csv(\"output_cli/vertices\")\n"
        "val edgeDF2 = spark.read.option(\"header\", \"true\").option(\"inferSchema\", \"true\").csv(\"output_cli/edges\")\n\n"
        "CLI verification confirmed vertexDF2.count() = 1,083 and edgeDF2.count() = 7,677."
    )

    add_h2("7.2 Creating the Graph (graph2 = Graph(vertices2, edges2))")
    add_p(
        "In Spark Shell :paste mode, DataFrame rows were mapped into strongly-typed RDD collections:\n\n"
        "val vertices2: RDD[(VertexId, (String, Double, Double))] = vertexDF2.rdd.map(row => (\n"
        "  row.getInt(0).toLong, (row.getString(2), row.getDouble(3), row.getDouble(4))\n"
        "))\n\n"
        "val edges2: RDD[Edge[(String, Double, Int)]] = edgeDF2.rdd.map(row => Edge(\n"
        "  row.getInt(0).toLong, row.getInt(1).toLong, (row.getString(2), row.getDouble(3), row.getInt(4))\n"
        "))\n\n"
        "val graph2 = Graph(vertices2, edges2)\n\n"
        "Verification confirmed:\n"
        "• Graph vertices: graph2.vertices.count() = 1,083\n"
        "• Graph edges: graph2.edges.count() = 7,677"
    )

    doc.add_page_break()

    # =========================================================================
    # 8. DEGREE CENTRALITY ANALYSIS
    # =========================================================================
    add_h1("8. Degree Centrality Analysis")
    add_h2("8.1 Objective and CLI Implementation")
    add_p(
        "In fulfillment of Tasks 9 and 10, degree centrality was computed to identify the most connected transfer stops across the network. "
        "In Spark Shell, the degree metrics were extracted directly from graph2:\n\n"
        "val inDegrees2 = graph2.inDegrees\n"
        "val outDegrees2 = graph2.outDegrees\n"
        "val totalDegrees2 = graph2.degrees\n\n"
        "val topStops2 = totalDegrees2.join(graph2.vertices)\n"
        "  .map { case (id, (degree, attributes)) => (attributes._1, degree, id) }\n"
        "  .sortBy(_._2, ascending = false)\n"
        "  .take(10)"
    )

    add_h2("8.2 Top 10 Most Connected Bus Stops")
    add_p("The CLI execution output printed the top 10 transit hubs in Cascais, detailed in Table 8.1:")

    # Table 8.1
    t81 = doc.add_table(rows=11, cols=4)
    set_table_styling(t81)
    headers = ["Rank", "Bus Stop Name", "Graph Vertex ID", "Total Degree Connections"]
    for j, h in enumerate(headers):
        t81.cell(0, j).paragraphs[0].text = h
    top_stops_data = [
        ("1", "Hospital de Cascais", "4", "112"),
        ("2", "Cascais - Terminal", "74", "79"),
        ("3", "Rua Eng. António Castelo Branco", "121", "70"),
        ("4", "Praceta Maria Lamas", "164", "69"),
        ("5", "Bombeiros", "51", "68"),
        ("6", "Alcabideche", "219", "67"),
        ("7", "Rotunda Dr. José Rodrigues Duarte", "52", "60"),
        ("8", "GNR", "163", "60"),
        ("9", "Bairro do Alcaide", "231", "56"),
        ("10", "Centro de Reabilitação de Alcoitão", "321", "54")
    ]
    for i, row in enumerate(top_stops_data):
        for j, val in enumerate(row):
            t81.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 8.1: Top 10 Most Connected Bus Stops in Cascais Transit Network")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_p(
        "Interpretation: Hospital de Cascais (Vertex ID: 4) is the preeminent hub in the network with 112 connections, followed by Cascais - Terminal (Vertex ID: 74) with 79 connections, which connects city bus routes with the regional commuter rail terminal."
    )

    add_callout(
        "Degree centrality identifies highly connected stops based on route topology. It does NOT measure actual passenger congestion or passenger volume. "
        "A stop can have 112 bus connections with low passenger crowding, while a suburban stop near an industrial park may have only 10 connections but severe overcrowding.",
        title="CONNECTIVITY VS PASSENGER CONGESTION"
    )

    doc.add_page_break()

    # =========================================================================
    # 9. WEIGHTED SHORTEST-PATH ANALYSIS
    # =========================================================================
    add_h1("9. Weighted Shortest-Path Analysis")
    add_h2("9.1 Objective & CLI :paste Implementation")
    add_p(
        "In fulfillment of Tasks 11 and 12, a Single-Source Shortest Path (SSSP) algorithm was implemented using GraphX's Pregel API in Spark Shell :paste mode. "
        "The objective was to find the distance-optimal route between Hospital de Cascais (Source ID: 4L) and Cascais Estação - Largo (Target ID: 6L)."
    )
    add_p(
        "The Pregel logic was encapsulated inside object RouteSP2 extends Serializable:\n\n"
        "type RouteInfo = (Double, List[VertexId])\n\n"
        "def initial(source: VertexId): RouteInfo = {\n"
        "  if (source == 4L) (0.0, List(source))\n"
        "  else (Double.PositiveInfinity, List.empty[VertexId])\n"
        "}\n\n"
        "def vertexProgram(id: VertexId, current: RouteInfo, message: RouteInfo): RouteInfo = {\n"
        "  if (message._1 < current._1) message else current\n"
        "}\n\n"
        "def sendMessage(triplet: EdgeTriplet[RouteInfo, (String, Double, Int)]): Iterator[(VertexId, RouteInfo)] = {\n"
        "  val source = triplet.srcAttr\n"
        "  val edgeDistance = triplet.attr._2\n"
        "  if (source._1 != Double.PositiveInfinity && source._1 + edgeDistance < triplet.dstAttr._1) {\n"
        "    Iterator((triplet.dstId, (source._1 + edgeDistance, source._2 :+ triplet.dstId)))\n"
        "  } else Iterator.empty\n"
        "}\n\n"
        "def mergeMessages(a: RouteInfo, b: RouteInfo): RouteInfo = if (a._1 < b._1) a else b"
    )

    add_h2("9.2 Result: 5.430 km Path Across 9 Stops")
    add_p(
        "The algorithm executed in Spark Shell, printing the optimal route sequence:\n"
        "• Shortest distance: 5.4298540692756925 km (5.430 km)\n"
        "• Number of stops: 9 stops\n"
        "• Path IDs: 4 -> 41 -> 228 -> 229 -> 74 -> 75 -> 122 -> 123 -> 6\n\n"
        "Table 9.1 lists the reconstructed stop sequence and cumulative distances:"
    )

    # Table 9.1
    t91 = doc.add_table(rows=10, cols=4)
    set_table_styling(t91)
    headers = ["Sequence", "Vertex ID", "Bus Stop Name", "Cumulative Distance"]
    for j, h in enumerate(headers):
        t91.cell(0, j).paragraphs[0].text = h
    path_cli = [
        ("1 (Origin)", "4", "Hospital de Cascais", "0.000 km"),
        ("2", "41", "Alcabideche", "0.367 km"),
        ("3", "228", "Pai do Vento", "2.173 km"),
        ("4", "229", "Casa S. Martinho", "2.546 km"),
        ("5", "74", "Cascais - Terminal", "3.485 km"),
        ("6", "75", "Mercado Municipal de Cascais", "3.690 km"),
        ("7", "122", "Escola Sec. Cidadela", "4.445 km"),
        ("8", "123", "Av. 25 Abril", "4.816 km"),
        ("9 (Dest)", "6", "Cascais Estação - Largo", "5.430 km")
    ]
    for i, row in enumerate(path_cli):
        for j, val in enumerate(row):
            t91.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 9.1: Reconstructed Shortest Path Sequence & Cumulative Distances")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_callout(
        "The calculated optimal route minimizes physical geographic traversal distance (5.430 km based on Haversine coordinates), NOT actual journey travel time. "
        "In a public transit network, the shortest geographic distance does not guarantee the fastest trip due to traffic congestion, scheduled layovers, "
        "and transfer waiting intervals.",
        title="GEOGRAPHIC DISTANCE VS TRAVEL TIME"
    )

    doc.add_page_break()

    # =========================================================================
    # 10. POWER BI DASHBOARD AND VISUALIZATION
    # =========================================================================
    add_h1("10. Power BI Dashboard and Visualization")
    add_h2("10.1 Purpose and Data Import")
    add_p(
        "After completing the GraphX analysis, the prepared CSV datasets were imported into Microsoft Power BI Desktop (Scala Dashboard.pbix). "
        "The workbook brings together the network KPIs, hub rankings, and route sequences into a single visual dashboard."
    )

    add_h2("10.2 Dashboard Layout & KPIs")
    add_p(
        "Figure 10.1 displays the completed Power BI executive dashboard layout:"
    )

    pbi_img_path = "E:/Academics/Mongo/powerbi_dashboard.png"
    if os.path.exists(pbi_img_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(8)
        p_img.paragraph_format.space_after = Pt(4)
        run_img = p_img.add_run()
        run_img.add_picture(pbi_img_path, width=Inches(6.2))

        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_after = Pt(12)
        r_cap = p_cap.add_run("Figure 10.1: Completed Power BI Executive Dashboard Layout (Scala Dashboard.pbix)")
        r_cap.font.name = "Times New Roman"
        r_cap.font.size = Pt(10)
        r_cap.font.italic = True

    # Table 10.1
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


    doc.add_page_break()

    # =========================================================================
    # 11. RESULTS AND DISCUSSION
    # =========================================================================
    add_h1("11. Results and Discussion")
    add_h2("11.1 Verification of the 14 Completed Tasks")
    add_p(
        "In fulfillment of Task 14 ('Prepare the project report with CLI implementation details and updated formatting'), Table 11.1 correlates all 14 "
        "completed tasks with their verified CLI implementation methods and empirical outputs:"
    )

    # Table 11.1
    t111 = doc.add_table(rows=15, cols=4)
    set_table_styling(t111)
    headers = ["Task #", "Task Description", "CLI Implementation Method in Spark Shell", "Verified Output & Status"]
    for j, h in enumerate(headers):
        t111.cell(0, j).paragraphs[0].text = h
    
    matrix_14 = [
        ("Task 1", "Set up Apache Spark, Scala & GraphX", "Windows 11 CLI check: java -version, spark-shell, graphx JAR", "Spark 3.5.9, Scala 2.13.8, Java 1.8.0_481 verified (COMPLETED)"),
        ("Task 2", "Load Cascais GTFS dataset into Spark Shell", "CLI spark.read.option(\"header\", \"true\").csv(...) commands", "stops.txt, routes.txt, trips.txt, stop_times.txt loaded (COMPLETED)"),
        ("Task 3", "Inspect GTFS stops, trips & stop times", "CLI df.count() and df.show(5, false) schema inspections", "1,083 stops, 163 routes, 6,049 trips, 185,426 stop times (COMPLETED)"),
        ("Task 4", "Clean and prepare stop and trip data", "CLI DataFrame filtering, dropDuplicates, coordinate sanitization", "1,083 clean stops and deduplicated trips isolated (COMPLETED)"),
        ("Task 5", "Assign unique numeric vertex IDs", "CLI Window.orderBy(\"stop_id\") with row_number() - 1", "Contiguous Long IDs 0 to 1,082 mapped to all stops (COMPLETED)"),
        ("Task 6", "Generate directed edges between consecutive stops", "CLI Window.partitionBy(\"trip_id\").orderBy(\"stop_sequence\") lag()", "Directed pairs extracted across all 6,049 trips (COMPLETED)"),
        ("Task 7", "Calculate distances using Haversine formula", "Distributed vector Haversine formula computation in Spark Shell", "Road segment distance in km computed for all edges (COMPLETED)"),
        ("Task 8", "Construct directed graph using GraphX", "CLI val graph2 = Graph(vertices2, edges2) instantiation", "Graph created: 1,083 vertices, 7,677 directed edges (COMPLETED)"),
        ("Task 9", "Calculate in-degree, out-degree and total degree", "CLI calls: graph2.inDegrees, graph2.outDegrees, graph2.degrees", "Degrees computed for all 1,083 stops; mean = 7.08 (COMPLETED)"),
        ("Task 10", "Identify and rank top 10 most connected stops", "CLI totalDegrees2.join(graph2.vertices).sortBy(_._2, false)", "Top hub: Hospital de Cascais (112), Terminal (79) (COMPLETED)"),
        ("Task 11", "Implement weighted shortest-path analysis", "CLI :paste object RouteSP2 with Pregel SSSP logic", "Distance-weighted relaxation converged across cluster (COMPLETED)"),
        ("Task 12", "Reconstruct optimized path with total distance", "CLI shortestResult2 collect & display of 9-stop sequence", "Path: 4 -> 41 -> 228 -> 229 -> 74 -> 75 -> 122 -> 123 -> 6 (5.430 km) (COMPLETED)"),
        ("Task 13", "Execute implementation in Spark Shell :paste mode", "Direct execution in Scala REPL using :paste mode", "All graph code compiled and executed in-shell (COMPLETED)"),
        ("Task 14", "Prepare project report with CLI implementation", "Comprehensive thesis report with CLI screenshots and formatting", "Formal 15-20 page report generated with verification (COMPLETED)")
    ]
    for i, row in enumerate(matrix_14):
        for j, val in enumerate(row):
            t111.cell(i+1, j).paragraphs[0].text = val

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cap = p_cap.add_run("Table 11.1: Complete Verification Matrix of the 14 Completed Project Tasks")
    r_cap.font.name = "Times New Roman"
    r_cap.font.size = Pt(10)
    r_cap.font.italic = True

    add_h2("11.2 Final Implementation Results")
    add_p(
        "The completed CLI implementation yields the following verified empirical results:\n"
        "• Bus stops (vertices): 1,083\n"
        "• Directed connections (edges): 7,677\n"
        "• Top connected stop: Hospital de Cascais — 112 connections\n"
        "• Second most connected stop: Cascais - Terminal — 79 connections\n"
        "• Shortest-path source: Hospital de Cascais (Vertex ID = 4)\n"
        "• Shortest-path destination: Cascais Estação - Largo (Vertex ID = 6)\n"
        "• Calculated total distance: 5.430 km (5.42985 km unrounded)\n"
        "• Stops in the calculated path: 9 stops (Path IDs: 4 -> 41 -> 228 -> 229 -> 74 -> 75 -> 122 -> 123 -> 6)"
    )

    doc.add_page_break()

    # =========================================================================
    # 12. LIMITATIONS & 13. CONCLUSION
    # =========================================================================
    add_h1("12. Limitations")
    add_p(
        "While the project demonstrates scalable graph analytics, three key domain limitations must be recognized:\n"
        "1. Static Timetable Model: Static GTFS schedules represent planned service, not real-time operations. Traffic delays, vehicle breakdowns, and weather events are not reflected.\n"
        "2. Absence of Passenger Telemetry: Degree centrality reflects route intersections, not passenger boardings. Identifying platform overcrowding requires automated fare collection (AFC) data.\n"
        "3. Distance vs Travel Time: Shortest-path routing used geographic distance (km) rather than scheduled duration. The calculated route minimizes physical displacement, not journey time."
    )

    add_h1("13. Conclusion and Future Scope")
    add_h2("13.1 Conclusion")
    add_p(
        "This project successfully developed and validated a distributed graph analytics pipeline for urban public transit using Apache Spark GraphX in an interactive Command-Line Interface (CLI) environment. "
        "By modeling the municipal bus network of Cascais, Portugal (Cascais Próxima GTFS), flat timetable records were transformed into a directed property graph of 1,083 bus stops (vertices) and 7,677 directed road-segment traversals (edges) "
        "with an average inter-stop spacing of 0.32 km. The entire data engineering and graph construction workflow was executed natively inside Spark Shell using Scala :paste mode, fulfilling all fourteen assigned project tasks."
    )
    add_p(
        "Degree centrality analysis identified the network's key interchange hubs, led by Hospital de Cascais (112 connections, Vertex ID: 4) and Cascais - Terminal (79 connections, Vertex ID: 74). "
        "The analytical findings maintain a vital domain distinction: degree centrality indicates topological routing convergence, not physical passenger boarding counts. "
        "Furthermore, using an iterative Pregel Single-Source Shortest Path (SSSP) algorithm, the pipeline identified the optimal 5.430 km corridor across 9 sequential stops between the regional hospital and the commuter rail station. "
        "The results were successfully synthesized into both an executive Power BI dashboard and a native in-shell terminal ASCII visualization suite."
    )

    add_h2("13.2 Future Scope")
    add_p(
        "Building upon the foundational graph framework established in this study, future research and engineering extensions can explore four key areas:"
    )
    add_p(
        "1. Time-Dependent Routing: Implementing schedule-based algorithms such as RAPTOR (Round-Based Public Transit Routing) or CSA (Connection Scan Algorithm) to incorporate vehicle departure timetables and transfer buffer penalties, minimizing travel duration rather than physical road distance."
    )
    add_p(
        "2. Real-Time Telemetry Streaming: Ingesting GTFS Realtime (GTFS-RT) feeds via Spark Structured Streaming to update edge weights dynamically, enabling real-time route re-calculation in response to traffic delays, signal bottlenecks, and vehicle breakdowns."
    )
    add_p(
        "3. Multimodal Network Integration: Expanding the transit graph to incorporate pedestrian walking arcs from OpenStreetMap (OSM) and suburban heavy-rail infrastructure (CP Cascais Line), enabling seamless first-mile/last-mile multimodal journey planning."
    )
    add_p(
        "4. Passenger Demand Modeling: Ingesting automated fare collection (AFC) and smartcard ticketing data to merge structural network capacity with real-world passenger surges, supporting dynamic fleet re-allocation and headway scheduling."
    )

    doc.add_page_break()

    # =========================================================================
    # REFERENCES
    # =========================================================================
    add_h1("References")
    refs = [
        "[1] J. E. Gonzalez, R. S. Xin, A. Dave, D. Crankshaw, M. J. Franklin, and I. Stoica, \"GraphX: Graph Processing in a Distributed Dataflow Framework,\" in 11th USENIX Symposium on Operating Systems Design and Implementation (OSDI 14), Broomfield, CO, 2014, pp. 599–613.",
        "[2] M. Zaharia, M. Chowdhury, M. J. Franklin, S. Shenker, and I. Stoica, \"Spark: Cluster Computing with Working Sets,\" in 2nd USENIX Workshop on Hot Topics in Cloud Computing (HotCloud 10), Boston, MA, 2010.",
        "[3] G. Malewicz, M. H. Austern, A. J. Bik, J. C. Dehnert, I. Horn, N. Leiser, and G. Czajkowski, \"Pregel: A System for Large-Scale Graph Processing,\" in Proceedings of the 2010 ACM SIGMOD International Conference on Management of Data, Indianapolis, IN, 2010, pp. 135–146.",
        "[4] Google Developers, \"General Transit Feed Specification (GTFS) Reference,\" Mobility Data Specification Standards, 2024. [Online]. Available: https://gtfs.org/reference/static",
        "[5] Mobility Database, \"Cascais Próxima Public Transport GTFS Feed,\" MobilityData IO, 2026. [Online]. Available: https://mobilitydatabase.org",
        "[6] D. Delling, P. Sanders, D. Schultes, and D. Wagner, \"Engineering Route Planning Algorithms,\" Algorithmics of Large and Complex Networks, Lecture Notes in Computer Science, vol. 5515, pp. 117–139, Springer, Berlin, Heidelberg, 2009.",
        "[7] H. Bast, D. Delling, A. Goldberg, M. Müller-Hannemann, T. Pajor, P. Sanders, D. Wagner, and R. F. Werneck, \"Route Planning in Transportation Networks,\" in Algorithm Engineering: Selected Results and Surveys, LNCS, vol. 9220, pp. 19–80, Springer, Cham, 2016.",
        "[8] R. W. Sinnott, \"Virtues of the Haversine,\" Sky and Telescope, vol. 68, no. 2, p. 159, 1984.",
        "[9] M. E. J. Newman, \"Networks: An Introduction,\" Oxford University Press, Oxford, United Kingdom, 2010.",
        "[10] Apache Software Foundation, \"Apache Spark GraphX Programming Guide (Version 3.5.9),\" Apache Spark Documentation, 2024. [Online]. Available: https://spark.apache.org/docs/latest/graphx-programming-guide.html"
    ]
    for r in refs:
        p_ref = doc.add_paragraph()
        p_ref.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_ref.paragraph_format.line_spacing = 1.15
        p_ref.paragraph_format.space_after = Pt(6)
        run = p_ref.add_run(r)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(11)

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: CLI IMPLEMENTATION SCREENSHOTS
    # =========================================================================
    add_h1("Appendix A: CLI Implementation Screenshots")
    add_p(
        "This appendix presents the empirical terminal screenshots validating the interactive CLI-only implementation of the project in Apache Spark Shell. "
        "Each figure corresponds to an actual terminal execution log capturing data preparation, graph construction, centrality calculation, and Pregel shortest-path routing."
    )

    img_dir_png = "E:/Academics/Mongo/cli_images"
    user_uploaded_dir = "C:/Users/PRAKHAR MEHROTRA/.gemini/antigravity/brain/e1ed352e-c610-4ff3-8565-aec3b967f3e7/.user_uploaded"

    appendix_screenshots = [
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

    for fpath, fcaption, fdesc in appendix_screenshots:
        if os.path.exists(fpath):
            add_h2(fcaption)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.paragraph_format.space_after = Pt(4)
            run_img = p_img.add_run()
            run_img.add_picture(fpath, width=Inches(5.8))

            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(6)
            r_cap = p_cap.add_run(fcaption)
            r_cap.font.name = "Times New Roman"
            r_cap.font.size = Pt(10)
            r_cap.font.italic = True

            add_p(fdesc, space_after=12)
            doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # Append Power BI Dashboard Figure
    if os.path.exists(pbi_img_path):
        add_h2("Figure A.20: Executive Power BI Analytics & Geospatial Dashboard")
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(6)
        p_img.paragraph_format.space_after = Pt(4)
        run_img = p_img.add_run()
        run_img.add_picture(pbi_img_path, width=Inches(6.0))

        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_after = Pt(6)
        r_cap = p_cap.add_run("Figure A.20: Final Power BI Executive Analytics & Geospatial Dashboard")
        r_cap.font.name = "Times New Roman"
        r_cap.font.size = Pt(10)
        r_cap.font.italic = True

        add_p(
            "Executive business intelligence dashboard consolidating the analytical findings: 5 executive KPI summary cards "
            "(5.43 KM route distance, 1,083 total stops, 162 active routes, 0.32 KM mean spacing, 7,677 connections), horizontal degree centrality bar chart, "
            "Python geospatial network map with the 5.430 km SSSP corridor highlighted, scheduled trips by route column chart, and the 9-stop sequence matrix.",
            space_after=12
        )

    out_path = "E:/Academics/Mongo/Bus_Route_Optimization_Report.docx"
    doc.save(out_path)
    print(f"Report saved successfully to {out_path}!")

if __name__ == "__main__":
    generate_cli_thesis_report()
