# patch_shorter_ch13.py
with open('e:/Academics/Mongo/edit_report_to_cli.py', 'r', encoding='utf-8') as f:
    code = f.read()

# Target old ch13 block
import re
target_pattern = re.search(r'add_h1\("13\. Conclusion and Future Scope"\).*?doc\.add_page_break\(\)\s+# =+\s+# REFERENCES', code, re.DOTALL)

shorter_ch13 = '''add_h1("13. Conclusion and Future Scope")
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
    # REFERENCES'''

if target_pattern:
    code = code[:target_pattern.start()] + shorter_ch13 + code[target_pattern.end():]
    with open('e:/Academics/Mongo/edit_report_to_cli.py', 'w', encoding='utf-8') as f:
        f.write(code)
    print("Shorter Chapter 13 successfully inserted into edit_report_to_cli.py!")
else:
    print("Error: target_pattern not found!")
