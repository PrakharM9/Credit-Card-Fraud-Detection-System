# update_ch13.py
with open('e:/Academics/Mongo/edit_report_to_cli.py', 'r', encoding='utf-8') as f:
    code = f.read()

target_ch13 = '''    add_h1("13. Conclusion and Future Scope")
    add_h2("13.1 Conclusion")
    add_p(
        "This project successfully developed and validated a distributed graph analytics pipeline for urban transit networks using Apache Spark GraphX in an interactive CLI environment. "
        "All fourteen assigned tasks were completed, verifying that Hospital de Cascais (112 connections) and Cascais Terminal (79 connections) are the primary transit hubs, "
        "and identifying the optimal 5.430 km route spanning 9 stops between the regional hospital and commuter rail terminal."
    )

    add_h2("13.2 Future Scope")
    add_p(
        "Future research directions include implementing time-expanded transit algorithms (such as RAPTOR) to evaluate transfer penalties, integrating live vehicle position feeds (GTFS-RT) "
        "via Spark Structured Streaming, and incorporating pedestrian walking links for full multimodal journey planning."
    )'''

new_ch13 = '''    add_h1("13. Conclusion and Future Scope")
    add_h2("13.1 Conclusion")
    add_p(
        "The investigation presented in this project demonstrates the end-to-end design, implementation, and empirical validation of a distributed graph analytics pipeline applied to urban public bus transportation. "
        "By leveraging Apache Spark GraphX in an interactive Command-Line Interface (CLI) environment, the project successfully modeled the municipal bus transit network of Cascais, Portugal (Cascais Próxima), "
        "transforming flat, tabular General Transit Feed Specification (GTFS) schedules into a robust directed property graph. The underlying dataset—comprising 1,083 physical bus stops, 163 transit routes, 6,049 scheduled trips, "
        "and 185,426 stop timetable events—was ingested, sanitized, and enriched natively within Spark Shell using Scala :paste mode, eliminating reliance on external script execution wrappers and demonstrating the high reproducibility of in-shell cluster computing."
    )
    add_p(
        "All fourteen prescribed project tasks were systematically executed and rigorously verified against empirical cluster outputs. Using Window-based chronological lag transformations and spherical Haversine distance calculations, "
        "7,677 directed road-segment traversals were extracted and weighted, revealing an average inter-stop spacing of 0.32 km across the municipality. Structural centrality analysis quantitatively established the network's hierarchy, "
        "isolating Hospital de Cascais (112 total connections, Vertex ID: 4) and Cascais - Terminal (79 total connections, Vertex ID: 74) as the predominant transit interchange hubs. Crucially, the analytical framework maintained "
        "a rigorous conceptual boundary separating structural degree centrality (network capacity and intersection density) from physical passenger crowding (which requires smartcard ticketing or automated passenger telemetry)."
    )
    add_p(
        "Furthermore, by formulating Single-Source Shortest Path (SSSP) analysis as an iterative Pregel vertex program, the distributed engine converged on the distance-minimized transit corridor connecting the regional healthcare campus "
        "to the commuter rail terminus (Hospital de Cascais to Cascais Estação - Largo). The optimal path spans exactly 5.430 km across 9 sequential stops, providing municipal authorities with an actionable blueprint for high-frequency "
        "express shuttle routing. Finally, the synthesis of analytical findings across both an executive Microsoft Power BI dashboard and a native in-shell terminal ASCII visualization suite proves that distributed graph algorithms "
        "can effectively translate complex urban transit data into intuitive, policy-grade spatial intelligence."
    )

    add_h2("13.2 Future Scope")
    add_p(
        "While the current implementation achieves robust topological modeling and distance optimization, public transit systems operate within dynamic, time-varying environments. "
        "Several promising avenues of research and engineering extensions emerge naturally from this work:"
    )
    add_p(
        "1. Time-Dependent & Schedule-Based Routing (RAPTOR / CSA): The present shortest-path formulation minimizes geographic road displacement (kilometers) across static edges. "
        "Future extensions should transition from spatial distance minimization to timetable-aware schedule routing algorithms, such as Round-Based Public Transit Routing (RAPTOR) or the Connection Scan Algorithm (CSA). "
        "This would incorporate scheduled vehicle departure times, dynamic transfer buffer penalties, and inter-line coordination, allowing passengers to minimize total travel and waiting duration rather than physical road distance."
    )
    add_p(
        "2. Real-Time Stream Ingestion via GTFS-RT and Spark Streaming: Urban bus operations are susceptible to traffic bottlenecks, signal delays, weather disruptions, and unscheduled road closures. "
        "Integrating General Transit Feed Specification Realtime (GTFS-RT) telemetry through Apache Spark Structured Streaming would enable live ingestion of vehicle position coordinates, arrival delay estimates, and transit service alerts. "
        "This streaming layer would dynamically update GraphX edge weights in real time, recalculating optimal routes dynamically as road congestion unfolds."
    )
    add_p(
        "3. Multimodal Network Integration & Active Mobility: Urban mobility increasingly relies on intermodal connectivity. The transit graph can be expanded into a unified multimodal network by integrating pedestrian walking networks "
        "from OpenStreetMap (OSM) alongside commuter heavy-rail infrastructure (such as the CP Cascais suburban train line). Modeling walking transfer arcs between adjacent platforms and incorporating micro-mobility options "
        "(e.g., municipal bike-sharing stations) would enable complete origin-to-destination multimodal journey planning for urban commuters."
    )
    add_p(
        "4. Demand-Driven Fleet Optimization via Smart Card Telemetry: Merging topological transit graphs with automated fare collection (AFC), passenger tap-in/tap-out telemetry, or mobile ticketing data would bridge the gap "
        "between network capacity and passenger demand. Future systems could apply machine learning and graph neural networks (GNNs) on the GraphX platform to forecast overcrowding, optimize vehicle headway scheduling, "
        "and recommend dynamic fleet re-allocations to match real-time passenger surges."
    )'''

if target_ch13 in code:
    code = code.replace(target_ch13, new_ch13)
    with open('e:/Academics/Mongo/edit_report_to_cli.py', 'w', encoding='utf-8') as f:
        f.write(code)
    print("Chapter 13 updated successfully!")
else:
    print("Error: target_ch13 not found in edit_report_to_cli.py!")
