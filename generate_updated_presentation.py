import os
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = Presentation()
    # 16:9 widescreen
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # Theme Colors
    NAVY = RGBColor(15, 23, 42)          # #0F172A (Deep Slate Navy)
    SLATE = RGBColor(30, 41, 59)         # #1E293B
    BLUE = RGBColor(37, 99, 235)         # #2563EB (Vibrant Tech Blue)
    SKY = RGBColor(14, 165, 233)         # #0EA5E9 (Accent Cyan)
    LIGHT_BG = RGBColor(248, 250, 252)   # #F8FAFC (Modern Light Background)
    WHITE = RGBColor(255, 255, 255)
    GRAY_TEXT = RGBColor(100, 116, 139)  # #64748B
    DARK_TEXT = RGBColor(15, 23, 42)     # #0F172A
    GREEN = RGBColor(16, 185, 129)       # #10B981 (Success Emerald)
    AMBER = RGBColor(245, 158, 11)       # #F59E0B (Accent Amber)
    CARD_BG = RGBColor(255, 255, 255)
    CARD_BORDER = RGBColor(226, 232, 240) # #E2E8F0

    def add_bg(slide, color):
        rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
        rect.fill.solid()
        rect.fill.fore_color.rgb = color
        rect.line.fill.background()
        return rect

    def add_header(slide, title_text, category="BUS ROUTE OPTIMIZATION"):
        cat_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.4))
        tf_c = cat_box.text_frame
        tf_c.word_wrap = True
        p_c = tf_c.paragraphs[0]
        p_c.text = category.upper()
        p_c.font.size = Pt(11)
        p_c.font.bold = True
        p_c.font.color.rgb = BLUE
        p_c.font.name = "Segoe UI"

        t_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.75), Inches(11.5), Inches(0.8))
        tf_t = t_box.text_frame
        tf_t.word_wrap = True
        p_t = tf_t.paragraphs[0]
        p_t.text = title_text
        p_t.font.size = Pt(24)
        p_t.font.bold = True
        p_t.font.color.rgb = DARK_TEXT
        p_t.font.name = "Segoe UI"

    def add_card(slide, left, top, width, height, bg_color=CARD_BG, border_color=CARD_BORDER):
        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        rect.fill.solid()
        rect.fill.fore_color.rgb = bg_color
        if border_color:
            rect.line.color.rgb = border_color
            rect.line.width = Pt(1.5)
        else:
            rect.line.fill.background()
        return rect

    # =========================================================================
    # SLIDE 1: Title Slide (Dark Navy)
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    add_bg(s1, NAVY)

    # Accent decorative banner
    acc = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(1.2), Inches(0.12), Inches(4.8))
    acc.fill.solid()
    acc.fill.fore_color.rgb = SKY
    acc.line.fill.background()

    t_box = s1.shapes.add_textbox(Inches(1.5), Inches(1.1), Inches(10.5), Inches(4.9))
    tf = t_box.text_frame
    tf.word_wrap = True

    p0 = tf.paragraphs[0]
    p0.text = "ACADEMIC CAPSTONE PROJECT | CLUSTER COMPUTING (INT315)"
    p0.font.size = Pt(12)
    p0.font.bold = True
    p0.font.color.rgb = SKY
    p0.font.name = "Segoe UI"

    p1 = tf.add_paragraph()
    p1.text = "Bus Route Optimization Using\nApache Spark GraphX"
    p1.font.size = Pt(36)
    p1.font.bold = True
    p1.font.color.rgb = WHITE
    p1.font.name = "Segoe UI"
    p1.space_before = Pt(8)

    p2 = tf.add_paragraph()
    p2.text = "An Interactive CLI-Based Distributed Graph Analytics & Route Optimization Framework\nExecuted in Apache Spark Shell with Scala GraphX & Dual Power BI / CLI Visualizations"
    p2.font.size = Pt(15)
    p2.font.color.rgb = RGBColor(203, 213, 225)
    p2.font.name = "Segoe UI"
    p2.space_before = Pt(14)

    p3 = tf.add_paragraph()
    p3.text = (
        "Submitted by: Prakhar Mehrotra (Reg No: 12311654) | B.Tech CSE\n"
        "Under the Guidance of: Dr. Rajinder Vir (Assistant Professor, UID: 31551)\n"
        "Lovely School of Computer Science & Engineering, Lovely Professional University"
    )
    p3.font.size = Pt(13)
    p3.font.color.rgb = RGBColor(148, 163, 184)
    p3.font.name = "Segoe UI"
    p3.space_before = Pt(28)

    # =========================================================================
    # SLIDE 2: Urban Transit Challenges & Motivation
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    add_bg(s2, LIGHT_BG)
    add_header(s2, "Urban Transit Challenges & Project Motivation", "The Challenge")

    # Left Card: The Problem
    add_card(s2, Inches(0.8), Inches(1.7), Inches(5.6), Inches(5.2))
    pbox = s2.shapes.add_textbox(Inches(1.1), Inches(1.9), Inches(5.0), Inches(4.7))
    ptf = pbox.text_frame
    ptf.word_wrap = True

    p = ptf.paragraphs[0]
    p.text = "The Modern Transit Dilemma"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = RGBColor(225, 29, 72)
    p.font.name = "Segoe UI"

    challenges = [
        ("Growing Urban Commutes", "Rapidly expanding municipalities face heavy traffic delays, vehicle bunching, and congested transfers."),
        ("Static, Isolated Timetables", "Standard GTFS tables describe isolated trips, completely obscuring network-wide connectivity and transfer bottlenecks."),
        ("Infrastructure Misallocation", "Without structural graph intelligence, cities struggle to know where to build larger shelters, add bus lanes, or launch direct routes.")
    ]
    for ctitle, cdesc in challenges:
        p_t = ptf.add_paragraph()
        p_t.text = f"• {ctitle}"
        p_t.font.size = Pt(13.5)
        p_t.font.bold = True
        p_t.font.color.rgb = DARK_TEXT
        p_t.font.name = "Segoe UI"
        p_t.space_before = Pt(12)

        p_d = ptf.add_paragraph()
        p_d.text = cdesc
        p_d.font.size = Pt(11.5)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(2)

    # Right Card: The Solution
    add_card(s2, Inches(6.8), Inches(1.7), Inches(5.7), Inches(5.2))
    sbox = s2.shapes.add_textbox(Inches(7.1), Inches(1.9), Inches(5.1), Inches(4.7))
    stf = sbox.text_frame
    stf.word_wrap = True

    p = stf.paragraphs[0]
    p.text = "Our Big Data Graph Solution"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = GREEN
    p.font.name = "Segoe UI"

    solutions = [
        ("Distributed Graph Modeling", "Transform flat timetable records into an interactive directed property graph of stops (vertices) and road traversals (edges)."),
        ("CLI-Only Reproducible Workflow", "Execute all 14 project tasks natively inside Apache Spark Shell using Scala GraphX and interactive :paste mode."),
        ("Centrality Hubs & SSSP Routing", "Identify high-capacity transfer hubs via degree centrality and compute distance-minimized routes using the distributed Pregel algorithm."),
        ("Dual Executive Visualization", "Deliver both a full Power BI executive dashboard and an in-shell terminal ASCII visualization suite for instant validation.")
    ]
    for stitle, sdesc in solutions:
        p_t = stf.add_paragraph()
        p_t.text = f"✔ {stitle}"
        p_t.font.size = Pt(13.5)
        p_t.font.bold = True
        p_t.font.color.rgb = DARK_TEXT
        p_t.font.name = "Segoe UI"
        p_t.space_before = Pt(10)

        p_d = stf.add_paragraph()
        p_d.text = sdesc
        p_d.font.size = Pt(11.5)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(2)

    # =========================================================================
    # SLIDE 3: Real-World Dataset (Cascais GTFS)
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    add_bg(s3, LIGHT_BG)
    add_header(s3, "Real-World Transit Dataset: Cascais, Portugal", "Data Foundation")

    # Subtitle note
    s3_sub = s3.shapes.add_textbox(Inches(0.8), Inches(1.4), Inches(11.5), Inches(0.4))
    s3_sub.text_frame.paragraphs[0].text = "Standardized General Transit Feed Specification (GTFS) from Cascais Próxima, obtained via the open-access Mobility Database."
    s3_sub.text_frame.paragraphs[0].font.size = Pt(13)
    s3_sub.text_frame.paragraphs[0].font.color.rgb = GRAY_TEXT
    s3_sub.text_frame.paragraphs[0].font.name = "Segoe UI"

    # 4 Stat Cards
    stats = [
        ("1,083", "TOTAL BUS STOPS", "Physical street stops with precise GPS latitude and longitude coordinates", BLUE),
        ("163", "TRANSIT ROUTES", "162 active transit lines serving urban, coastal, and suburban transit corridors", GREEN),
        ("6,049", "SCHEDULED TRIPS", "Individual vehicle journeys operating across municipal timetables", AMBER),
        ("185,426", "TIMETABLE EVENTS", "Chronological stop arrival, departure, and sequence progression records", SKY)
    ]
    card_w = Inches(2.7)
    card_gap = Inches(0.24)
    start_x = Inches(0.8)

    for i, (snum, slabel, sdesc, scolor) in enumerate(stats):
        cx = start_x + i * (card_w + card_gap)
        add_card(s3, cx, Inches(2.0), card_w, Inches(3.6))

        box = s3.shapes.add_textbox(cx + Inches(0.15), Inches(2.2), card_w - Inches(0.3), Inches(3.2))
        tf = box.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = snum
        p1.font.size = Pt(36)
        p1.font.bold = True
        p1.font.color.rgb = scolor
        p1.font.name = "Segoe UI"
        p1.alignment = PP_ALIGN.CENTER

        p2 = tf.add_paragraph()
        p2.text = slabel
        p2.font.size = Pt(12)
        p2.font.bold = True
        p2.font.color.rgb = DARK_TEXT
        p2.font.name = "Segoe UI"
        p2.space_before = Pt(6)
        p2.alignment = PP_ALIGN.CENTER

        p3 = tf.add_paragraph()
        p3.text = sdesc
        p3.font.size = Pt(10.5)
        p3.font.color.rgb = GRAY_TEXT
        p3.font.name = "Segoe UI"
        p3.space_before = Pt(8)
        p3.alignment = PP_ALIGN.CENTER

    # Bottom Callout Card: GTFS Structure
    add_card(s3, Inches(0.8), Inches(5.8), Inches(11.7), Inches(1.1), bg_color=WHITE)
    cbox = s3.shapes.add_textbox(Inches(1.0), Inches(5.9), Inches(11.3), Inches(0.9))
    ctf = cbox.text_frame
    ctf.word_wrap = True
    p = ctf.paragraphs[0]
    p.text = "Relational Ingestion Pipeline in Spark Shell:"
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = BLUE
    p.font.name = "Segoe UI"
    p2 = ctf.add_paragraph()
    p2.text = "GTFS text tables (stops.txt, routes.txt, trips.txt, stop_times.txt) were read directly into Spark DataFrames via CLI commands. Relational foreign-key links (trip_id, stop_id) map physical bus stops to chronological journey sequences."
    p2.font.size = Pt(11)
    p2.font.color.rgb = DARK_TEXT
    p2.font.name = "Segoe UI"

    # =========================================================================
    # SLIDE 4: Interactive Spark Shell CLI Pipeline (The 14-Task Architecture)
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    add_bg(s4, LIGHT_BG)
    add_header(s4, "Interactive Spark Shell CLI & GraphX Pipeline", "System Architecture")

    pipe_steps = [
        ("Phase 1: Ingest & Clean", "Tasks 1–5: Data Preparation",
         [("CLI Ingestion", "Read GTFS tables directly in Spark Shell via spark.read.csv."),
          ("Data Cleansing", "Filter null coordinates, deduplicate stops, and isolate 1,083 valid vertices."),
          ("Unique Vertex IDs", "Window.orderBy('stop_id') maps continuous numeric Long IDs (0 to 1,082)."),
          ("Output Datasets", "Saved prepared vertices and edges to output_cli/ directory.")],
         BLUE),
        ("Phase 2: Sequence & Weight", "Tasks 6–8: Graph Construction",
         [("Windowed Lag Linking", "Window.partitionBy('trip_id').orderBy('stop_sequence') links consecutive stop pairs."),
          ("Haversine Distance", "Spherical vector formula computes physical road displacement in km (Mean = 0.32 km)."),
          ("Directed Edges", "Extracted 7,677 directed road-segment traversals across 6,049 trips."),
          ("GraphX Property Graph", "val graph2 = Graph(vertices2, edges2) instantiates property graph.")],
         GREEN),
        ("Phase 3: Centrality & Routing", "Tasks 9–14: Analytics & Visuals",
         [("Degree Centrality", "Calculates inDegrees, outDegrees, and totalDegrees to isolate interchange hubs."),
          ("Pregel SSSP Routing", "Custom RouteSP2 object in :paste mode computes distance-minimized 5.43 km path."),
          ("In-Shell Terminal Visuals", "Native ASCII bar charts, hub trees, and 2D geospatial terminal map."),
          ("Power BI Dashboard", "Executive business intelligence dashboard consolidating 5 core KPIs.")],
         AMBER)
    ]

    p_w = Inches(3.75)
    p_gap = Inches(0.22)
    for i, (ptitle, psub, pitems, pcolor) in enumerate(pipe_steps):
        px = start_x + i * (p_w + p_gap)
        add_card(s4, px, Inches(1.8), p_w, Inches(5.1))

        box = s4.shapes.add_textbox(px + Inches(0.2), Inches(2.0), p_w - Inches(0.4), Inches(4.7))
        tf = box.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = ptitle
        p1.font.size = Pt(16)
        p1.font.bold = True
        p1.font.color.rgb = pcolor
        p1.font.name = "Segoe UI"

        p2 = tf.add_paragraph()
        p2.text = psub
        p2.font.size = Pt(12)
        p2.font.bold = True
        p2.font.color.rgb = DARK_TEXT
        p2.font.name = "Segoe UI"
        p2.space_before = Pt(4)

        for ititle, idesc in pitems:
            pi_t = tf.add_paragraph()
            pi_t.text = f"• {ititle}:"
            pi_t.font.size = Pt(11)
            pi_t.font.bold = True
            pi_t.font.color.rgb = DARK_TEXT
            pi_t.font.name = "Segoe UI"
            pi_t.space_before = Pt(8)

            pi_d = tf.add_paragraph()
            pi_d.text = idesc
            pi_d.font.size = Pt(10)
            pi_d.font.color.rgb = GRAY_TEXT
            pi_d.font.name = "Segoe UI"

    # =========================================================================
    # SLIDE 5: Identifying Critical Hubs: Degree Centrality
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    add_bg(s5, LIGHT_BG)
    add_header(s5, "Identifying Critical Transit Hubs: Degree Centrality", "Network Connectivity")

    # Left Card: Top 5 Hubs Table
    add_card(s5, Inches(0.8), Inches(1.7), Inches(6.0), Inches(5.2))
    tbox = s5.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(5.6), Inches(4.7))
    ttf = tbox.text_frame
    ttf.word_wrap = True

    p = ttf.paragraphs[0]
    p.text = "Top 5 Most Connected Transit Hubs"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = BLUE
    p.font.name = "Segoe UI"

    hubs = [
        ("1. Hospital de Cascais", "112 Connections", "Vertex ID: 4 | Primary regional medical campus and radial bus interchange"),
        ("2. Cascais - Terminal", "79 Connections", "Vertex ID: 74 | Main central urban terminal connecting to Lisbon commuter rail"),
        ("3. Rua Eng. António Castelo Branco", "70 Connections", "Vertex ID: 121 | High-density commercial transfer hub"),
        ("4. Praceta Maria Lamas", "69 Connections", "Vertex ID: 164 | Major residential neighborhood distribution junction"),
        ("5. Bombeiros", "68 Connections", "Vertex ID: 51 | Central municipal fire station transfer node")
    ]
    for hname, hconn, hdesc in hubs:
        p_h = ttf.add_paragraph()
        p_h.text = f"{hname}  ➔  {hconn}"
        p_h.font.size = Pt(13)
        p_h.font.bold = True
        p_h.font.color.rgb = DARK_TEXT
        p_h.font.name = "Segoe UI"
        p_h.space_before = Pt(10)

        p_d = ttf.add_paragraph()
        p_d.text = hdesc
        p_d.font.size = Pt(10.5)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(1)

    # Right Card: The Big Concept
    add_card(s5, Inches(7.1), Inches(1.7), Inches(5.4), Inches(5.2))
    cbox = s5.shapes.add_textbox(Inches(7.4), Inches(1.9), Inches(4.8), Inches(4.7))
    ctf = cbox.text_frame
    ctf.word_wrap = True

    p = ctf.paragraphs[0]
    p.text = "Key Analytical Distinction"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = AMBER
    p.font.name = "Segoe UI"

    p2 = ctf.add_paragraph()
    p2.text = "Topological Connectivity vs. Passenger Crowding"
    p2.font.size = Pt(14)
    p2.font.bold = True
    p2.font.color.rgb = DARK_TEXT
    p2.font.name = "Segoe UI"
    p2.space_before = Pt(8)

    pts = [
        ("Structural Network Role", "Degree centrality measures how many route links intersect at a stop. It reflects network infrastructure topology, not how many passengers board vehicles."),
        ("Absence of Ticketing Telemetry", "Determining physical platform crowding requires smartcard or automated passenger counting (APC) data, which is outside the scope of static GTFS."),
        ("Actionable Value for Planners", "High-connectivity stops identify ideal locations for capital investments: high-capacity shelters, digital departure screens, and electric bus chargers.")
    ]
    for ptitle, pdesc in pts:
        p_t = ctf.add_paragraph()
        p_t.text = f"• {ptitle}:"
        p_t.font.size = Pt(12)
        p_t.font.bold = True
        p_t.font.color.rgb = BLUE
        p_t.font.name = "Segoe UI"
        p_t.space_before = Pt(10)

        p_d = ctf.add_paragraph()
        p_d.text = pdesc
        p_d.font.size = Pt(11)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(2)

    # =========================================================================
    # SLIDE 6: Shortest Path Analysis (Pregel SSSP)
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    add_bg(s6, LIGHT_BG)
    add_header(s6, "Route Optimization: Finding the Most Efficient Path", "Shortest Path Algorithm")

    # Left Card: Optimized 9-Stop Corridor Table
    add_card(s6, Inches(0.8), Inches(1.7), Inches(6.5), Inches(5.2))
    rbox = s6.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(6.1), Inches(4.7))
    rtf = rbox.text_frame
    rtf.word_wrap = True

    p = rtf.paragraphs[0]
    p.text = "Optimized Corridor: Hospital ➔ Rail Station"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = GREEN
    p.font.name = "Segoe UI"

    p_sub = rtf.add_paragraph()
    p_sub.text = "Total Distance: 5.430 km  |  Total Stops: 9  |  Computed via Pregel SSSP"
    p_sub.font.size = Pt(11.5)
    p_sub.font.bold = True
    p_sub.font.color.rgb = BLUE
    p_sub.font.name = "Segoe UI"
    p_sub.space_before = Pt(4)

    stops_route = [
        ("1. [4] Hospital de Cascais", "0.00 km", "Starting Point - Regional Medical Campus"),
        ("2. [41] Alcabideche", "0.37 km", "via Route M39_B (+0.37 km)"),
        ("3. [228] Pai do Vento", "2.17 km", "via Route M39_B (+1.81 km)"),
        ("4. [229] Casa S. Martinho", "2.55 km", "via Route M11_A (+0.37 km)"),
        ("5. [74] Cascais - Terminal", "3.49 km", "via Route M39_B (+0.94 km) - Central Interchange"),
        ("6. [75] Mercado Municipal de Cascais", "3.69 km", "via Route M22_D (+0.20 km)"),
        ("7. [122] Escola Sec. Cidadela", "4.44 km", "via Route M15_B (+0.75 km) - School Zone"),
        ("8. [123] Av. 25 Abril", "4.82 km", "via Route M09_A (+0.37 km)"),
        ("9. [6] Cascais Estação - Largo", "5.43 km", "via Route M34_A (+0.61 km) - Commuter Rail Terminal")
    ]
    for sname, scdist, sinfo in stops_route:
        p_s = rtf.add_paragraph()
        p_s.text = f"{sname}  ➔  {scdist} ({sinfo})"
        p_s.font.size = Pt(10.5)
        p_s.font.name = "Segoe UI"
        p_s.font.color.rgb = DARK_TEXT
        p_s.space_before = Pt(4)

    # Right Card: Insights
    add_card(s6, Inches(7.6), Inches(1.7), Inches(4.9), Inches(5.2))
    ibox = s6.shapes.add_textbox(Inches(7.9), Inches(1.9), Inches(4.3), Inches(4.7))
    itf = ibox.text_frame
    itf.word_wrap = True

    p = itf.paragraphs[0]
    p.text = "Engineering Insights"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = DARK_TEXT
    p.font.name = "Segoe UI"

    sp_pts = [
        ("Distance Optimization", "The Pregel algorithm iteratively relaxes edge weights to discover the absolute minimum geographic road traversal (5.430 km) across the network."),
        ("Distance vs. Journey Time", "Crucial Planning Note: The solution minimizes road distance in kilometers, not journey minutes (travel time depends on scheduled dwell times and traffic)."),
        ("Express Corridor Blueprint", "Provides municipal planners with an exact 9-stop corridor for launching dedicated express shuttle buses between the hospital and commuter rail station.")
    ]
    for stitle, sdesc in sp_pts:
        p_t = itf.add_paragraph()
        p_t.text = f"✔ {stitle}"
        p_t.font.size = Pt(12.5)
        p_t.font.bold = True
        p_t.font.color.rgb = BLUE
        p_t.font.name = "Segoe UI"
        p_t.space_before = Pt(12)

        p_d = itf.add_paragraph()
        p_d.text = sdesc
        p_d.font.size = Pt(11)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(2)

    # =========================================================================
    # SLIDE 7: In-Shell Terminal Visualizations (CLI Visualization Suite)
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    add_bg(s7, LIGHT_BG)
    add_header(s7, "In-Shell Terminal Visualizations: CLI Graph Suite", "Terminal Visualization")

    # Left: Terminal Screenshot
    term_img = "E:/Academics/Mongo/cli_images/media_1795199209784_dd12a4a4.png"
    if os.path.exists(term_img):
        add_card(s7, Inches(0.8), Inches(1.7), Inches(6.8), Inches(5.2))
        s7.shapes.add_picture(term_img, Inches(0.9), Inches(1.8), width=Inches(6.6))

    # Right: Features Card
    add_card(s7, Inches(7.8), Inches(1.7), Inches(4.7), Inches(5.2))
    vbox = s7.shapes.add_textbox(Inches(8.0), Inches(1.9), Inches(4.3), Inches(4.7))
    vtf = vbox.text_frame
    vtf.word_wrap = True

    p = vtf.paragraphs[0]
    p.text = "In-Shell Visual Suite Features"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = DARK_TEXT
    p.font.name = "Segoe UI"

    v_pts = [
        ("ASCII Degree Bar Charts", "Generates horizontal text bar charts (#) directly in Spark Shell ranking the top 10 degree hubs."),
        ("Busiest Stops by Scheduled Trips", "Aggregates edge trip volumes to compare structural connectivity against daily trip density (Hospital: 1,161 trips)."),
        ("Hub Interconnection Trees", "ASCII branch trees displaying outbound feeder routes, segment distances, and target stops for Top 3 hubs."),
        ("2D Geospatial Network Projection", "Mercator-scaled 110-column ASCII terminal map plotting all 1,083 stops (.), hubs (H), route corridor (*), start (S), and end (E).")
    ]
    for vt, vd in v_pts:
        p_h = vtf.add_paragraph()
        p_h.text = f"• {vt}"
        p_h.font.size = Pt(12)
        p_h.font.bold = True
        p_h.font.color.rgb = BLUE
        p_h.font.name = "Segoe UI"
        p_h.space_before = Pt(8)

        p_d = vtf.add_paragraph()
        p_d.text = vd
        p_d.font.size = Pt(10.5)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(1)

    # =========================================================================
    # SLIDE 8: Executive Power BI Dashboard
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    add_bg(s8, LIGHT_BG)
    add_header(s8, "Executive Power BI Analytics Dashboard", "Business Intelligence")

    pbi_img = "E:/Academics/Mongo/powerbi_dashboard.png"
    if os.path.exists(pbi_img):
        add_card(s8, Inches(0.8), Inches(1.7), Inches(7.8), Inches(5.2))
        s8.shapes.add_picture(pbi_img, Inches(0.9), Inches(1.8), width=Inches(7.6))

        add_card(s8, Inches(8.8), Inches(1.7), Inches(3.7), Inches(5.2))
        db_box = s8.shapes.add_textbox(Inches(9.0), Inches(1.9), Inches(3.3), Inches(4.7))
        dbtf = db_box.text_frame
        dbtf.word_wrap = True

        p = dbtf.paragraphs[0]
        p.text = "Executive Dashboard Elements"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = DARK_TEXT
        p.font.name = "Segoe UI"

        pbi_pts = [
            ("5 Core Executive KPIs", "Instant visibility into route distance (5.43 km), total stops (1,083), routes (162), avg distance (0.32 km), and connections (7,677)."),
            ("Hub Centrality Bar Chart", "Horizontal ranking displaying top 10 interchange hubs across the network."),
            ("Route Trip Frequencies", "Column chart identifying high-frequency transit lines versus low-density feeders."),
            ("Embedded Python Map Visual", "Geospatial coordinate plot mapping all stops and highlighting the 5.430 km SSSP corridor.")
        ]
        for pt, pd in pbi_pts:
            p_h = dbtf.add_paragraph()
            p_h.text = f"• {pt}"
            p_h.font.size = Pt(12)
            p_h.font.bold = True
            p_h.font.color.rgb = BLUE
            p_h.font.name = "Segoe UI"
            p_h.space_before = Pt(8)

            p_d = dbtf.add_paragraph()
            p_d.text = pd
            p_d.font.size = Pt(10)
            p_d.font.color.rgb = GRAY_TEXT
            p_d.font.name = "Segoe UI"
            p_d.space_before = Pt(1)

    # =========================================================================
    # SLIDE 9: Real-World Impact & Applications
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    add_bg(s9, LIGHT_BG)
    add_header(s9, "Real-World Impact & City Planning Benefits", "Practical Application")

    app_cards = [
        ("1. Smart Infrastructure Investment", "Prioritizing Budget Where It Matters",
         "Transit authorities can prioritize building high-capacity passenger shelters, digital real-time arrival displays, and EV bus fast-chargers at the top 10 hubs (led by Hospital de Cascais and Cascais Terminal).", BLUE),
        ("2. Optimized Transit Corridors", "Connecting Essential Civic Landmarks",
         "The identified 5.43 km SSSP corridor provides the exact blueprint for high-frequency direct express shuttles between the regional hospital and commuter train station, eliminating unnecessary transfers.", GREEN),
        ("3. Eliminating Route Redundancies", "Streamlining Schedules & Saving Costs",
         "By cross-referencing degree centrality with scheduled trip frequencies, planners can consolidate overlapping routes, eliminate unused bus runs, and reduce municipal fuel expenditures and emissions.", AMBER)
    ]

    for i, (atitle, asub, abody, acolor) in enumerate(app_cards):
        cx = start_x + i * (Inches(3.75) + Inches(0.22))
        add_card(s9, cx, Inches(1.8), Inches(3.75), Inches(5.0))

        abox = s9.shapes.add_textbox(cx + Inches(0.3), Inches(2.1), Inches(3.15), Inches(4.4))
        atf = abox.text_frame
        atf.word_wrap = True

        p1 = atf.paragraphs[0]
        p1.text = atitle
        p1.font.size = Pt(15)
        p1.font.bold = True
        p1.font.color.rgb = acolor
        p1.font.name = "Segoe UI"

        p2 = atf.add_paragraph()
        p2.text = asub
        p2.font.size = Pt(17)
        p2.font.bold = True
        p2.font.color.rgb = DARK_TEXT
        p2.font.name = "Segoe UI"
        p2.space_before = Pt(8)

        p3 = atf.add_paragraph()
        p3.text = abody
        p3.font.size = Pt(12)
        p3.font.color.rgb = GRAY_TEXT
        p3.font.name = "Segoe UI"
        p3.space_before = Pt(14)

    # =========================================================================
    # SLIDE 10: Conclusion & Task Completion Summary (Dark Navy)
    # =========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    add_bg(s10, NAVY)

    c_box = s10.shapes.add_textbox(Inches(1.2), Inches(1.2), Inches(10.9), Inches(5.2))
    ctf = c_box.text_frame
    ctf.word_wrap = True

    p = ctf.paragraphs[0]
    p.text = "Conclusion & 14-Task Completion Summary"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.font.name = "Segoe UI"

    summary_pts = [
        ("✔ In-Shell Environment & Big Data Ingestion (Tasks 1–4)", "Configured Spark Shell CLI; ingested 1,083 stops, 163 routes, and 185,426 schedule events."),
        ("✔ Graph Construction & Haversine Weighting (Tasks 5–8)", "Generated directed edges via Windowed lag; constructed GraphX property graph (1,083 vertices, 7,677 edges)."),
        ("✔ Centrality Hub Identification (Tasks 9–10)", "Calculated in/out/total degree; verified Hospital de Cascais (112) and Cascais Terminal (79) as primary hubs."),
        ("✔ Distributed Route Optimization (Tasks 11–12)", "Executed Pregel SSSP in :paste mode; reconstructed optimal 5.430 km corridor across 9 stops."),
        ("✔ Dual Visual Analytics & Formal Thesis (Tasks 13–14)", "Delivered Power BI dashboard, terminal in-shell ASCII visualization suite, and comprehensive thesis report.")
    ]
    for stitle, sdesc in summary_pts:
        p_item = ctf.add_paragraph()
        p_item.text = f"{stitle}: {sdesc}"
        p_item.font.size = Pt(12.5)
        p_item.font.color.rgb = RGBColor(226, 232, 240)
        p_item.font.name = "Segoe UI"
        p_item.space_before = Pt(8)

    p_qa = ctf.add_paragraph()
    p_qa.text = "Thank You! Questions & Discussion Welcome."
    p_qa.font.size = Pt(20)
    p_qa.font.bold = True
    p_qa.font.color.rgb = SKY
    p_qa.font.name = "Segoe UI"
    p_qa.space_before = Pt(22)

    out_pptx = "E:/Academics/Mongo/Bus_Route_Optimization_Presentation.pptx"
    prs.save(out_pptx)
    print(f"Presentation saved successfully to {out_pptx}!")

if __name__ == "__main__":
    create_deck()
