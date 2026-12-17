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
    BLUE = RGBColor(37, 99, 235)         # #2563EB (Tech Blue)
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
        cat_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.35))
        tf_c = cat_box.text_frame
        tf_c.word_wrap = True
        p_c = tf_c.paragraphs[0]
        p_c.text = category.upper()
        p_c.font.size = Pt(11)
        p_c.font.bold = True
        p_c.font.color.rgb = BLUE
        p_c.font.name = "Segoe UI"

        t_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.72), Inches(11.5), Inches(0.75))
        tf_t = t_box.text_frame
        tf_t.word_wrap = True
        p_t = tf_t.paragraphs[0]
        p_t.text = title_text
        p_t.font.size = Pt(23)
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

    # Accent decorative bar
    acc = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(1.2), Inches(0.12), Inches(4.8))
    acc.fill.solid()
    acc.fill.fore_color.rgb = SKY
    acc.line.fill.background()

    t_box = s1.shapes.add_textbox(Inches(1.5), Inches(1.1), Inches(10.5), Inches(4.9))
    tf = t_box.text_frame
    tf.word_wrap = True

    p0 = tf.paragraphs[0]
    p0.text = "PROJECT PRESENTATION | ACADEMIC SESSION 2026–2027 | INT315"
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
    p2.text = "A Data-Driven Network Analysis & Visualization Pipeline for Urban Public Transit\nExecuted in Apache Spark Shell with Scala GraphX & Dual Power BI / CLI Visualizations"
    p2.font.size = Pt(14)
    p2.font.color.rgb = RGBColor(203, 213, 225)
    p2.font.name = "Segoe UI"
    p2.space_before = Pt(14)

    p3 = tf.add_paragraph()
    p3.text = (
        "Submitted by: Prakhar Mehrotra (Reg No: 12311654) | B.Tech Computer Science & Engineering\n"
        "Under the Guidance of: Dr. Rajinder Vir (Assistant Professor, UID: 31551)\n"
        "Lovely School of Computer Science & Engineering, Lovely Professional University"
    )
    p3.font.size = Pt(12.5)
    p3.font.color.rgb = RGBColor(148, 163, 184)
    p3.font.name = "Segoe UI"
    p3.space_before = Pt(28)

    # =========================================================================
    # SLIDE 2: The Challenge (Urban Transit Challenges & Motivation)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    add_bg(s2, LIGHT_BG)
    add_header(s2, "Urban Transit Challenges & Project Motivation", "The Challenge")

    # Left Card: The Dilemma
    add_card(s2, Inches(0.8), Inches(1.65), Inches(5.6), Inches(5.3))
    pbox = s2.shapes.add_textbox(Inches(1.1), Inches(1.85), Inches(5.0), Inches(4.8))
    ptf = pbox.text_frame
    ptf.word_wrap = True

    p = ptf.paragraphs[0]
    p.text = "The Modern Transit Dilemma"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = RGBColor(225, 29, 72)
    p.font.name = "Segoe UI"

    challenges = [
        ("Growing Urban Commutes", "Rapidly expanding cities face heavy traffic congestion, passenger delays, and overcrowded transfer points."),
        ("Static, Isolated Schedules", "Traditional bus schedules are stored in flat tables, making it difficult to see how routes interconnect across the entire city network."),
        ("Resource Misallocation", "Without network insights, cities struggle to know where to build larger shelters, add bus lanes, or launch direct express routes.")
    ]
    for ctitle, cdesc in challenges:
        p_t = ptf.add_paragraph()
        p_t.text = f"• {ctitle}"
        p_t.font.size = Pt(13)
        p_t.font.bold = True
        p_t.font.color.rgb = DARK_TEXT
        p_t.font.name = "Segoe UI"
        p_t.space_before = Pt(14)

        p_d = ptf.add_paragraph()
        p_d.text = cdesc
        p_d.font.size = Pt(11.5)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(2)

    # Right Card: The Solution
    add_card(s2, Inches(6.8), Inches(1.65), Inches(5.7), Inches(5.3))
    sbox = s2.shapes.add_textbox(Inches(7.1), Inches(1.85), Inches(5.1), Inches(4.8))
    stf = sbox.text_frame
    stf.word_wrap = True

    p = stf.paragraphs[0]
    p.text = "Our Big Data Graph Solution"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = GREEN
    p.font.name = "Segoe UI"

    solutions = [
        ("Network Graph Modeling", "Transform flat timetable records into an interactive directed graph of bus stops and physical road connections."),
        ("Identify Central Hubs", "Discover the most critical interchange hubs where the highest volume of bus routes converge using degree centrality."),
        ("Find Optimal Corridors", "Compute distance-minimized routes between key civic landmarks like regional hospitals and train terminals via Pregel SSSP."),
        ("Dual Executive Visualization", "Deliver a clean Power BI dashboard and a native in-shell terminal ASCII visualization suite for instant transit decision-making.")
    ]
    for stitle, sdesc in solutions:
        p_t = stf.add_paragraph()
        p_t.text = f"✔ {stitle}"
        p_t.font.size = Pt(13)
        p_t.font.bold = True
        p_t.font.color.rgb = DARK_TEXT
        p_t.font.name = "Segoe UI"
        p_t.space_before = Pt(10)

        p_d = stf.add_paragraph()
        p_d.text = sdesc
        p_d.font.size = Pt(11)
        p_d.font.color.rgb = GRAY_TEXT
        p_d.font.name = "Segoe UI"
        p_d.space_before = Pt(2)

    # =========================================================================
    # SLIDE 3: Data Foundation (Cascais GTFS)
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    add_bg(s3, LIGHT_BG)
    add_header(s3, "Real-World Transit Dataset: Cascais, Portugal", "Data Foundation")

    s3_sub = s3.shapes.add_textbox(Inches(0.8), Inches(1.4), Inches(11.5), Inches(0.4))
    s3_sub.text_frame.paragraphs[0].text = "Standardized General Transit Feed Specification (GTFS) from Cascais Próxima, obtained via the open-access Mobility Database."
    s3_sub.text_frame.paragraphs[0].font.size = Pt(13)
    s3_sub.text_frame.paragraphs[0].font.color.rgb = GRAY_TEXT
    s3_sub.text_frame.paragraphs[0].font.name = "Segoe UI"

    stats = [
        ("1,083", "TOTAL BUS STOPS", "Physical street stops with precise GPS latitude & longitude coordinates", BLUE),
        ("163", "TRANSIT ROUTES", "162 active transit lines serving urban, coastal, and suburban corridors", GREEN),
        ("6,049", "SCHEDULED TRIPS", "Individual bus journeys operating across daily schedules", AMBER),
        ("185,426", "STOP TIMETABLE EVENTS", "Chronological stop arrival, departure, and sequence records", SKY)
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

    add_card(s3, Inches(0.8), Inches(5.8), Inches(11.7), Inches(1.1), bg_color=WHITE)
    cbox = s3.shapes.add_textbox(Inches(1.0), Inches(5.9), Inches(11.3), Inches(0.9))
    ctf = cbox.text_frame
    ctf.word_wrap = True
    p = ctf.paragraphs[0]
    p.text = "Relational Ingestion Pipeline in Apache Spark Shell:"
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = BLUE
    p.font.name = "Segoe UI"
    p2 = ctf.add_paragraph()
    p2.text = "GTFS text files (stops.txt, routes.txt, trips.txt, stop_times.txt) were ingested directly into Spark Shell DataFrames. Relational linkages map physical stops to chronological journeys, enabling automated graph edge generation."
    p2.font.size = Pt(11)
    p2.font.color.rgb = DARK_TEXT
    p2.font.name = "Segoe UI"

    # =========================================================================
    # SLIDE 4: Simple Intuition (Transforming Schedules into a Graph)
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    add_bg(s4, LIGHT_BG)
    add_header(s4, "The Approach: Transforming Schedules into a Graph", "Simple Intuition")

    steps_data = [
        ("Step 1: Nodes (Vertices)", "Every Bus Stop = A Node",
         "Each of the 1,083 physical bus stops is assigned a unique digital ID (0 to 1,082) along with its GPS coordinates and official stop name.\n\n"
         "Example: Node 4 = 'Hospital de Cascais'\nNode 74 = 'Cascais - Terminal'\nNode 6 = 'Cascais Estação - Largo'",
         "Result: 1,083 Graph Vertices", BLUE),
        ("Step 2: Links (Directed Edges)", "Consecutive Stops = One-Way Arrows",
         "Using Windowed chronological lag in Spark Shell, whenever a bus trip travels directly from Stop A to Stop B, a directed arrow is created.\n\n"
         "This accurately captures real-world traffic directionality and prevents invalid bidirectional assumptions.",
         "Result: 7,677 One-Way Transit Links", GREEN),
        ("Step 3: Edge Distances", "Earth Curve Distance (Haversine)",
         "Physical road segment distances are computed using spherical trigonometry (Haversine formula), giving the true geographic displacement in kilometers.\n\n"
         "Weighted graph enables true distance-based optimization across all 6,049 trips.",
         "Result: Average Spacing = 0.32 km", AMBER)
    ]

    p_w = Inches(3.75)
    p_gap = Inches(0.22)
    for i, (stitle, ssub, sbody, sres, scolor) in enumerate(steps_data):
        px = start_x + i * (p_w + p_gap)
        add_card(s4, px, Inches(1.75), p_w, Inches(5.2))

        box = s4.shapes.add_textbox(px + Inches(0.25), Inches(1.95), p_w - Inches(0.5), Inches(4.7))
        tf = box.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = stitle
        p1.font.size = Pt(15)
        p1.font.bold = True
        p1.font.color.rgb = scolor
        p1.font.name = "Segoe UI"

        p2 = tf.add_paragraph()
        p2.text = ssub
        p2.font.size = Pt(13)
        p2.font.bold = True
        p2.font.color.rgb = DARK_TEXT
        p2.font.name = "Segoe UI"
        p2.space_before = Pt(4)

        p3 = tf.add_paragraph()
        p3.text = sbody
        p3.font.size = Pt(11)
        p3.font.color.rgb = GRAY_TEXT
        p3.font.name = "Segoe UI"
        p3.space_before = Pt(10)

        p4 = tf.add_paragraph()
        p4.text = sres
        p4.font.size = Pt(11.5)
        p4.font.bold = True
        p4.font.color.rgb = scolor
        p4.font.name = "Segoe UI"
        p4.space_before = Pt(14)

    # =========================================================================
    # SLIDE 5: Network Connectivity (Identifying Critical Hubs)
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    add_bg(s5, LIGHT_BG)
    add_header(s5, "Identifying Critical Hubs: Degree Centrality", "Network Connectivity")

    add_card(s5, Inches(0.8), Inches(1.65), Inches(6.0), Inches(5.3))
    tbox = s5.shapes.add_textbox(Inches(1.0), Inches(1.85), Inches(5.6), Inches(4.8))
    ttf = tbox.text_frame
    ttf.word_wrap = True

    p = ttf.paragraphs[0]
    p.text = "Top 5 Most Connected Transit Hubs"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = BLUE
    p.font.name = "Segoe UI"

    hubs = [
        ("1. Hospital de Cascais", "112 Total Connections", "Primary regional medical campus; major radial bus hub (ID: 4)"),
        ("2. Cascais - Terminal", "79 Total Connections", "Main urban interchange connecting to Lisbon commuter rail (ID: 74)"),
        ("3. Rua Eng. António Castelo Branco", "70 Total Connections", "High-density residential and commercial transfer hub (ID: 121)"),
        ("4. Praceta Maria Lamas", "69 Total Connections", "Major residential neighborhood distribution junction (ID: 164)"),
        ("5. Bombeiros", "68 Total Connections", "Central municipal civic station interchange (ID: 51)")
    ]
    for hname, hconn, hdesc in hubs:
        p_h = ttf.add_paragraph()
        p_h.text = f"{hname}  —  {hconn}"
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

    add_card(s5, Inches(7.1), Inches(1.65), Inches(5.4), Inches(5.3))
    cbox = s5.shapes.add_textbox(Inches(7.4), Inches(1.85), Inches(4.8), Inches(4.8))
    ctf = cbox.text_frame
    ctf.word_wrap = True

    p = ctf.paragraphs[0]
    p.text = "Key Concept Explained Simply"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = AMBER
    p.font.name = "Segoe UI"

    p2 = ctf.add_paragraph()
    p2.text = "Connectivity vs. Passenger Crowding"
    p2.font.size = Pt(14)
    p2.font.bold = True
    p2.font.color.rgb = DARK_TEXT
    p2.font.name = "Segoe UI"
    p2.space_before = Pt(8)

    pts = [
        ("Structural Network Capacity", "Degree Centrality counts the number of bus routes passing through a stop (its topological convergence)."),
        ("Not Platform Crowding", "It does NOT mean the platform is overcrowded with people! Actual passenger boarding requires ticketing or smartcard data."),
        ("Value for City Planners", "High-connectivity stops are the best places to build larger shelters, add real-time digital screens, and install electric bus chargers.")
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
    # SLIDE 6: Route Optimization (Shortest Path Algorithm)
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    add_bg(s6, LIGHT_BG)
    add_header(s6, "Route Optimization: Finding the Most Efficient Path", "Shortest Path Algorithm")

    add_card(s6, Inches(0.8), Inches(1.65), Inches(6.5), Inches(5.3))
    rbox = s6.shapes.add_textbox(Inches(1.0), Inches(1.85), Inches(6.1), Inches(4.8))
    rtf = rbox.text_frame
    rtf.word_wrap = True

    p = rtf.paragraphs[0]
    p.text = "Optimized Corridor: Hospital ➔ Train Terminal"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = GREEN
    p.font.name = "Segoe UI"

    p_sub = rtf.add_paragraph()
    p_sub.text = "Total Distance: 5.430 km  |  Total Stops: 9 Stops  |  Pregel SSSP"
    p_sub.font.size = Pt(11.5)
    p_sub.font.bold = True
    p_sub.font.color.rgb = BLUE
    p_sub.font.name = "Segoe UI"
    p_sub.space_before = Pt(4)

    stops_route = [
        ("1. Hospital de Cascais", "0.00 km", "Starting Point - Regional Medical Campus"),
        ("2. Alcabideche", "0.37 km", "via Route M39_B (+0.37 km)"),
        ("3. Pai do Vento", "2.17 km", "via Route M39_B (+1.81 km)"),
        ("4. Casa S. Martinho", "2.55 km", "via Route M11_A (+0.37 km)"),
        ("5. Cascais - Terminal", "3.49 km", "via Route M39_B (+0.94 km) - Major Rail-Bus Interchange"),
        ("6. Mercado Municipal de Cascais", "3.69 km", "via Route M22_D (+0.20 km)"),
        ("7. Escola Sec. Cidadela", "4.44 km", "via Route M15_B (+0.75 km) - Educational Zone"),
        ("8. Av. 25 Abril", "4.82 km", "via Route M09_A (+0.37 km)"),
        ("9. Cascais Estação - Largo", "5.43 km", "Destination - Commuter Rail Terminal (via Route M34_A)")
    ]
    for sname, scdist, sinfo in stops_route:
        p_s = rtf.add_paragraph()
        p_s.text = f"{sname}  ➔  {scdist} ({sinfo})"
        p_s.font.size = Pt(10.5)
        p_s.font.name = "Segoe UI"
        p_s.font.color.rgb = DARK_TEXT
        p_s.space_before = Pt(4)

    add_card(s6, Inches(7.6), Inches(1.65), Inches(4.9), Inches(5.3))
    ibox = s6.shapes.add_textbox(Inches(7.9), Inches(1.85), Inches(4.3), Inches(4.8))
    itf = ibox.text_frame
    itf.word_wrap = True

    p = itf.paragraphs[0]
    p.text = "Why This Matters"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = DARK_TEXT
    p.font.name = "Segoe UI"

    sp_pts = [
        ("Distance Optimization", "The algorithm finds the shortest road path (5.43 km) to save vehicle fuel and municipal operational costs."),
        ("Distance vs. Time", "Note: This minimizes physical kilometers, not necessarily travel minutes (travel time depends on traffic signals and dwell times)."),
        ("Express Shuttles Blueprint", "Provides the exact 9-stop corridor for the city to launch dedicated hospital-to-station express buses, eliminating transfers.")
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
    # SLIDE 7: Business Intelligence (Executive Power BI Analytics Dashboard)
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    add_bg(s7, LIGHT_BG)
    add_header(s7, "Executive Power BI Analytics Dashboard", "Business Intelligence")

    pbi_img = "E:/Academics/Mongo/powerbi_dashboard.png"
    if os.path.exists(pbi_img):
        add_card(s7, Inches(0.8), Inches(1.65), Inches(7.8), Inches(5.3))
        s7.shapes.add_picture(pbi_img, Inches(0.9), Inches(1.75), width=Inches(7.6))

        add_card(s7, Inches(8.8), Inches(1.65), Inches(3.7), Inches(5.3))
        db_box = s7.shapes.add_textbox(Inches(9.0), Inches(1.85), Inches(3.3), Inches(4.8))
        dbtf = db_box.text_frame
        dbtf.word_wrap = True

        p = dbtf.paragraphs[0]
        p.text = "Key Dashboard Features"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = DARK_TEXT
        p.font.name = "Segoe UI"

        pbi_pts = [
            ("5 Executive KPIs", "Instant visibility into route distance (5.43 km), stops (1,083), active routes (162), avg distance (0.32 km), and connections (7,677)."),
            ("Hub Rankings", "Visual bar chart of degree centrality across the top 10 bus stops."),
            ("Route Trip Volumes", "Identifies the highest-frequency transit lines across the city."),
            ("Stop Sequence Table", "Interactive matrix showing each stop and cumulative distance.")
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
    # SLIDE 8: Practical Application (Real-World Impact & City Planning Benefits)
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    add_bg(s8, LIGHT_BG)
    add_header(s8, "Real-World Impact & City Planning Benefits", "Practical Application")

    app_cards = [
        ("1. Smart Infrastructure Investment", "Prioritizing Budget Where It Matters",
         "Transit authorities can prioritize building high-capacity passenger shelters, digital arrival displays, and EV bus chargers at the top 10 hubs (led by Hospital de Cascais and Cascais Terminal).", BLUE),
        ("2. Optimized Transit Corridors", "Connecting Essential Civic Landmarks",
         "The identified 5.43 km corridor provides the blueprint for high-frequency express shuttles between the regional hospital and the commuter train station, reducing transfers.", GREEN),
        ("3. Eliminating Route Redundancies", "Streamlining Schedules & Saving Costs",
         "By analyzing connections and trip frequencies, planners can consolidate overlapping routes, eliminate unused bus runs, and reduce municipal fuel expenditures.", AMBER)
    ]

    for i, (atitle, asub, abody, acolor) in enumerate(app_cards):
        cx = start_x + i * (Inches(3.75) + Inches(0.22))
        add_card(s8, cx, Inches(1.75), Inches(3.75), Inches(5.1))

        abox = s8.shapes.add_textbox(cx + Inches(0.3), Inches(2.05), Inches(3.15), Inches(4.5))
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
    # SLIDE 9: Conclusion & Deliverables Summary (Dark Navy)
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    add_bg(s9, NAVY)

    c_box = s9.shapes.add_textbox(Inches(1.2), Inches(1.2), Inches(10.9), Inches(5.2))
    ctf = c_box.text_frame
    ctf.word_wrap = True

    p = ctf.paragraphs[0]
    p.text = "Conclusion & Deliverables Summary"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.font.name = "Segoe UI"

    summary_pts = [
        ("✔ Distributed Big Data Ingestion", "Successfully loaded 1,083 stops and 185,426 schedule events into Apache Spark Shell."),
        ("✔ Full Graph Construction", "Modeled the entire city transit network with 1,083 vertices and 7,677 directed connections."),
        ("✔ Hub Identification (Degree Centrality)", "Discovered Hospital de Cascais (112 connections) and Cascais Terminal (79) as top hubs."),
        ("✔ Route Optimization (Shortest Path)", "Calculated the optimal 5.430 km route across 9 stops from the Hospital to the Rail Station via Pregel SSSP."),
        ("✔ Interactive Power BI & CLI Visuals", "Delivered an executive Power BI dashboard and in-shell terminal ASCII visualization suite.")
    ]
    for stitle, sdesc in summary_pts:
        p_item = ctf.add_paragraph()
        p_item.text = f"{stitle}: {sdesc}"
        p_item.font.size = Pt(13)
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
