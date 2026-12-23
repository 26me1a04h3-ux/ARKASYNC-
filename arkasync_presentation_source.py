"""
ARKASYNC – 15-slide hackathon presentation
Source code: Python + python-pptx

Run:
    pip install python-pptx
    python arkasynс_presentation.py

Output:
    ARKASYNC_15_Slides.pptx

This recreates the content and visual style of the uploaded ARKASYNC PDF
as an editable PowerPoint. All text, tables, charts and diagrams are native
PowerPoint objects (not screenshots).
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import MSO_AUTO_SIZE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

NAVY = RGBColor(27, 45, 91)
BLUE = RGBColor(48, 91, 137)
PALE = RGBColor(231, 240, 248)
PALE2 = RGBColor(244, 247, 251)
GOLD = RGBColor(190, 145, 83)
INK = RGBColor(35, 48, 67)
GREY = RGBColor(105, 116, 130)
WHITE = RGBColor(255, 255, 255)
BORDER = RGBColor(205, 216, 226)

def add_text(slide, text, x, y, w, h, size=16, color=INK, bold=False,
             align=PP_ALIGN.LEFT, font="Aptos", margin=0.06):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return box

def add_rect(slide, x, y, w, h, fill=WHITE, line=BORDER, radius=False):
    typ = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(typ, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.color.rgb = line
    return sh

def add_card(slide, x, y, w, h, heading, body, fill=PALE):
    add_rect(slide, x, y, w, h, fill, BORDER, True)
    add_text(slide, heading.upper(), x+0.18, y+0.14, w-0.36, 0.25, 10, BLUE, True)
    add_text(slide, body, x+0.18, y+0.48, w-0.36, h-0.58, 15, INK)

def add_header(slide, section, page, title, subtitle=None):
    add_text(slide, "PAN IIT ODISHA HACKATHON 2027  •  CHALLENGE 05",
             0.5, 0.18, 7.4, 0.22, 9, GOLD, True)
    add_text(slide, section.upper(), 9.0, 0.18, 3.8, 0.22, 9, BLUE, True, PP_ALIGN.RIGHT)
    add_text(slide, title, 0.5, 0.55, 12.3, 0.55, 25, NAVY, True)
    if subtitle:
        add_text(slide, subtitle, 0.52, 1.12, 12.0, 0.35, 13, GREY)
    # footer
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(7.12), Inches(12.3), Inches(0.012))
    line.fill.solid(); line.fill.fore_color.rgb = BORDER
    line.line.fill.background()
    add_text(slide, "ARKASYNC  |  Team INNOVX  |  Rooftop Solar Adoption",
             0.52, 7.18, 9.5, 0.18, 8, GREY)
    add_text(slide, f"{page} / 15", 11.8, 7.18, 1.0, 0.18, 8, GREY, align=PP_ALIGN.RIGHT)

def add_bullets(slide, items, x, y, w, h, size=16, color=INK, gap=8):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear(); tf.word_wrap = True
    tf.margin_left = Inches(0.08); tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.05); tf.margin_bottom = Inches(0.03)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = "• " + item
        p.font.name = "Aptos"
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.space_after = Pt(gap)
    return box

def add_table(slide, data, x, y, w, h, widths=None, font_size=12):
    rows, cols = len(data), len(data[0])
    table = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h)).table
    if widths:
        for i, wi in enumerate(widths):
            table.columns[i].width = Inches(wi)
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r,c)
            cell.text = str(data[r][c])
            cell.margin_left = Inches(0.08); cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.04); cell.margin_bottom = Inches(0.03)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY if r == 0 else (PALE2 if r % 2 == 0 else WHITE)
            for p in cell.text_frame.paragraphs:
                p.font.name = "Aptos"
                p.font.size = Pt(font_size)
                p.font.bold = (r == 0 or c == 0)
                p.font.color.rgb = WHITE if r == 0 else INK
    return table

def add_flow(slide, labels, x, y, total_w, box_h=0.9):
    gap = 0.12
    bw = (total_w - gap*(len(labels)-1))/len(labels)
    for i, (head, desc) in enumerate(labels):
        xx = x + i*(bw+gap)
        add_rect(slide, xx, y, bw, box_h, PALE, BORDER, True)
        add_text(slide, head, xx+0.08, y+0.12, bw-0.16, 0.24, 12, NAVY, True, PP_ALIGN.CENTER)
        add_text(slide, desc, xx+0.08, y+0.42, bw-0.16, box_h-0.46, 9, INK, align=PP_ALIGN.CENTER)
        if i < len(labels)-1:
            add_text(slide, "→", xx+bw, y+0.27, gap, 0.3, 18, GOLD, True, PP_ALIGN.CENTER)

def new_slide(section, page, title, subtitle=None):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = PALE2
    add_header(s, section, page, title, subtitle)
    return s

# 1 – Cover
s = prs.slides.add_slide(prs.slide_layouts[6])
s.background.fill.solid(); s.background.fill.fore_color.rgb = PALE2
add_text(s, "PAN IIT ODISHA HACKATHON 2027", 0.6, 0.35, 6, 0.25, 10, GOLD, True)
add_text(s, "STAGE 1  •  CONCEPT SUBMISSION", 8.0, 0.35, 4.7, 0.25, 10, BLUE, True, PP_ALIGN.RIGHT)
add_rect(s, 0.65, 1.05, 0.95, 0.95, NAVY, NAVY, True)
add_text(s, "ARK", 0.76, 1.36, 0.73, 0.28, 20, WHITE, True, PP_ALIGN.CENTER)
add_text(s, "ARKASYNC", 1.85, 1.05, 8.5, 0.6, 34, NAVY, True)
add_text(s, "ADDRESS TO ACTIVATION  |  AI-POWERED ROOFTOP SOLAR ADOPTION",
         1.88, 1.68, 9.8, 0.35, 14, BLUE, True)
add_text(s, "CHALLENGE 05", 10.7, 1.2, 1.8, 0.5, 15, NAVY, True, PP_ALIGN.RIGHT)
add_card(s, 0.65, 2.55, 5.85, 1.15, "Problem statement",
         "Challenge 05\nRooftop Solar Adoption Acceleration Platform")
add_card(s, 6.75, 2.55, 5.9, 1.15, "Organization / team",
         "INNOVX\nTeam lead: T. Gayathri\nS.D. Sameer • S.K. Shajeena • R. Divya Sri • S. Shrihitha")
add_card(s, 0.65, 3.9, 5.85, 1.0, "Online pitch / concept",
         "ARKASYNC – a guided journey from roof suitability to solar activation and monitoring.")
add_card(s, 6.75, 3.9, 5.9, 1.0, "College / institution",
         "Ramachandra College of Engineering")
add_rect(s, 0.65, 5.25, 12.0, 1.15, NAVY, NAVY, True)
add_text(s, "SMARTER ROOFTOPS. A SOLAR-CONNECTED ODISHA.", 0.9, 5.55, 11.5, 0.35, 20, WHITE, True, PP_ALIGN.CENTER)
add_text(s, "AI-assisted feasibility • capacity planning • financial clarity • application readiness • performance insights",
         0.9, 5.98, 11.5, 0.25, 11, PALE, align=PP_ALIGN.CENTER)
add_text(s, "Prepared by T. Gayathri  |  Team INNOVX  |  Ramachandra College of Engineering",
         0.65, 7.1, 10, 0.2, 8, GREY)

# 2 – Problem statistics
s = new_slide("Problem understanding", 2, "Odisha is scaling fast, with a gap to close",
              "Installations trailed applications by about half at 31 July 2026.")
chart_data = CategoryChartData()
chart_data.categories = ["Applications", "Installations"]
chart_data.add_series("Rooftop solar", (299481, 153684))
chart = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8), Inches(1.8), Inches(6.2), Inches(4.3), chart_data).chart
chart.has_legend = False
chart.value_axis.has_major_gridlines = True
chart.value_axis.tick_labels.font.size = Pt(10)
chart.category_axis.tick_labels.font.size = Pt(11)
chart.plots[0].has_data_labels = True
chart.plots[0].data_labels.font.size = Pt(11)
add_card(s, 7.4, 1.9, 5.0, 1.5, "July baseline",
         "51.3% conversion\n1,53,684 installations against 2,99,481 applications.", WHITE)
add_card(s, 7.4, 3.65, 5.0, 1.35, "Later milestone",
         "3,07,076 installations reported on 2 December 2026.", PALE)
add_rect(s, 0.8, 6.2, 11.6, 0.48, NAVY, NAVY, True)
add_text(s, "Bhubaneswar: 6,118 household systems  •  20.78 MW sanctioned  •  ~432 empanelled vendors (Apr 2026)",
         0.95, 6.32, 11.3, 0.2, 11, WHITE, True, PP_ALIGN.CENTER)
add_text(s, "Sources: Govt. of India Lok Sabha Annexure (31 Jul 2026); Times of India (2 Dec 2026).",
         0.65, 6.83, 11.5, 0.18, 8, GREY)

# 3 – Journey gap
s = new_slide("Problem understanding", 3, "The customer journey is still fragmented",
              "Households may be interested, but reaching a commissioned system takes many steps and stakeholders.")
data = [
["Step","How it is handled now","With ARKASYNC"],
["Roof suitability","Separate site visit or guesswork","Early roof screening with a confidence flag"],
["System size","Depends on who is asked","Capacity suggestion from usage and roof area"],
["Cost and subsidy","Hard to compare","Transparent cost and aid scenarios"],
["Vendor and documents","Searched and collected separately","Vendor and document checklist"],
["Approval and meter","Coordinated across portal and DISCOM","Readiness tracker; approval stays official"],
["After installation","Performance rarely understood","Generation insights and alerts"],
]
add_table(s, data, 0.55, 1.75, 12.2, 4.55, [2.2,4.6,5.4], 11)
add_card(s, 0.6, 6.42, 12.0, 0.52, "Apartments are the hardest case",
         "Shared roofs and collective decisions make RWA projects harder; Bhubaneswar installations were reported in single digits (Apr 2026).", PALE)

# 4 – User groups
s = new_slide("Proposed solution", 4, "Who ARKASYNC is for",
              "Three user groups with different decisions to make.")
add_card(s, 0.6, 2.0, 3.9, 3.5, "Households",
         "THEIR QUESTION\nIs my roof suitable? What size do I need? What will it cost?\n\nWHAT THEY GET\nFeasibility summary, capacity suggestion, cost scenarios and checklist.")
add_card(s, 4.72, 2.0, 3.9, 3.5, "Apartments / RWAs",
         "THEIR QUESTION\nCan we use the shared roof for common-area loads? How do residents decide together?\n\nWHAT THEY GET\nShared-roof assessment, common-load sizing and collective project options.")
add_card(s, 8.85, 2.0, 3.9, 3.5, "Institutions",
         "THEIR QUESTION\nWhich buildings should go first, and what capacity fits each load?\n\nWHAT THEY GET\nRooftop project plans for schools, hospitals and public buildings.")

# 5 – Five-step journey
s = new_slide("Proposed solution", 5, "One connected journey in five steps",
              "ARKASYNC takes the user from address to activation and beyond.")
add_flow(s, [
("1  ASSESS","Address, roof and monthly usage"),
("2  DESIGN","Suitable capacity and solar estimate"),
("3  FINANCE","Cost, eligible aid and savings"),
("4  ACTIVATE","Documents, vendor and application checklist"),
("5  MONITOR","Generation, alerts and insights")
], 0.6, 2.45, 12.1, 1.6)
add_rect(s, 1.0, 5.0, 11.3, 0.95, NAVY, NAVY, True)
add_text(s, "Decision support, not a government portal", 1.2, 5.2, 10.9, 0.3, 18, WHITE, True, PP_ALIGN.CENTER)
add_text(s, "Applications and approvals remain with the authorised portal and DISCOM.",
         1.2, 5.58, 10.9, 0.22, 11, PALE, align=PP_ALIGN.CENTER)

# 6 – Estimate calculations
s = new_slide("Innovation and feasibility", 6, "How the estimate works",
              "Transparent calculations first, so users can see the assumptions behind every number.")
data = [
["Calculation","Logic"],
["Annual demand","Average monthly units × 12"],
["Size from demand","Annual demand ÷ yield per kW"],
["Size from roof","Shade-free area ÷ area per kW"],
["Suggested capacity","Lowest of demand, roof and sanctioned limits"],
["Annual generation","Capacity × yield per kW"],
]
add_table(s, data, 0.6, 1.85, 6.4, 4.35, [2.55,3.85], 12)
add_card(s, 7.35, 1.85, 5.0, 4.35, "Illustrative example",
         "A 300 unit/month home\n\nAssumed yield: 1,350 units per kW a year\nAssumed area: 10 m² per kW\nDemand: 3,600 units a year\nDemand-based size: about 2.7 kW\nRoof free area: 35 m², fits 3.5 kW\n\nSuggested: about 2.7 kW\nGeneration: about 3,600 units a year", PALE)
add_text(s, "Worked example uses assumed values for illustration only; it is not a site result. Verify yield with pvlib / verified solar data.",
         0.65, 6.65, 12, 0.22, 8, GREY)

# 7 – Subsidy
s = new_slide("Proposed solution", 7, "Subsidy clarity: central plus Odisha support",
              "Eligible residential households can receive up to ₹1.38 lakh in combined support.")
cd = CategoryChartData()
cd.categories = ["1 kW", "2 kW", "3 kW and above"]
cd.add_series("Central (PM Surya Ghar)", (30000,60000,78000))
cd.add_series("Odisha state", (25000,50000,60000))
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.7), Inches(1.8), Inches(6.5), Inches(4.35), cd).chart
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.value_axis.has_major_gridlines = True
ch.plots[0].has_data_labels = True
add_card(s, 7.55, 1.9, 4.8, 1.45, "Total support",
         "₹55,000 → ₹1,38,000\n1 kW: ₹55,000 • 2 kW: ₹1,10,000 • 3 kW+: ₹1,38,000", WHITE)
add_card(s, 7.55, 3.65, 4.8, 1.75, "Policy update • 18 Dec 2026",
         "New applications paused. MNRE paused fresh applications after active ones, including state allocations, reached one crore.", PALE)
add_rect(s, 0.75, 6.28, 11.8, 0.48, NAVY, NAVY, True)
add_text(s, "ARKASYNC: show current scheme status, never promise subsidy, and keep users application-ready.",
         0.9, 6.4, 11.5, 0.2, 11, WHITE, True, PP_ALIGN.CENTER)

# 8 – Activate and monitor
s = new_slide("Proposed solution", 8, "From plan to a performing system",
              "Support continues through activation and after installation.")
add_card(s, 0.8, 2.0, 5.65, 3.7, "Activate",
         "1. Readiness checklist: electricity bill, ID, roof and bank details\n\n2. Vendor discovery from empanelled lists\n\n3. Status tracker: apply, approve, install, inspect, net meter\n\n4. Clear next action at every stage")
add_card(s, 6.85, 2.0, 5.65, 3.7, "Monitor",
         "1. Actual against expected generation\n\n2. Alerts when output drops\n\n3. Prompts for cleaning, shading or inverter checks\n\n4. Savings view built from bills and tariffs")
add_text(s, "Live inverter and smart-meter data come later, only with access and user consent.",
         0.8, 6.3, 11.8, 0.25, 10, GREY, True, PP_ALIGN.CENTER)

# 9 – Intelligence layers
s = new_slide("Innovation and feasibility", 9, "What is new: five intelligence layers",
              "One platform connects checks that are usually done separately.")
layers = [
("L1  GIS rooftop review","Screens roof area and shade, with a confidence flag on each result."),
("L2  AI-assisted capacity planning","Matches system size to usage, roof space and limits."),
("L3  Financial clarity","Puts cost, eligible aid and savings scenarios side by side."),
("L4  Adoption tracking","Shows where each user is and where they are dropping off."),
("L5  Community and grid readiness","Highlights shared-roof opportunities and local grid considerations.")
]
for i,(h,b) in enumerate(layers):
    yy=1.75+i*0.92
    add_rect(s,0.8,yy,11.7,0.72,WHITE,BORDER,True)
    add_text(s,h,1.05,yy+0.12,3.4,0.25,13,NAVY,True)
    add_text(s,b,4.5,yy+0.12,7.65,0.35,12,INK)

# 10 – Architecture
s = new_slide("Innovation and feasibility", 10, "Technology architecture",
              "A lean stack for the MVP, with integrations added only when authorised.")
add_flow(s, [
("USER LAYER","React web app\nAddress, bill, roof inputs"),
("SERVICE LAYER","Python / FastAPI\nCapacity, cost, subsidy"),
("INTELLIGENCE","pvlib + OpenCV\nYield and roof screening"),
("DATA LAYER","PostgreSQL + PostGIS\nUsers, sites, assumptions"),
("OUTPUT","PDF reports\nSummary and checklist")
], 0.55, 2.05, 12.2, 1.8)
add_rect(s,0.85,4.65,11.65,1.2,PALE,BORDER,True)
add_text(s,"FUTURE INTEGRATIONS",1.1,4.85,2.5,0.25,11,BLUE,True)
add_text(s,"OSDI GIS layers • vendor directory • DISCOM workflow • smart-meter and inverter APIs\nEach one only with access, consent and validation.",
         3.5,4.82,8.5,0.65,13,INK)
add_text(s,"Existing ecosystem: OSDI / ORSAC GIS • TPCODL and other DISCOMs • OREDA • empanelled vendors • OERC DRES framework.",
         0.75,6.25,11.9,0.35,9,GREY)

# 11 – Risk
s = new_slide("Innovation and feasibility", 11, "Validation plan and risk management",
              "Pilot, compare and correct before scaling.")
data = [
["Risk","How we handle it","How we check it"],
["Inaccurate roof or yield estimate","Show assumptions and confidence level","Compare with site assessment"],
["Savings overstated","Scenarios, never guarantees","Compare with actual bills"],
["Subsidy or policy changes","Dated rules and visible scheme status","Review official notices"],
["Approval delays","Keep DISCOM approval as official step","Track stage-wise time"],
["Data privacy","Consent, minimum data, access control","Security review"],
["Integration not available","MVP works with user and public inputs","Staged integration tests"],
]
add_table(s,data,0.55,1.8,12.2,4.65,[3.2,4.4,4.6],10)
add_rect(s,0.8,6.55,11.7,0.42,PALE,BORDER,True)
add_text(s,"Pilot test: household and apartment cases, with installer feedback",
         1.0,6.65,11.3,0.18,11,NAVY,True,PP_ALIGN.CENTER)

# 12 – Impact and roadmap
s = new_slide("Potential impact", 12, "Impact and roadmap",
              "Targets will be set after the pilot establishes a baseline.")
add_card(s,0.7,1.85,3.8,1.35,"Money","Savings per user per year\nValidate with tariffs and bills",WHITE)
add_card(s,4.75,1.85,3.8,1.35,"Energy","MWh generated per year\nValidate with system size and yield",WHITE)
add_card(s,8.8,1.85,3.8,1.35,"Time","Hours saved per user\nFirst assessment to application-ready plan",WHITE)
add_flow(s,[
("NOW","Working prototype\nAssess, design, estimate, report"),
("PILOT","Bhubaneswar\nTest homes and apartments"),
("SCALE","Odisha\nVendor and DISCOM workflows; GIS"),
("FUTURE","Energy intelligence\nStorage, EV and grid insights")
],0.7,4.0,11.9,1.45)
add_text(s,"Intended impact: Make solar adoption simpler, make apartment projects visible and make energy data more useful.",
         0.8,6.25,11.8,0.35,13,NAVY,True,PP_ALIGN.CENTER)

# 13 – Business case
s = new_slide("Feasibility and impact", 13, "Business case and viability",
              "Prove customer value in the pilot, then build partnerships for scale.")
add_card(s,0.6,1.65,3.9,1.55,"Who pays","Households, RWAs and institutions for planning support; installers for qualified leads.")
add_card(s,4.72,1.65,3.9,1.55,"Revenue","Free basic assessment, paid detailed reports, apartment packages, verified referrals (subject to policy).")
add_card(s,8.85,1.65,3.9,1.55,"MVP cost","Build lean first. Hosting, GIS data, security and integrations costed after pilot scope.")
data = [
["Cost / revenue item","Pilot","Year 1","Year 2","Year 3"],
["Build and validation","TBD","TBD","TBD","TBD"],
["Hosting and data","TBD","TBD","TBD","TBD"],
["Revenue / partnerships","TBD","TBD","TBD","TBD"],
]
add_table(s,data,0.65,3.65,7.6,2.2,[3.0,1.15,1.15,1.15,1.15],10)
add_card(s,8.55,3.65,3.9,2.2,"Metrics to establish",
         "Customer acquisition cost\nAverage revenue per user\nPayback period\nGross margin after partner terms",PALE)
add_text(s,"Amounts are not yet estimated; they will be set from pilot pricing, cost and partner data.",
         0.7,6.35,11.8,0.2,9,GREY)

# 14 – At a glance
s = new_slide("Project overview", 14, "ARKASYNC at a glance",
              "An AI-assisted platform that guides a rooftop solar user from first question to a performing system.")
add_card(s,0.55,1.75,3.9,2.35,"What the user gives",
         "Address and location\nMonthly electricity units or bill\nRoof area and shading details\nUser type: home, RWA or institution")
add_card(s,4.72,1.75,3.9,2.35,"What ARKASYNC does",
         "Screens roof suitability\nSuggests a system capacity\nBuilds cost, subsidy and savings scenarios\nTracks readiness and performance")
add_card(s,8.88,1.75,3.9,2.35,"What the user gets",
         "Feasibility summary with confidence level\nRecommended size and estimated generation\nDocument and vendor checklist\nClear next action and PDF report")
add_card(s,0.65,4.45,5.85,1.65,"Example journey – a household in Bhubaneswar",
         "Enters address and usage, sees a suggested size and cost after eligible aid, collects documents, follows approval stages and later checks generation.",WHITE)
add_card(s,6.8,4.45,5.85,1.65,"Why it matters",
         "One clear path and honest numbers. Less confusion for users, better visibility for apartment projects and better-prepared applications.",WHITE)

# 15 – Thank you
s = prs.slides.add_slide(prs.slide_layouts[6])
s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
add_text(s,"PAN IIT ODISHA HACKATHON 2027  •  CHALLENGE 05",0.7,0.45,11.9,0.25,10,PALE,True,PP_ALIGN.CENTER)
add_text(s,"Thank you",1.0,2.1,11.3,0.8,36,WHITE,True,PP_ALIGN.CENTER)
add_text(s,"We are grateful to the jury and organisers for your time and for considering\nARKASYNC. We look forward to your questions and feedback.",
         1.2,3.05,10.9,0.8,18,PALE,False,PP_ALIGN.CENTER)
add_text(s,"Smarter rooftops. A solar-connected Odisha.",1.2,4.55,10.9,0.35,17,GOLD,True,PP_ALIGN.CENTER)
add_text(s,"Team INNOVX\nT. Gayathri (Team Lead) • S.D. Sameer • S.K. Shajeena\nR. Divya Sri • S. Shrihitha\nRamachandra College of Engineering",
         1.2,5.35,10.9,1.0,12,WHITE,False,PP_ALIGN.CENTER)

prs.save("ARKASYNC_15_Slides.pptx")
print("Created ARKASYNC_15_Slides.pptx")
