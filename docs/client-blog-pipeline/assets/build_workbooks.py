"""
Builds the two workbooks: one for the client, one for the operator's engine.

Everything above the CLIENT DATA marker is reusable. Replace the three tables
below it — WEEKS, SEO and LINKS — with the topic set for the new client, and the
constant S with their site URL.

Upload both .xlsx files to Drive and open each with Google Sheets to convert.
Paste the client workbook's ID into the engine workbook's Control tab.
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule

# ─────────────────────────── CLIENT DATA — replace for each project
S = "https://www.example.com"

NAVY = PatternFill("solid", fgColor="1F4E79")
HEADF = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BASE = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
SMALL = Font(name="Arial", size=9, color="666666")
TITLE = Font(name="Arial", size=14, bold=True, color="1F4E79")
H2 = Font(name="Arial", size=11, bold=True, color="1F4E79")
INPUT = PatternFill("solid", fgColor="FFF9E0")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
TOP = Alignment(vertical="top")

WEEKS = [
    ("Wk 1", "2026-09-08", "Snow Load and Roof Framing: What to Check Before Winter",
     "roof snow load Massachusetts", "Homeowners, property managers", 1300),
    ("Wk 2", "2026-09-15", "What a Home Inspection Won't Tell You About a Foundation",
     "pre-purchase foundation inspection Boston", "Buyers under agreement", 1300),
    ("Wk 3", "2026-09-22", "Removing a Load-Bearing Wall in a Boston Triple-Decker",
     "load bearing wall removal Boston", "Owners, contractors", 1300),
    ("Wk 4", "2026-09-29", "Basement Lowering and Underpinning in Cambridge and Somerville",
     "basement underpinning Cambridge MA", "Owners converting basements", 1300),
    ("Wk 5", "2026-10-06", "Freeze-Thaw: How New England Winters Work on a Foundation",
     "freeze thaw foundation damage New England", "Homeowners", 1200),
    ("Wk 6", "2026-10-13", "Adding Solar to an Older Roof: The Structural Review",
     "solar panel roof structural assessment Massachusetts", "Owners with solar quotes", 1200),
    ("Wk 7", "2026-10-20", "Structural Maintenance for Self-Storage Facilities",
     "self storage facility structural inspection", "Storage owners, operators", 1600),
    ("Wk 8", "2026-10-27", "When an Insurance Claim Needs a Forensic Structural Engineer",
     "forensic structural engineer insurance claim Massachusetts", "Attorneys, adjusters", 1500),
    ("Wk 9", "2026-11-03", "Sagging Floors: Why Sistering Joists Is Not Always the Answer",
     "sagging floor joist repair Boston", "Owners of pre-war homes", 1200),
    ("Wk 10", "2026-11-10", "Chimney Lean, Cracking, and Separation in Older Homes",
     "leaning chimney structural repair Massachusetts", "Homeowners", 1200),
    ("Wk 11", "2026-11-17", "Structural Compliance for Schools and Healthcare Facilities",
     "structural assessment school healthcare facility Massachusetts", "Facility managers", 1600),
    ("Wk 12", "2026-11-24", "Bulging Brick: Reading Masonry Wall Movement",
     "bulging brick wall structural Boston", "Building owners, managers", 1300),
]

SEO = [
 ("Roof Snow Load Massachusetts: What to Check Before Winter",
  "Massachusetts roofs are framed for heavy snow, but renovations and age change what they carry. Learn the warning signs and when to call an engineer.",
  "roof-snow-load-framing-massachusetts", "Article"),
 ("Pre-Purchase Foundation Inspection in Boston: What to Know",
  "A home inspection finds the crack. A structural engineer determines if it is still moving, what caused it, and what the repair will actually require.",
  "pre-purchase-foundation-inspection-boston", "Article + FAQPage"),
 ("Load-Bearing Wall Removal in a Boston Triple-Decker Home",
  "Opening a wall in a triple-decker means carrying load from the roof to a new footing. Here is what the design, shoring, and permitting involve.",
  "load-bearing-wall-removal-boston-triple-decker", "Article + FAQPage"),
 ("Basement Underpinning in Cambridge and Somerville, MA",
  "Lowering a basement floor means underpinning the foundation in stages. Here is the process, where the risk sits, and what the design has to address.",
  "basement-lowering-underpinning-cambridge-somerville", "Article"),
 ("Freeze-Thaw Foundation Damage in New England Explained",
  "Repeated freezing and thawing is a leading driver of foundation damage here. Here is the mechanism, the signs that matter, and what to do about it.",
  "freeze-thaw-foundation-damage-new-england", "Article"),
 ("Solar Panel Structural Assessment for Older MA Roofs",
  "Solar arrays add dead load and uplift to roofs framed decades earlier. Learn when a structural assessment is required and what the engineer checks.",
  "solar-roof-structural-assessment-massachusetts", "Article + FAQPage"),
 ("Self-Storage Facility Structural Inspection and Upkeep",
  "Self-storage buildings see loading conditions most commercial structures never do. Here is what owners should be inspecting, and on what interval.",
  "self-storage-facility-structural-inspection", "Article"),
 ("Forensic Structural Engineer for Insurance Claims in MA",
  "Disputed property damage claims usually turn on cause. Learn what a forensic structural engineer establishes, and when it pays to bring one in.",
  "forensic-structural-engineer-insurance-claims", "Article + FAQPage"),
 ("Sagging Floors in Older Boston Homes: Diagnosis First",
  "A sagging floor has a cause, and sistering joists only addresses some of them. Learn how the condition is diagnosed and which repairs actually fit.",
  "sagging-floor-joist-repair-boston", "Article"),
 ("Leaning Chimney in a Massachusetts Home: What It Means",
  "A chimney pulling away from the house points to a cause below it. Learn what the movement indicates, how it is assessed, and what repair follows.",
  "leaning-chimney-structural-massachusetts", "Article"),
 ("Structural Assessments for Schools and Healthcare in MA",
  "Institutional buildings carry compliance obligations private buildings do not. Here is what facility managers and building committees should assess.",
  "structural-assessment-institutional-buildings-massachusetts", "Article"),
 ("Bulging Brick Walls in Older Boston Buildings Explained",
  "Bowing, bulging, and stepped cracking each point to a different mechanism. Learn how masonry movement is diagnosed before anyone specifies a repair.",
  "bulging-brick-masonry-wall-movement-boston", "Article + FAQPage"),
]

LINKS = [
 ("Wk 1","structural inspection","/residential-commercial-structural-inspection","Service page"),
 ("Wk 1","reinforcement design","/foundation-reinforcement-services","Service page"),
 ("Wk 1","swaying during high winds","/surfzone-blog/house-swaying-high-wind","Existing post"),
 ("Wk 1","mechanical fasteners in wood framing","/surfzone-blog/the-critical-role-of-mechanical-fasteners-in-wood-frame-construction","Existing post"),
 ("Wk 2","structural inspection services","/residential-commercial-structural-inspection","Service page"),
 ("Wk 2","foundation reinforcement design","/foundation-reinforcement-services","Service page"),
 ("Wk 2","why a free contractor opinion can cost you","/surfzone-blog/confused-by-contractor-opinions","Existing post"),
 ("Wk 2","preconstruction inspection","/surfzone-blog/preconstruction-structural-inspection-why-its-the-smartest-step-before-next-door-construction","Existing post"),
 ("Wk 2","get in touch","/contact-us","Conversion"),
 ("Wk 3","structural design and analysis","/structural-design-analysis","Service page"),
 ("Wk 3","construction administration","/construction-project-management","Service page"),
 ("Wk 3","architect or engineer first","/surfzone-blog/architects-vs-structural-engineers-boston","Existing post"),
 ("Wk 3","ADU conversions in Massachusetts","/surfzone-blog/adus-massachusetts-structural-engineering","Existing post"),
 ("Wk 3","Malden beam project","/malden-beam-project","Portfolio"),
 ("Wk 4","foundation reinforcement","/foundation-reinforcement-services","Service page"),
 ("Wk 4","Cambridge basement upgrade","/portfolio/residential/cambridge-basement-upgrade","Portfolio"),
 ("Wk 4","ADUs in Massachusetts","/surfzone-blog/adus-massachusetts-structural-engineering","Existing post"),
 ("Wk 5","structural inspection","/residential-commercial-structural-inspection","Service page"),
 ("Wk 5","foundation reinforcement design","/surfzone-blog/understanding-foundation-reinforcement-design","Existing post"),
 ("Wk 5","stormwater management","/surfzone-blog/stormwater-management-massachusetts","Existing post"),
 ("Wk 6","structural design and analysis","/structural-design-analysis","Service page"),
 ("Wk 6","commercial and industrial retrofits","/surfzone-blog/commercial-and-industrial-structural-design-in-massachusetts-strength-restoration-and-adaptation","Existing post"),
 ("Wk 6","relevant codes","/relevantcodes","Reference"),
 ("Wk 7","self storage portfolio","/portfolio/self-storage-facilities","Portfolio"),
 ("Wk 7","structural inspection services","/residential-commercial-structural-inspection","Service page"),
 ("Wk 7","construction and project management","/construction-project-management","Service page"),
 ("Wk 8","forensic engineering","/forensic-engineering","Service page"),
 ("Wk 8","expert opinion services","/expert-opinion","Service page"),
 ("Wk 8","preconstruction inspection","/surfzone-blog/preconstruction-structural-inspection-why-its-the-smartest-step-before-next-door-construction","Existing post"),
 ("Wk 9","structural inspection","/residential-commercial-structural-inspection","Service page"),
 ("Wk 9","confused by a contractor's opinion","/surfzone-blog/confused-by-contractor-opinions","Existing post"),
 ("Wk 9","insect damage and framing","/surfzone-blog/how-insect-damage-threatens-structural-integrityand-why-timely-inspections-matter","Existing post"),
 ("Wk 10","structural inspection","/residential-commercial-structural-inspection","Service page"),
 ("Wk 10","foundation reinforcement","/foundation-reinforcement-services","Service page"),
 ("Wk 10","facade and parapet recertification","/surfzone-blog/massachusetts-facade-amp-parapet-inspection-and-recertification","Existing post"),
 ("Wk 11","healthcare and educational portfolio","/portfolio/healthcare-and-educational-facilities","Portfolio"),
 ("Wk 11","historic homes and worship spaces","/surfzone-blog/structural-inspections-historic-homes-boston","Existing post"),
 ("Wk 11","structural inspection services","/residential-commercial-structural-inspection","Service page"),
 ("Wk 12","facade and parapet inspection","/surfzone-blog/massachusetts-facade-amp-parapet-inspection-and-recertification","Existing post"),
 ("Wk 12","forensic engineering","/forensic-engineering","Service page"),
 ("Wk 12","building envelope guide","/surfzone-blog/building-envelope","Existing post"),
]


def header(ws, row, col0, labels, widths=None):
    for i, h in enumerate(labels):
        c = ws.cell(row=row, column=col0 + i, value=h)
        c.fill = NAVY; c.font = HEADF; c.alignment = WRAP; c.border = BOX


# ══════════════════════════════════════════════════ CLIENT WORKBOOK
wb = Workbook()

# ---- Start here -------------------------------------------------
ws = wb.active
ws.title = "Start here"
ws.sheet_view.showGridLines = False
ws.column_dimensions["B"].width = 108

lines = [
    ("Welcome — here is the whole job in five minutes", "title"),
    ("", None),
    ("Every week, one blog article is written for the SurfZone site and put in front of you.", "body"),
    ("Your job is to read it, fix anything that sounds wrong, and approve it.", "body"),
    ("", None),
    ("Nothing else on this sheet needs your attention.", "note"),
    ("", None),

    ("What happens each week", "h"),
    ("Thursday morning you get an email saying an article is ready.", "body"),
    ("It takes most people about half an hour.", "body"),
    ("", None),

    ("Step 1 — Read it", "h"),
    ("Go to the Articles tab. Find the week. Click the link in the “Read it” column.", "body"),
    ("The article opens as a Google Doc.", "body"),
    ("", None),

    ("Step 2 — Fix or comment", "h"),
    ("If something is wrong and you know the fix, just type it in the document. It saves itself.", "body"),
    ("If you would rather we rewrite a part, go to the Notes tab, add a row, and set Status to Open.", "body"),
    ("Write your comment first, then set it to Open.", "note"),
    ("", None),

    ("Step 3 — Look for [VERIFY: ...]", "h"),
    ("Sometimes you will see something like [VERIFY: typical repair cost] in the text.", "body"),
    ("That means the writer deliberately left a number or a technical claim blank because", "body"),
    ("nobody could confirm it. Ask the engineer, then type the real answer in its place.", "body"),
    ("Do not publish an article that still has [VERIFY: ...] in it.", "warn"),
    ("", None),

    ("Step 4 — Approve", "h"),
    ("On the Articles tab, in that week's row:", "body"),
    ("   ·  set “Engineer approved” to Yes — only after the engineer has checked the technical claims", "body"),
    ("   ·  set “Status” to Approved", "body"),
    ("That is it. We take it from there.", "body"),
    ("", None),

    ("Step 5 — After it goes live", "h"),
    ("Once the article is on the website, come back and set Status to Published.", "body"),
    ("", None),

    ("A few things worth knowing", "h"),
    ("Yellow cells are the ones you fill in. Everything else fills itself in.", "body"),
    ("If you mark something Approved before the engineer has signed off, it will bounce back.", "body"),
    ("That is on purpose.", "body"),
    ("On Mondays you get a short email listing anything still waiting on you.", "body"),
    ("", None),

    ("Stuck?", "h"),
    ("Reply to any of the emails and ask. There is no way to break anything from this sheet.", "body"),
]
r = 2
for text, kind in lines:
    c = ws.cell(row=r, column=2, value=text)
    c.font = {"title": TITLE, "h": H2, "note": SMALL,
              "warn": Font(name="Arial", size=10, bold=True, color="96382F")}.get(kind, BASE)
    c.alignment = WRAP
    ws.row_dimensions[r].height = 22 if kind in ("title", "h") else 16
    r += 1

# ---- Articles ---------------------------------------------------
ws = wb.create_sheet("Articles")
ws.sheet_view.showGridLines = False
ws["B2"] = "Articles"; ws["B2"].font = TITLE
ws["B3"] = "Click the link to read. Set the two yellow columns when you are done. Nothing else needs touching."
ws["B3"].font = SMALL

header(ws, 5, 2, ["Week", "Publish date", "Article", "Read it", "Status",
                  "Engineer approved", "Notes waiting"])

STATUSES = "Not ready yet,Ready to read,Changes requested,Approved,Published"
dv_status = DataValidation(type="list", formula1='"%s"' % STATUSES, allow_blank=True)
dv_yn = DataValidation(type="list", formula1='"No,Yes"', allow_blank=True)
ws.add_data_validation(dv_status); ws.add_data_validation(dv_yn)

for j, (wk, date, title, kw, reader, target) in enumerate(WEEKS):
    r = 6 + j
    for i, v in enumerate([wk, date, title], start=2):
        c = ws.cell(row=r, column=i, value=v); c.font = BASE; c.border = BOX; c.alignment = WRAP
    ws.cell(row=r, column=5, value="").border = BOX                  # link, filled by the engine
    for col in (6, 7):
        c = ws.cell(row=r, column=col); c.fill = INPUT; c.border = BOX; c.font = BASE
    ws.cell(row=r, column=6, value="Not ready yet")
    ws.cell(row=r, column=7, value="No")
    c = ws.cell(row=r, column=8,
        value=f'=COUNTIFS(Notes!$B$6:$B$300,$B{r},Notes!$F$6:$F$300,"Open")')
    c.font = BASE; c.border = BOX; c.alignment = TOP
    ws.row_dimensions[r].height = 30

dv_status.add("F6:F17"); dv_yn.add("G6:G17")

for k, v in {"B": 8, "C": 13, "D": 54, "E": 34, "F": 19, "G": 18, "H": 14}.items():
    ws.column_dimensions[k].width = v

ws.conditional_formatting.add("B6:H17",
    FormulaRule(formula=['$F6="Ready to read"'], fill=PatternFill("solid", fgColor="FFF4D6")))
ws.conditional_formatting.add("B6:H17",
    FormulaRule(formula=['$F6="Approved"'], fill=PatternFill("solid", fgColor="E7F2EC")))
ws.conditional_formatting.add("B6:H17",
    FormulaRule(formula=['$F6="Published"'], fill=PatternFill("solid", fgColor="DDE8F2")))
ws.conditional_formatting.add("B6:H17",
    FormulaRule(formula=['$F6="Changes requested"'], fill=PatternFill("solid", fgColor="FBEDEB")))

ws["J5"] = "Waiting on you"; ws["J5"].font = BOLD
ws["J6"] = "Ready to read"; ws["J6"].font = BASE
ws["K6"] = '=COUNTIF($F$6:$F$17,"Ready to read")'; ws["K6"].font = BOLD
ws["J7"] = "Approved"; ws["J7"].font = BASE
ws["K7"] = '=COUNTIF($F$6:$F$17,"Approved")'; ws["K7"].font = BASE
ws["J8"] = "Published"; ws["J8"].font = BASE
ws["K8"] = '=COUNTIF($F$6:$F$17,"Published")'; ws["K8"].font = BASE
ws.column_dimensions["J"].width = 18
ws.column_dimensions["K"].width = 7

# ---- Notes ------------------------------------------------------
ws = wb.create_sheet("Notes")
ws.sheet_view.showGridLines = False
ws["B2"] = "Notes"; ws["B2"].font = TITLE
ws["B3"] = "Want something rewritten? Add a row. Write the comment first, then set Status to Open."
ws["B3"].font = SMALL

header(ws, 5, 2, ["Week", "Date", "Your name", "What should change", "Status", "What we did"])

dv_open = DataValidation(type="list", formula1='"Open,Done"', allow_blank=True)
dv_wk = DataValidation(type="list",
    formula1='"Wk 1,Wk 2,Wk 3,Wk 4,Wk 5,Wk 6,Wk 7,Wk 8,Wk 9,Wk 10,Wk 11,Wk 12"', allow_blank=True)
ws.add_data_validation(dv_open); ws.add_data_validation(dv_wk)
dv_open.add("F6:F300"); dv_wk.add("B6:B300")

for r in range(6, 60):
    for i in range(2, 8):
        c = ws.cell(row=r, column=i)
        c.border = BOX; c.font = BASE; c.alignment = WRAP
        if i < 7:
            c.fill = INPUT

ws.conditional_formatting.add("B6:G59",
    FormulaRule(formula=['$F6="Done"'], fill=PatternFill("solid", fgColor="E7F2EC")))

for k, v in {"B": 9, "C": 13, "D": 18, "E": 66, "F": 12, "G": 44}.items():
    ws.column_dimensions[k].width = v

wb.save("/mnt/user-data/outputs/SurfZone-Content-Review-CLIENT.xlsx")

# ══════════════════════════════════════════════════ ENGINE WORKBOOK
wb = Workbook()

# ---- Control ----------------------------------------------------
ws = wb.active
ws.title = "Control"
ws.sheet_view.showGridLines = False
ws.column_dimensions["B"].width = 30
ws.column_dimensions["C"].width = 78

ws["B2"] = "Pipeline Engine"; ws["B2"].font = TITLE
ws["B3"] = "This workbook runs the pipeline. The client never sees it."
ws["B3"].font = SMALL

ws["B5"] = "Setting"; ws["B5"].fill = NAVY; ws["B5"].font = HEADF
ws["C5"] = "Value"; ws["C5"].fill = NAVY; ws["C5"].font = HEADF

settings = [
    ("Client sheet ID", "paste the ID from the client sheet URL"),
    ("Client sheet name", "SurfZone Engineering — Content Review"),
    ("Site", S),
    ("Phone", "(617) 299-0722"),
    ("Author byline", "Farzam Maleki, P.E."),
]
for j, (k, v) in enumerate(settings):
    r = 6 + j
    ws.cell(row=r, column=2, value=k).font = BASE
    c = ws.cell(row=r, column=3, value=v)
    c.font = BASE; c.fill = INPUT; c.border = BOX
    ws.cell(row=r, column=2).border = BOX

ws["B13"] = "Setup"; ws["B13"].font = H2
setup = [
    "1.  Paste the client sheet ID above, from its URL between /d/ and /edit.",
    "2.  Extensions ▸ Apps Script — paste the engine script, save.",
    "3.  Script Properties: PROVIDER, GEMINI_API_KEY or ANTHROPIC_API_KEY,",
    "     REVIEWER_EMAIL (the client contact), TEAM_EMAIL (you).",
    "4.  Run installTriggers(), then linkClientSheet() to check the connection.",
    "5.  Share the CLIENT sheet with the contact as Editor. Never share this one.",
]
for j, line in enumerate(setup):
    c = ws.cell(row=14 + j, column=2, value=line)
    c.font = BASE; c.alignment = WRAP
    ws.merge_cells(start_row=14 + j, start_column=2, end_row=14 + j, end_column=3)

ws["B22"] = "Why two workbooks"; ws["B22"].font = H2
for j, line in enumerate([
        "An editor on a spreadsheet can open Apps Script and read the API key, and can unhide",
        "any sheet. Keeping the engine here means the client sees only their own work: the",
        "article, its status, and their notes. Everything else stays on this side."]):
    c = ws.cell(row=23 + j, column=2, value=line)
    c.font = SMALL; c.alignment = WRAP
    ws.merge_cells(start_row=23 + j, start_column=2, end_row=23 + j, end_column=3)

# ---- Topics -----------------------------------------------------
ws = wb.create_sheet("Topics")
ws.sheet_view.showGridLines = False
ws["B2"] = "Topics"; ws["B2"].font = TITLE
ws["B3"] = "The master list. Engine status lives here; the client sees a simplified version."
ws["B3"].font = SMALL

header(ws, 5, 2, ["Week", "Publish date", "Working title", "Primary keyword", "Reader",
                  "Word target", "Engine status", "Draft doc", "Last score"])

ENGINE_STATUS = "Brief only,Draft ready,In review,Changes requested,Approved,Published"
dv_e = DataValidation(type="list", formula1='"%s"' % ENGINE_STATUS, allow_blank=True)
ws.add_data_validation(dv_e)

for j, row in enumerate(WEEKS):
    r = 6 + j
    for i, v in enumerate(row, start=2):
        c = ws.cell(row=r, column=i, value=v); c.font = BASE; c.border = BOX; c.alignment = WRAP
    ws.cell(row=r, column=8, value="Brief only").fill = INPUT
    ws.cell(row=r, column=8).font = BASE; ws.cell(row=r, column=8).border = BOX
    for col in (9, 10):
        ws.cell(row=r, column=col).border = BOX
        ws.cell(row=r, column=col).font = BASE
    ws.row_dimensions[r].height = 30
dv_e.add("H6:H17")

for k, v in {"B": 8, "C": 13, "D": 48, "E": 34, "F": 24, "G": 11, "H": 16, "I": 40, "J": 11}.items():
    ws.column_dimensions[k].width = v

ws["L5"] = "Progress"; ws["L5"].font = BOLD
for j, lab in enumerate(ENGINE_STATUS.split(",")):
    r = 6 + j
    ws.cell(row=r, column=12, value=lab).font = BASE
    ws.cell(row=r, column=13, value=f'=COUNTIF($H$6:$H$17,L{r})').font = BASE
ws.column_dimensions["L"].width = 20
ws.column_dimensions["M"].width = 7

# ---- SEO Fields -------------------------------------------------
ws = wb.create_sheet("SEO Fields")
ws.sheet_view.showGridLines = False
ws["B2"] = "SEO Fields"; ws["B2"].font = TITLE
ws["B3"] = "Title tag 50–60 characters, meta description 120–160. The Check columns watch the length."
ws["B3"].font = SMALL
header(ws, 5, 2, ["Week", "Title tag", "Len", "Check", "Meta description", "Len", "Check",
                  "URL slug", "Schema"])

for j, (t, m, slug, schema) in enumerate(SEO):
    r = 6 + j
    ws.cell(row=r, column=2, value=WEEKS[j][0]).font = BASE
    for col, val in ((3, t), (6, m), (9, slug)):
        c = ws.cell(row=r, column=col, value=val)
        c.font = BASE; c.fill = INPUT; c.border = BOX; c.alignment = WRAP
    ws.cell(row=r, column=10, value=schema).font = BASE
    ws.cell(row=r, column=4, value=f"=LEN(C{r})").font = BASE
    ws.cell(row=r, column=5,
        value=f'=IF(LEN(C{r})=0,"",IF(LEN(C{r})>60,"Too long",IF(LEN(C{r})<50,"Short","OK")))').font = BASE
    ws.cell(row=r, column=7, value=f"=LEN(F{r})").font = BASE
    ws.cell(row=r, column=8,
        value=f'=IF(LEN(F{r})=0,"",IF(LEN(F{r})>160,"Too long",IF(LEN(F{r})<120,"Short","OK")))').font = BASE
    for col in (2, 4, 5, 7, 8, 10):
        ws.cell(row=r, column=col).border = BOX
    ws.row_dimensions[r].height = 42

for k, v in {"B": 8, "C": 52, "D": 6, "E": 11, "F": 62, "G": 6, "H": 11, "I": 44, "J": 18}.items():
    ws.column_dimensions[k].width = v
ok = PatternFill("solid", fgColor="E7F2EC"); bad = PatternFill("solid", fgColor="FBEDEB")
for rng in ("E6:E17", "H6:H17"):
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], fill=ok))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Too long"'], fill=bad))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Short"'],
        fill=PatternFill("solid", fgColor="FFF4D6")))

# ---- Internal Links ---------------------------------------------
ws = wb.create_sheet("Internal Links")
ws.sheet_view.showGridLines = False
ws["B2"] = "Internal Links"; ws["B2"].font = TITLE
ws["B3"] = "Anchor text and destination for every link the writer must place."
ws["B3"].font = SMALL
header(ws, 5, 2, ["Week", "Anchor text", "Destination URL", "Type"])
for j, (wk, anchor, path, kind) in enumerate(LINKS):
    r = 6 + j
    for i, v in enumerate([wk, anchor, S + path, kind], start=2):
        c = ws.cell(row=r, column=i, value=v); c.font = BASE; c.border = BOX; c.alignment = WRAP
for k, v in {"B": 8, "C": 40, "D": 88, "E": 15}.items():
    ws.column_dimensions[k].width = v

wb.save("/mnt/user-data/outputs/SurfZone-Pipeline-ENGINE.xlsx")
print("saved both")
