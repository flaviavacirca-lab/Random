"""
Batesville Consumer Journey Executive Dashboard
Built from Consumer Survey (N=2,006) + Customer Survey (N=803) + Conjoint Analysis
"""

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# ── Brand Colors ──────────────────────────────────────────────────────────────
NAVY      = "1B3A5C"
MED_BLUE  = "2C5F8A"
LT_BLUE   = "D6E8F5"
GOLD      = "C4962A"
TEAL      = "1A7A8A"
DK_GRAY   = "3A3A3A"
LT_GRAY   = "F4F4F4"
WHITE     = "FFFFFF"
GREEN     = "1E6B3C"
LT_GREEN  = "D4EDDA"
ORANGE    = "C4622D"
LT_ORANGE = "FAE5DB"
RED       = "B22222"
LT_RED    = "FADADD"
LT_GOLD   = "FFF3CD"
LT_TEAL   = "D0EEF0"
PURPLE    = "6B3F8C"
LT_PURPLE = "EEE0F5"
DARK_GREEN= "2E7D52"
DARK_GOLD = "A67C00"

# ── Helpers ───────────────────────────────────────────────────────────────────

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def F(size=10, bold=False, color=DK_GRAY, italic=False):
    return Font(name="Arial", size=size, bold=bold, color=color, italic=italic)

def A(h="left", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def side(color="CCCCCC", style="thin"):
    return Side(border_style=style, color=color)

def no_side():
    return Side(border_style=None)

def all_border(color="CCCCCC"):
    s = side(color)
    return Border(left=s, right=s, top=s, bottom=s)

def bottom_border(color="CCCCCC"):
    return Border(bottom=side(color))

def cell(ws, row, col, value="", bg=None, tc=DK_GRAY, bold=False, sz=10,
         h="left", v="center", wrap=True, italic=False, border=None,
         mc=None, mr=None, num_fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    if bg:
        c.fill = fill(bg)
    c.font = F(sz, bold, tc, italic)
    c.alignment = A(h, v, wrap)
    if border:
        c.border = border
    if mc:
        er = mr if mr else row
        ws.merge_cells(start_row=row, start_column=col, end_row=er, end_column=mc)
    if num_fmt:
        c.number_format = num_fmt
    return c

def rh(ws, row, height):
    ws.row_dimensions[row].height = height

def cw(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def no_grid(ws):
    ws.sheet_view.showGridLines = False

def freeze(ws, ref="A3"):
    ws.freeze_panes = ref

def tab_color(ws, hex_color):
    ws.sheet_properties.tabColor = hex_color

def fill_row(ws, row, col_start, col_end, bg, height=None):
    for c in range(col_start, col_end + 1):
        ws.cell(row=row, column=c).fill = fill(bg)
    if height:
        rh(ws, row, height)

def header_banner(ws, row_start, title, subtitle, cols_end, bg=NAVY,
                  title_sz=15, sub_sz=9):
    """Draw a 3-row header banner: spacer / title / subtitle / accent line."""
    fill_row(ws, row_start,     1, cols_end, bg, 5)
    fill_row(ws, row_start + 1, 1, cols_end, bg, 30)
    fill_row(ws, row_start + 2, 1, cols_end, bg, 20)
    fill_row(ws, row_start + 3, 1, cols_end, bg, 6)
    cell(ws, row_start + 1, 2, title,
         bg=bg, tc=WHITE, bold=True, sz=title_sz, v="center", mc=cols_end - 1)
    cell(ws, row_start + 2, 2, subtitle,
         bg=bg, tc=LT_BLUE, sz=sub_sz, v="center", mc=cols_end - 1)


# ═════════════════════════════════════════════════════════════════════════════
# TAB 1 — OVERVIEW
# ═════════════════════════════════════════════════════════════════════════════

ws1 = wb.active
ws1.title = "Overview"
tab_color(ws1, NAVY)
no_grid(ws1)

# Columns: A=margin, B–I=content (8 cols × 16.5), J=margin
cw(ws1, [1.5, 16.5, 16.5, 16.5, 16.5, 16.5, 16.5, 16.5, 16.5, 1.5])

# ── Header ───────────────────────────────────────────────────────────────────
header_banner(ws1, 1,
    "BATESVILLE  |  Consumer Purchase Journey — Executive Overview",
    "Consumer Survey  N=2,006  ·  Customer Survey (FH / Crematory / Cemetery)  N=803  ·  Conjoint Analysis  ·  Workstream 2 + 3",
    10)

# ── Terminology Box ───────────────────────────────────────────────────────────
R = 6
fill_row(ws1, R, 1, 10, LT_BLUE, 6)
R += 1
fill_row(ws1, R, 1, 10, LT_BLUE, 22)
cell(ws1, R, 2, "NOTE ON TERMINOLOGY",
     bg=LT_BLUE, tc=NAVY, bold=True, sz=11, mc=9)
R += 1
fill_row(ws1, R, 1, 10, LT_BLUE, 32)
cell(ws1, R, 2,
     '"Consumers" — families and individuals planning end-of-life arrangements  ·  Consumer Survey N=2,006  ·  '
     'Six quota groups (B–G): At-Need Burial (B), Pre-Need Burial for Other (C), Pre-Need Burial Self-Plan (D), '
     'At-Need Cremation (E), Pre-Need Cremation for Other (F), Pre-Need Cremation Self-Plan (G)',
     bg=LT_BLUE, tc=NAVY, sz=9, mc=9, wrap=True)
R += 1
fill_row(ws1, R, 1, 10, LT_BLUE, 28)
cell(ws1, R, 2,
     '"Customers" — businesses that purchase Batesville products  ·  Funeral Homes N=595  ·  '
     'Crematories N=107  ·  Cemeteries N=101  ·  Total Customer Survey N=803',
     bg=LT_BLUE, tc=NAVY, sz=9, mc=9, wrap=True)
R += 1
fill_row(ws1, R, 1, 10, LT_BLUE, 22)
cell(ws1, R, 2,
     '◆  Direct-to-Consumer opportunity    ⬡  Through-Funeral-Home opportunity',
     bg=LT_BLUE, tc=NAVY, bold=True, sz=10, mc=9)
R += 1
fill_row(ws1, R, 1, 10, WHITE, 8)
R += 1

# ── KPI Section Label ─────────────────────────────────────────────────────────
fill_row(ws1, R, 1, 10, WHITE, 4)
R += 1
fill_row(ws1, R, 1, 10, WHITE, 22)
cell(ws1, R, 2, "KEY PERFORMANCE INDICATORS",
     bg=WHITE, tc=NAVY, bold=True, sz=12, mc=9)
R += 1
fill_row(ws1, R, 1, 10, WHITE, 4)
R += 1

# ── KPI Boxes — 4 columns, each 2 cols wide, 3 rows: stat / description / source
kpis = [
    ("83%",  "of consumer deathcare purchases remain within the Funeral Home ecosystem",                          "B1a, Slide 51",      MED_BLUE),
    ("62%",  "of funeral homes guide families' product & brand selection decisions",                              "C4, Slide 67",       TEAL),
    ("45%",  "At-Need consumers report difficulty managing arrangements  vs. 8% for pre-need planners",          "WS3 VOC Slide 9",    ORANGE),
    ("40%",  "of funeral homes expect to buy MORE from Batesville in the next 3 years — highest of any supplier","E3, Slide commentary",GREEN),
]

kpi_start_cols = [2, 4, 6, 8]
KPI_STAT_ROW  = R
KPI_DESC_ROW  = R + 1
KPI_SRC_ROW   = R + 2

rh(ws1, KPI_STAT_ROW,  46)
rh(ws1, KPI_DESC_ROW,  36)
rh(ws1, KPI_SRC_ROW,   20)

for i, (stat, desc, src, bg) in enumerate(kpis):
    sc = kpi_start_cols[i]
    # Fill both sub-columns
    for r2 in [KPI_STAT_ROW, KPI_DESC_ROW, KPI_SRC_ROW]:
        for c2 in [sc, sc + 1]:
            ws1.cell(row=r2, column=c2).fill = fill(bg)
    # Stat
    ws1.merge_cells(start_row=KPI_STAT_ROW, start_column=sc,
                    end_row=KPI_STAT_ROW, end_column=sc + 1)
    c2 = ws1.cell(row=KPI_STAT_ROW, column=sc)
    c2.value = stat
    c2.fill = fill(bg)
    c2.font = Font(name="Arial", size=40, bold=True, color=WHITE)
    c2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    # Description
    ws1.merge_cells(start_row=KPI_DESC_ROW, start_column=sc,
                    end_row=KPI_DESC_ROW, end_column=sc + 1)
    c3 = ws1.cell(row=KPI_DESC_ROW, column=sc)
    c3.value = desc
    c3.fill = fill(bg)
    c3.font = Font(name="Arial", size=9, bold=False, color=WHITE)
    c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # Source
    ws1.merge_cells(start_row=KPI_SRC_ROW, start_column=sc,
                    end_row=KPI_SRC_ROW, end_column=sc + 1)
    c4 = ws1.cell(row=KPI_SRC_ROW, column=sc)
    c4.value = src
    c4.fill = fill(bg)
    c4.font = Font(name="Arial", size=8, italic=True, color=WHITE)
    c4.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)

R += 3
fill_row(ws1, R, 1, 10, WHITE, 8)
R += 1

# ── Journey Timeline Label ────────────────────────────────────────────────────
fill_row(ws1, R, 1, 10, WHITE, 22)
cell(ws1, R, 2, "SIX-STAGE CONSUMER PURCHASE JOURNEY",
     bg=WHITE, tc=NAVY, bold=True, sz=12, mc=9)
R += 1
fill_row(ws1, R, 1, 10, WHITE, 4)
R += 1

# ── Stage Tiles: 6 stages across 8 content columns — split roughly as 1-1-1-1-1-1 wide
# Use: cols 2,3 | cols 3,4? -- no, let's do each stage = 1 col + one col gap
# Better: pair each stage = 1 col, all 6 in cols 2–7, col 8-9 are blank/spacer
# With 16.5-wide columns, each stage tile is 16.5 units wide — fine for text

stage_info = [
    ("STAGE 1", "TRIGGER /\nCONTEXT",
     "Death occurs or planning decision made. At-Need: reactive, crisis-driven, time-pressured. "
     "Pre-Need Self-Plan: deliberate, legacy-focused, higher-spend.\n\n"
     "45% At-Need difficulty vs. 8% pre-need — the starkest gap in the journey.",
     MED_BLUE, LT_BLUE),
    ("STAGE 2", "ORIENTATION &\nINFO SEEKING",
     "Families seek guidance on options, costs, and process. FH professionals rated most helpful "
     "(avg 4.26–4.39/5). 35%+ of cremation self-planners use search/AI tools before FH contact.",
     TEAL, LT_TEAL),
    ("STAGE 3", "EVALUATION &\nTRADEOFFS",
     "Consumers consider ≤4 caskets and decide within 24 hours. Material (26.6%), Price (16.1%), "
     "Finish (14.3%) drive preference. Critical $2,500 price cliff across all segments.",
     NAVY, LT_BLUE),
    ("STAGE 4", "DECISION &\nPURCHASE",
     "FH dominant: 51% caskets, 45% cremation containers purchased in-FH. Next-day delivery is "
     "#1 FH requirement (MaxDiff 444). Burial ~$12K total; Cremation ~$6K.",
     DARK_GREEN, LT_GREEN),
    ("STAGE 5", "EXECUTION &\nCOORDINATION",
     "Legal/admin is top frustration for burial pre-need (55%). Handling arrangements is top "
     "frustration for cremation groups (48%). No single support source dominates all tasks.",
     DARK_GOLD, LT_GOLD),
    ("STAGE 6", "POST-SERVICE\nREFLECTION",
     "Memorialization deferred under budget pressure, then revisited at anniversaries/holidays. "
     "Amazon/Etsy capture post-service volume. FH largely exits the relationship. "
     "Uncontested territory for Batesville.",
     PURPLE, LT_PURPLE),
]

STAGE_HDR_ROWS = 3
STAGE_DESC_ROWS = 6
stage_col_start = 2

for i, (stage_lbl, stage_name, desc, dark, light) in enumerate(stage_info):
    col = stage_col_start + i
    # Header section (dark bg)
    for r2 in range(R, R + STAGE_HDR_ROWS):
        ws1.cell(row=r2, column=col).fill = fill(dark)
    ws1.merge_cells(start_row=R, start_column=col,
                    end_row=R + STAGE_HDR_ROWS - 1, end_column=col)
    c2 = ws1.cell(row=R, column=col)
    c2.value = f"{stage_lbl}\n{stage_name}"
    c2.fill = fill(dark)
    c2.font = Font(name="Arial", size=9, bold=True, color=WHITE)
    c2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # Description section (light bg)
    for r2 in range(R + STAGE_HDR_ROWS, R + STAGE_HDR_ROWS + STAGE_DESC_ROWS):
        ws1.cell(row=r2, column=col).fill = fill(light)
    ws1.merge_cells(start_row=R + STAGE_HDR_ROWS, start_column=col,
                    end_row=R + STAGE_HDR_ROWS + STAGE_DESC_ROWS - 1, end_column=col)
    c3 = ws1.cell(row=R + STAGE_HDR_ROWS, column=col)
    c3.value = desc
    c3.fill = fill(light)
    c3.font = Font(name="Arial", size=8, color=DK_GRAY)
    c3.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

# Cols 8-9 for stage section: use a gentle fill
for r2 in range(R, R + STAGE_HDR_ROWS + STAGE_DESC_ROWS):
    for c2 in [8, 9]:
        ws1.cell(row=r2, column=c2).fill = fill(LT_GRAY)

for r2 in range(R, R + STAGE_HDR_ROWS):
    rh(ws1, r2, 18)
for r2 in range(R + STAGE_HDR_ROWS, R + STAGE_HDR_ROWS + STAGE_DESC_ROWS):
    rh(ws1, r2, 15)

R += STAGE_HDR_ROWS + STAGE_DESC_ROWS
fill_row(ws1, R, 1, 10, WHITE, 8)
R += 1

# ── Strategic Opportunity Summary ─────────────────────────────────────────────
fill_row(ws1, R, 1, 10, GREEN, 24)
cell(ws1, R, 2, "STRATEGIC OPPORTUNITY SUMMARY",
     bg=GREEN, tc=WHITE, bold=True, sz=12, mc=9)
R += 1
fill_row(ws1, R, 1, 10, WHITE, 4)
R += 1

opps = [
    ("◆ + ⬡  THE FUNERAL HOME IS THE CHANNEL",
     "74% of FHs are current Batesville purchasers. 62% guide consumer brand selection. "
     "Batesville's primary lever is FH enablement — every dollar in FH investment is a dollar in consumer reach. "
     "NPS +20 and satisfaction 7.8/10 are the competitive moat."),
    ("◆  PRE-NEED IS THE STRUCTURAL GROWTH MARKET",
     "At-Need consumers report 45% difficulty; self-planners report 8%. FHs cite declining volume and list "
     "pre-need tools as top offset (E2a). 40% of Batesville FHs expect to buy more — highest of any supplier. "
     "Batesville has a direct role in shifting consumers from reactive to planned."),
    ("⬡  PRICE & DELIVERY DOMINATE FH BUYING",
     "Price (24.5%) + delivery (22.1%) = 47% of the FH purchase decision. Next-day delivery is the #1 FH offer "
     "element (MaxDiff 444). Batesville's distribution infrastructure is a structural competitive asset, not just "
     "an operational function. Utilities go negative after 3 days."),
    ("⬡  PERSONALIZATION IS A PROVEN DIFFERENTIATOR",
     "Batesville statistically outperforms Matthews on personalization (one of only 4 statistically significant "
     "attributes). 80%+ of FHs influence casket personalization for families. "
     "This is a retention driver and a premium-pricing enabler — not just a product feature."),
    ("◆  POST-SERVICE IS UNCONTESTED TERRITORY",
     "Amazon/Etsy capture post-service memorialization volume without FH or Batesville involvement. FH exits after "
     "service. Batesville's stationery leadership (Slide 29) creates a foundation for expansion into keepsakes, "
     "digital memorials, and anniversary re-engagement — a currently unoccupied leadership position."),
]

for heading, body in opps:
    fill_row(ws1, R, 1, 10, LT_GREEN, 20)
    cell(ws1, R, 2, heading, bg=LT_GREEN, tc=GREEN, bold=True, sz=10, mc=9, v="center")
    R += 1
    fill_row(ws1, R, 1, 10, WHITE, 28)
    cell(ws1, R, 2, body, bg=WHITE, tc=DK_GRAY, sz=9, mc=9, wrap=True, v="center")
    R += 1

freeze(ws1, "A6")


# ═════════════════════════════════════════════════════════════════════════════
# TAB 2 — STAGE DETAIL
# ═════════════════════════════════════════════════════════════════════════════

ws2 = wb.create_sheet("Stage Detail")
tab_color(ws2, MED_BLUE)
no_grid(ws2)

# A=margin, B=Stage(14), C=Mindset(22), D=Needs(20), E=Sources(18), F=Friction(24), G=Opportunity(26), H=margin
cw(ws2, [1.5, 14, 22, 20, 18, 24, 26, 1.5])

header_banner(ws2, 1,
    "BATESVILLE  |  Consumer Purchase Journey — Stage-by-Stage Detail",
    "Consumer Survey N=2,006  ·  Customer Survey N=803  ·  Conjoint Analysis  ·  ◆ = Direct-to-Consumer  ·  ⬡ = Through-Funeral-Home",
    8)

# Column labels row
R2 = 6
fill_row(ws2, R2, 1, 8, NAVY, 24)
col_labels = {2: "STAGE", 3: "CONSUMER MINDSET & CONTEXT",
              4: "KEY CONSUMER NEEDS", 5: "SOURCES RELIED ON",
              6: "FRICTION POINTS", 7: "BATESVILLE OPPORTUNITY"}
for c2, lbl in col_labels.items():
    cell(ws2, R2, c2, lbl, bg=NAVY, tc=WHITE, bold=True, sz=9, h="center", v="center", wrap=False)
R2 += 1

stage_detail_data = [
    {
        "num": "01", "name": "TRIGGER / CONTEXT",
        "survey": "Consumer: S2, S3, S5 · A5, A6, A6a · F1, F2 | Customer: E2, E2a · E4",
        "dark": MED_BLUE, "light": LT_BLUE,
        "mindset": (
            "AT-NEED (Groups B, E):\nA death has occurred. Planning is reactive, crisis-driven, and time-pressured. "
            "No prior mental model. Extended family (~40%) and parents are most common relationship to deceased. "
            "45% difficulty managing arrangements vs. 8% for pre-need planners.\n\n"
            "PRE-NEED / SELF-PLAN (Groups D, G):\nOlder (median 66–67), more male (86%), higher-income. "
            "Motivated primarily by reducing family burden and ensuring wishes are followed. "
            "Cremation self-planners driven by lower cost; burial self-planners by control, guidance, and legacy."
        ),
        "needs": (
            "At-Need:\n• Where do I start?\n• What needs to happen now?\n• Who do I call?\n\n"
            "Pre-Need:\n• How do I reduce burden on my family?\n• How do I ensure my wishes are followed?\n"
            "• How do I plan gradually without full commitment?\n\n"
            "All groups: Clarity on process; emotional reassurance; trusted guidance source."
        ),
        "sources": (
            "• Friends/family with past experience (highest-rated informal source)\n"
            "• Religious leaders / clergy (meaningful for burial consumers)\n"
            "• Hospice / medical professionals\n"
            "• Funeral home professionals\n"
            "• Pre-planning documents left by deceased (90% influential for plan-for-other groups)"
        ),
        "friction": (
            "At-Need consumers arrive with zero orientation — no mental model, no pricing reference, high emotional distress.\n\n"
            "The 45% vs. 8% difficulty gap is the starkest data point in the entire journey.\n\n"
            "Pre-need awareness barriers: many consumers who planned for a family member would consider self-planning IF prompted at the right moment (A5, Slides 29–30)."
        ),
        "opportunity": (
            "◆  PRE-NEED CONSUMER AWARENESS & ENGAGEMENT\n"
            "Address 'reduce burden on family' and 'assurance my wishes are followed' themes directly in consumer communications. "
            "Awareness campaigns tied to life planning moments (retirement, health events, estate planning). "
            "AI/search content for the 35%+ cremation self-planners who research online first.\n\n"
            "⬡  PRE-NEED DEMAND GENERATION FOR FUNERAL HOMES\n"
            "Driving traffic is the #2–3 FH pain point (~42%). Batesville supplying pre-need lead generation tools is a direct response to FHs' top strategic concern. "
            "40% of Batesville FHs expect to buy more — highest demand growth of any supplier (E3)."
        ),
    },
    {
        "num": "02", "name": "ORIENTATION & INFORMATION SEEKING",
        "survey": "Consumer: A1, A2, A2a, A3, A3a, C5 | Customer: A5, B2, B6 MaxDiff, C14",
        "dark": TEAL, "light": LT_TEAL,
        "mindset": (
            "Confused, overwhelmed. Seeking orientation, not expertise.\n\n"
            "At-Need: low tolerance for complexity — need the FH to simplify and guide.\n\n"
            "Pre-need consumers are more curious, more digitally active, and more willing to research independently.\n\n"
            "Burial consumers lean heavily on FH professionals and trusted personal networks. "
            "Cremation self-planners are significantly more digital — 35%+ use search/AI tools, "
            "a 14-point gap vs. burial at-need (A1r2c1)."
        ),
        "needs": (
            "• What are my options? (Products, services, formats)\n"
            "• What should this cost? (Benchmarks before the FH visit)\n"
            "• Who can guide me? (Trusted, empathetic source)\n"
            "• What do others like me do? (Social validation)\n\n"
            "Emotional support and guidance sought from friends/family and clergy — "
            "rarely proactively offered by FH professionals."
        ),
        "sources": (
            "• Funeral home professionals: most used & highest-rated professional source\n"
            "  (avg helpfulness 4.26–4.39/5)\n"
            "• Friends/family with experience: highest-rated informal source\n"
            "• Search engines / AI tools: 35%+ cremation self-planners (growing fastest)\n"
            "• FH websites: used by 33% of cremation self-planners\n"
            "• Religious leaders: meaningful for burial consumers\n"
            "• Pre-planning documents left by deceased: 90% influential"
        ),
        "friction": (
            "Consumers arrive at the FH visit without pricing reference points — the FH sets the entire frame. "
            "Budget-setting is reactive (C5). This information asymmetry is a structural disadvantage for consumers "
            "and a systemic trust risk.\n\n"
            "Service options, pricing, and product options are the most common topics across sources — "
            "but many consumers receive this information only at the arrangement meeting, "
            "when emotion is highest and capacity is lowest."
        ),
        "opportunity": (
            "⬡  FAMILY-FACING MARKETING MATERIALS & ARRANGEMENT PLANNING TOOLS\n"
            "62% of FHs say families rely on them for product/brand guidance (C4). "
            "Family-facing materials (catalogs, lithos) rank #5 in FH offer element importance. "
            "55%+ of FHs willing to pay more. Batesville already leads in tech services supply to FHs.\n\n"
            "◆  DIGITAL PRESENCE IN CONSUMER INFORMATION SEEKING\n"
            "35%+ of cremation self-planners use search/AI before contacting any FH — fastest-growing channel, "
            "currently brand-agnostic. Batesville content placed on FH sites or surfaced via AI search "
            "reaches consumers at the research moment."
        ),
    },
    {
        "num": "03", "name": "EVALUATION & TRADEOFFS",
        "survey": "Consumer: B4, B4a, B5, B6, C9 · Consumer Conjoint · Customer Conjoint · B6 MaxDiff (FH)",
        "dark": NAVY, "light": LT_BLUE,
        "mindset": (
            "BURIAL: product-focused, quality-seeking. High emotional investment in honoring the deceased. "
            "Evaluate on look, feel, and material.\n\n"
            "CREMATION: cost-aware, value-seeking. More willing to trade down on product, more focused on "
            "overall cost management. Higher price sensitivity in conjoint.\n\n"
            "High cognitive load for both groups: most consider ≤4 caskets and decide within 24 hours — "
            "extremely compressed evaluation window under emotional duress."
        ),
        "needs": (
            "• How do these products compare?\n  (Structured choice, not a sea of options)\n"
            "• What is fair pricing?\n  (No benchmark exists going in)\n"
            "• What truly honors the deceased?\n  (Emotional permission to decide)\n"
            "• What fits our family's personality?\n  (Personalization options)\n"
            "• What will hold up?\n  (Material and quality reassurance)"
        ),
        "sources": (
            "• FH professional: primary and dominant guidance source\n"
            "• FH showroom / GPL: the physical environment where decisions happen\n"
            "• Friends with past experience: post-FH validation\n"
            "• FH recommendation: 80%+ of FHs report influencing personalization decisions (C14)\n\n"
            "Consumer conjoint: material (26.6%) > price (16.1%) > finish (14.3%) > brand (9.8%)"
        ),
        "friction": (
            "Consumers consider ≤4 caskets and decide within 24 hours. "
            "They arrive with no price benchmarks, limited product knowledge, and high emotional distress.\n\n"
            "All respondents want more pricing transparency — top gaps: product pricing, service pricing, "
            "packages vs. individual items (C9, Slide 80).\n\n"
            "CRITICAL PRICE CLIFF AT $2,500: consumer utility scores drop sharply above this threshold "
            "across all segments. Wood is most preferred material; only 20-gauge gasketed steel has positive utility."
        ),
        "opportunity": (
            "⬡  PORTFOLIO CLARITY BELOW $2,500 + US-MADE PREMIUM TIER\n"
            "Both consumer and customer conjoint identify the $2,500 cliff. Must ensure competitive portfolio below "
            "this threshold. 'US-made' ranks #3 in FH offer elements; 70%+ of FHs expect to pay more.\n\n"
            "⬡  PHYSICAL + DIGITAL SHOWROOM & MERCHANDISING TOOLS\n"
            "Physical tools rank #9, digital rank #11 in FH offer elements. Batesville outperforms competitors "
            "on selling tools (Slide 61). Well-designed showroom tools compress the 24-hour decision window.\n\n"
            "⬡  PERSONALIZATION OFFERING (CASKET + URN)\n"
            "Batesville statistically outperforms Matthews on personalization. "
            "FHs influence 80%+ of families on casket personalization."
        ),
    },
    {
        "num": "04", "name": "DECISION & PURCHASE",
        "survey": "Consumer: B1, B1a, B1b, C5, C7, C8 | Customer: B6 MaxDiff, Customer Conjoint Delivery, A4",
        "dark": DARK_GREEN, "light": LT_GREEN,
        "mindset": (
            "AT-NEED: time-constrained, FH-concentrated. Casket-led with bundled services; total cost frames the decision.\n\n"
            "CREMATION: distributed purchasing, more cost-capped and channel-flexible. "
            "Growing share purchasing urns and accessories outside the FH.\n\n"
            "Burial self-planners show the most diverse channel behavior and are the highest-spend segment "
            "(~$12K vs. ~$6K cremation). At-Need consumers are most FH-concentrated."
        ),
        "needs": (
            "• Confirm value and quality\n  (Did I make the right choice?)\n"
            "• Understand total cost and financing options\n"
            "• Finalize with confidence and minimal friction\n"
            "• Fast fulfillment certainty\n  (At-need consumers need assurance)\n\n"
            "Pre-need consumers: 83–91% have advance-defined budgets; fundamentally different purchase experience."
        ),
        "sources": (
            "• Funeral home professional: dominant channel\n"
            "  (51% caskets, 45% cremation containers purchased in-FH)\n"
            "• 83% of all deathcare-adjacent purchases within FH ecosystem\n"
            "• Cemetery / memorial providers: secondary for burial\n"
            "• Online retailers: growing (Amazon, Etsy, specialty platforms)\n"
            "• Non-FH purchasers cite: better selection, personalization, cost savings (B1b)"
        ),
        "friction": (
            "Budget is set reactively for At-Need consumers — the FH sets the frame with no prior reference point (C5). "
            "Whatever pricing anchor the FH establishes becomes the consumer's reality.\n\n"
            "60% of FHs prefer to purchase in-person from a sales rep or over the phone (A4) — "
            "confirming continued importance of the dedicated rep relationship.\n\n"
            "Online channel growing: supplier/distributor websites are the top online purchase channel for digitally-purchasing FHs."
        ),
        "opportunity": (
            "⬡  NEXT-DAY DELIVERY AS A CORE OFFER COMMITMENT\n"
            "The single highest-priority FH offer element (MaxDiff 444, far ahead of #2 at 300). "
            "70%+ expect to pay more. Utilities go negative after 3 days. "
            "Not a differentiator — table stakes. Batesville's distribution infrastructure is a structural advantage.\n\n"
            "⬡  ONLINE ORDERING + PRE-NEED PRICE PROTECTION\n"
            "Online ordering ranks #8 in FH offer elements. Batesville leads Matthews on online tools (Slide 61).\n\n"
            "◆  INTERCEPTING THE ONLINE DIRECT-TO-CONSUMER CHANNEL\n"
            "Small but growing share buy caskets/urns outside the FH — citing selection, personalization, and cost. "
            "Batesville's strategic choice: defend the channel, or be present in both."
        ),
    },
    {
        "num": "05", "name": "EXECUTION & COORDINATION",
        "survey": "Consumer: S8, C3, C3a, C4 | Customer: E4 pain points, B6 MaxDiff arrangement tools",
        "dark": DARK_GOLD, "light": LT_GOLD,
        "mindset": (
            "Stretched, managing logistics and grief simultaneously.\n\n"
            "At-Need: highest operational load — decisions made under maximum emotional distress. "
            "Every coordination task is a burden.\n\n"
            "Self-planners experience this stage more calmly and more structurally.\n\n"
            "No single support source dominates coordination tasks — responsibility is distributed across "
            "FH staff, family members, free online tools, and paid professionals."
        ),
        "needs": (
            "• Who handles what?\n  (Role clarity and delegation)\n"
            "• How do we coordinate logistics?\n  (Scheduling, transport, documentation)\n"
            "• How do we manage cost and paperwork?\n  (Estate, insurance, legal)\n"
            "• How do we get emotional support\n  while doing all of this?\n  (Rarely delivered proactively)\n\n"
            "Estate settlement tasks (SSN, insurance, real estate, probate) are largely outside the FH's role and going underserved."
        ),
        "sources": (
            "• FH staff: dominant for service coordination and product delivery\n"
            "• Family members: key for estate/administrative tasks\n"
            "• Free online tools: particularly for cremation consumers\n"
            "• Paid professionals: estate attorneys, accountants (underused)\n\n"
            "No single source orchestrates the full coordination burden — coverage gaps exist across all consumer groups."
        ),
        "friction": (
            "Handling immediate arrangements: top frustration for cremation groups (48% top-3) and burial at-need (45%).\n\n"
            "Legal and administrative requirements: top frustration for burial pre-need (55%) — complex paperwork "
            "with no clear orchestrating resource.\n\n"
            "Managing costs and payment appears across all groups.\n\n"
            "FH staffing constraints (~42% of FHs) create service gaps. Execution is labor-intensive for both "
            "FH staff and families."
        ),
        "opportunity": (
            "⬡  ARRANGEMENT PLANNING TOOLS + FAMILY-FACING DECISION SIMPLIFICATION\n"
            "Arrangement planning tools rank #10 in FH offer elements. Batesville leads in tech services to FHs "
            "and outperforms Matthews on selling tools (Slide 61). Families who arrive better-prepared "
            "require less hand-holding and generate less FH labor intensity.\n\n"
            "⬡  DEDICATED SALES REP + GENERAL BUSINESS CONSULTING\n"
            "Dedicated in-person sales rep ranks #6 in FH offer elements. "
            "'Is invested in my success' is Batesville's highest-differentiating NPS attribute. "
            "FHs in Strategic Partner category are disproportionately Batesville-primary — "
            "protect and deepen, not just serve transactionally."
        ),
    },
    {
        "num": "06", "name": "POST-SERVICE REFLECTION & FOLLOW-ON DECISIONS",
        "survey": "Consumer: D4–D9 | Customer: S5 memorialization, A1 stationery, Slide 29",
        "dark": PURPLE, "light": LT_PURPLE,
        "mindset": (
            "Grief-paced, meaning-seeking. Decisions are emotionally motivated and tied to the deceased's memory.\n\n"
            "Budget-constrained but ongoing — purchases continue across multiple occasions: shortly after the funeral, "
            "then loved one's birthday, anniversary of passing, and major holidays (D7a).\n\n"
            "Memorialization described as 'important but flexible depending on cost' — deferred under budget pressure "
            "during initial arrangements, then revisited over time."
        ),
        "needs": (
            "• How do we remember?\n  (Products and rituals honoring the deceased)\n"
            "• What memorialization fits our budget and family?\n  (Range of options at accessible prices)\n"
            "• What estate tasks remain?\n  (SSN, insurance, accounts, real estate — underserved)\n"
            "• Are there ways to include extended family?\n  (Gifting dimension exists — recipients beyond immediate family)\n\n"
            "Low product awareness: many consumers discover memorialization options only through FH or online, often late."
        ),
        "sources": (
            "• Family network: primary discovery and sharing mechanism\n"
            "• Online retailers: Amazon, Etsy, specialty platforms\n"
            "  capture significant post-service volume\n"
            "• FH / memorial society: relevant for immediate post-service\n"
            "• FH largely absent from this phase —\n"
            "  exits the relationship after the service\n\n"
            "Memorialization supply to FHs is fragmented across many suppliers — no clear dominant supplier (Slide 29)."
        ),
        "friction": (
            "FH exits the relationship after service even though grief-driven purchasing continues for months or years.\n\n"
            "Low product awareness is a significant barrier — many consumers discover memorialization options only late.\n\n"
            "Memorialization supply to FHs is fragmented — no single dominant supplier (Slide 29). "
            "58% of FHs purchase memorialization products; 60% purchase stationery. "
            "Gravestones/markers are dominated by Matthews — Batesville has limited current presence."
        ),
        "opportunity": (
            "◆  MEMORIALIZATION PRODUCT LINE EXPANSION & CONSUMER AWARENESS\n"
            "The only stage where caskets aren't relevant — but urns, memorialization items, and stationery are directly applicable. "
            "Temporal pattern of post-service purchasing (anniversaries, holidays) suggests a direct re-engagement model is viable. "
            "Batesville's stationery leadership (Slide 29) is the foundation.\n\n"
            "⬡  FH POST-SERVICE RE-ENGAGEMENT TOOLS\n"
            "Batesville can supply FHs with: birthday/anniversary reminder systems, curated post-service catalogs, "
            "digital memorial platforms. This directly addresses the FH 'driving traffic' pain point — "
            "warm family re-engagement vs. cold acquisition. Stationery bundled with caskets at purchase "
            "keeps Batesville and FH visible throughout the service and beyond."
        ),
    },
]

for stg in stage_detail_data:
    dark = stg["dark"]
    light = stg["light"]

    # Spacer before stage
    fill_row(ws2, R2, 1, 8, WHITE, 5)
    R2 += 1

    # Stage header bar (dark bg, full width)
    fill_row(ws2, R2, 1, 8, dark, 26)
    cell(ws2, R2, 2,
         f"STAGE {stg['num']}  |  {stg['name']}",
         bg=dark, tc=WHITE, bold=True, sz=13, mc=6, v="center")
    cell(ws2, R2, 7,
         f"Survey anchors: {stg['survey']}",
         bg=dark, tc=WHITE, sz=7, italic=True, v="center", mc=7, wrap=True)
    R2 += 1

    # Sub-header row for columns
    fill_row(ws2, R2, 1, 8, light, 18)
    sub_hdr = {3: "Consumer Mindset & Context", 4: "Key Consumer Needs",
               5: "Sources Relied On", 6: "Friction Points", 7: "Batesville Opportunity"}
    sub_tc  = {3: dark, 4: dark, 5: dark, 6: ORANGE, 7: GREEN}
    sub_bg  = {3: light, 4: light, 5: light, 6: LT_ORANGE, 7: LT_GREEN}
    ws2.cell(row=R2, column=2).fill = fill(dark)
    for sc2, lbl in sub_hdr.items():
        cell(ws2, R2, sc2, lbl, bg=sub_bg[sc2], tc=sub_tc[sc2],
             bold=True, sz=8, h="center", v="center", wrap=False)
    R2 += 1

    # Content rows — merge vertically within each column
    CONTENT_ROWS = 12
    contents = {
        2: ("", dark, dark, False),
        3: (stg["mindset"], light, DK_GRAY, False),
        4: (stg["needs"],   light, DK_GRAY, False),
        5: (stg["sources"], light, DK_GRAY, False),
        6: (stg["friction"], LT_ORANGE, "5A1A00", False),
        7: (stg["opportunity"], LT_GREEN, "0A3D20", False),
    }

    for sc2, (text, bg2, tc2, bold2) in contents.items():
        for r2 in range(R2, R2 + CONTENT_ROWS):
            ws2.cell(row=r2, column=sc2).fill = fill(bg2)
        ws2.merge_cells(start_row=R2, start_column=sc2,
                        end_row=R2 + CONTENT_ROWS - 1, end_column=sc2)
        c2 = ws2.cell(row=R2, column=sc2)
        c2.value = text
        c2.fill = fill(bg2)
        c2.font = Font(name="Arial", size=9, color=tc2, bold=bold2)
        c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    for r2 in range(R2, R2 + CONTENT_ROWS):
        ws2.cell(row=r2, column=1).fill = fill(dark)
        ws2.cell(row=r2, column=8).fill = fill(dark)
        rh(ws2, r2, 14)

    R2 += CONTENT_ROWS

freeze(ws2, "B7")


# ═════════════════════════════════════════════════════════════════════════════
# TAB 3 — CONSUMER vs. CUSTOMER LENS
# ═════════════════════════════════════════════════════════════════════════════

ws3 = wb.create_sheet("Consumer vs. Customer Lens")
tab_color(ws3, TEAL)
no_grid(ws3)

cw(ws3, [1.5, 30, 13, 13, 32, 1.5])
# A=margin, B=Attribute, C=Consumer%, D=Customer%, E=Implication, F=margin

header_banner(ws3, 1,
    "BATESVILLE  |  Consumer vs. Customer Lens — Dual-Purchase Analysis",
    "Consumer Conjoint (N~2,006) + Customer Conjoint (N=576) + MaxDiff + Supplier Evaluation (B2, Slide 61)",
    6)

R3 = 6

# ── Section A: Conjoint Comparison ───────────────────────────────────────────
fill_row(ws3, R3, 1, 6, NAVY, 24)
cell(ws3, R3, 2,
    "A.  CASKET PURCHASE DECISION — WHAT DRIVES PREFERENCE?  (Conjoint Attribute Importance)",
    bg=NAVY, tc=WHITE, bold=True, sz=11, mc=5)
R3 += 1

# Sub-header
fill_row(ws3, R3, 1, 6, MED_BLUE, 22)
cell(ws3, R3, 2, "ATTRIBUTE",             bg=MED_BLUE, tc=WHITE, bold=True, sz=10, h="center")
cell(ws3, R3, 3, "CONSUMER %",            bg=LT_BLUE,  tc=MED_BLUE, bold=True, sz=10, h="center")
cell(ws3, R3, 4, "CUSTOMER (FH) %",       bg=LT_TEAL,  tc=TEAL,    bold=True, sz=10, h="center")
cell(ws3, R3, 5, "WHAT THIS MEANS FOR BATESVILLE", bg=NAVY, tc=WHITE, bold=True, sz=10)
R3 += 1

conjoint_rows = [
    ("Price / Manufacturer Price",         "16.1%",  "24.5%",
     "FHs are MORE price-sensitive than consumers. Portfolio pricing is simultaneously constrained from both ends of the channel. The $2,500 consumer cliff and the 24.5% FH price importance reinforce each other."),
    ("Material (Wood, Steel, etc.)",        "26.6%",  "N/A",
     "The #1 driver of consumer casket preference. Wood is most preferred; only 20-gauge gasketed steel has positive utility. Batesville's product investment should prioritize material range and quality above brand advertising to consumers."),
    ("Finish / Exterior Appearance",        "14.3%",  "10.6%",
     "Meaningful for both audiences. Finish variety and visual differentiation matter throughout the showroom experience. Comparable importance means finish investment serves both consumer and FH simultaneously."),
    ("Brand",                               "9.8%",   "17.0%",
     "FHs value the Batesville brand TWICE as much as consumers do. Brand investment primarily pays off in FH retention, not direct consumer preference. Consumer preference is driven by product attributes, not brand awareness."),
    ("Delivery Timeframe",                  "N/A",    "22.1%",
     "Not a consumer factor — but 22.1% of the FH purchase decision. Utilities go sharply negative after 3 days. For the Delivery-Critical customer segment, next-day is non-negotiable. Table stakes, not a differentiator."),
    ("Color / Interior Style",              "~10%",   "~10%",
     "Comparable importance for both audiences. Good showroom variety addresses this without requiring extensive portfolio expansion. A broad but curated color offering satisfies both purchase logics."),
    ("Personalization / Customization",     "~8%",    "Positive utility",
     "Batesville statistically outperforms Matthews on personalization (one of only 4 statistically significant attributes, Slide 61). FHs influence 80%+ of families on casket personalization decisions (C14)."),
    ("US-Made Origin",                      "N/A",    "#3 MaxDiff",
     "FHs rank US-made #3 in offer element importance; 70%+ expect to pay more (B7). Burial buyers index higher on material importance. US manufacturing is a credible premium anchor for the burial segment."),
]

for i, (attr, cons, cust, impl) in enumerate(conjoint_rows):
    row_bg = LT_BLUE if i % 2 == 0 else WHITE
    rh(ws3, R3, 38)
    cell(ws3, R3, 2, attr,  bg=row_bg, tc=DK_GRAY, bold=True,  sz=10, v="center")
    cell(ws3, R3, 3, cons,  bg=LT_BLUE, tc=MED_BLUE, bold=True, sz=14, h="center", v="center")
    cell(ws3, R3, 4, cust,  bg=LT_TEAL, tc=TEAL,    bold=True, sz=14, h="center", v="center")
    cell(ws3, R3, 5, impl,  bg=row_bg, tc=DK_GRAY, sz=9, v="center", wrap=True)
    R3 += 1

fill_row(ws3, R3, 1, 6, WHITE, 6)
R3 += 1

# Dual-purchase challenge callout
fill_row(ws3, R3, 1, 6, GOLD, 24)
cell(ws3, R3, 2, "THE DUAL-PURCHASE CHALLENGE", bg=GOLD, tc=WHITE, bold=True, sz=11, mc=5)
R3 += 1
rh(ws3, R3, 80)
cell(ws3, R3, 2,
    "Batesville must simultaneously satisfy two completely different purchase logics. "
    "The FH buying decision is dominated by operational factors (price 24.5%, delivery 22.1%, brand 17.0%) that do NOT mirror "
    "what families ultimately value in a casket (material 26.6%, finish 14.3%, price 16.1%). "
    "This creates a structural tension: investments that improve FH retention (delivery infrastructure, pricing support) "
    "are not the same investments that improve consumer satisfaction (material range, personalization, visual merchandising).\n\n"
    "Batesville must manage both sides — and its FH-facing offer must be strong enough to protect channel access "
    "while its consumer-facing product offer drives families to select within the Batesville portfolio.\n\n"
    "Key implication: Batesville's brand matters more to the funeral home than to the consumer. "
    "Maintaining FH NPS (+20, highest of all suppliers) and satisfaction (7.8/10) is a prerequisite for consumer reach.",
    bg=LT_GOLD, tc=DK_GRAY, sz=9, mc=5, wrap=True, v="top")
R3 += 1

fill_row(ws3, R3, 1, 6, WHITE, 10)
R3 += 1

# ── Section B: Top 10 FH Wants ────────────────────────────────────────────────
fill_row(ws3, R3, 1, 6, TEAL, 24)
cell(ws3, R3, 2,
    "B.  TOP THINGS FUNERAL HOMES WANT FROM BATESVILLE  (MaxDiff Offer Elements + E4 Pain Points + B6)",
    bg=TEAL, tc=WHITE, bold=True, sz=11, mc=5)
R3 += 1

fill_row(ws3, R3, 1, 6, TEAL, 20)
cell(ws3, R3, 2, "OFFER ELEMENT / NEED",      bg=TEAL, tc=WHITE, bold=True, sz=10)
cell(ws3, R3, 3, "IMPORTANCE",                bg=TEAL, tc=WHITE, bold=True, sz=10, h="center")
cell(ws3, R3, 4, "SOURCE",                    bg=TEAL, tc=WHITE, bold=True, sz=9, h="center")
cell(ws3, R3, 5, "BATESVILLE POSITION",       bg=TEAL, tc=WHITE, bold=True, sz=10)
R3 += 1

prio_cfg = {
    "Critical":     (RED,    LT_RED),
    "High":         (NAVY,   LT_BLUE),
    "Moderate":     (TEAL,   LT_TEAL),
    "Longer-Term":  (DK_GRAY, LT_GRAY),
}

fh_wants_data = [
    ("1.  Next-day delivery guarantee",               "Critical",    "B6 MaxDiff #1 (score 444)",       "Existing distribution infrastructure is structural advantage. Non-negotiable for Delivery-Critical segment. 70%+ of FHs expect to pay more (B7)."),
    ("2.  Competitive manufacturer pricing",          "Critical",    "Conjoint 24.5%; E4 ~48% FHs",    "#1 FH pain point is pricing support from suppliers. Highest conjoint importance factor. Portfolio below $2,500 is essential."),
    ("3.  Caskets sourced & made in the US",         "High",        "B6 MaxDiff #3; B7 70%+",          "70%+ of FHs expect to pay more for US-made. Strong differentiation vs. overseas competition. Burial buyers especially responsive."),
    ("4.  Pricing transparency and support tools",   "High",        "E4 ~48% FHs; C9",                 "Pricing support is the top FH pain point. Direct messaging on pricing tools and models strengthens loyalty and reduces churn."),
    ("5.  Demand generation / traffic tools",        "High",        "E4 ~42% FHs",                     "FHs facing declining volume actively seek pre-need tools as top offset strategy. Batesville supplying these tools is a direct pain point response."),
    ("6.  Dedicated in-person sales rep",            "High",        "B6 MaxDiff #6",                   "60% of FHs prefer in-person or phone purchasing. Rep relationship is the primary loyalty and retention driver."),
    ("7.  Family-facing marketing materials",        "Moderate",    "B6 MaxDiff #5",                   "Catalogs, lithos, and showroom materials that pre-educate families before the arrangement meeting."),
    ("8.  Staffing / operational support",           "Moderate",    "E4 ~42% FHs",                     "Coordination during execution is labor-intensive. Tools that reduce FH labor intensity earn supplier preference."),
    ("9.  Physical merchandising tools",             "Moderate",    "B6 MaxDiff #9",                   "Batesville outperforms competitors. Well-designed showroom tools compress the 24-hour consumer decision window."),
    ("10. Online ordering + digital platform",       "Moderate",    "B6 MaxDiff #8; A4b",              "Batesville leads Matthews on online tools (Slide 61). Growing share of FHs purchasing digitally."),
]

for i, (elem, imp, src, pos) in enumerate(fh_wants_data):
    p_tc, p_bg = prio_cfg.get(imp, (DK_GRAY, LT_GRAY))
    row_bg = LT_GRAY if i % 2 == 0 else WHITE
    rh(ws3, R3, 36)
    cell(ws3, R3, 2, elem, bg=row_bg, tc=DK_GRAY, bold=True, sz=10, v="center")
    cell(ws3, R3, 3, imp,  bg=p_bg, tc=p_tc, bold=True, sz=9, h="center", v="center")
    cell(ws3, R3, 4, src,  bg=row_bg, tc=DK_GRAY, sz=8, italic=True, v="center", wrap=True)
    cell(ws3, R3, 5, pos,  bg=row_bg, tc=DK_GRAY, sz=9, v="center", wrap=True)
    R3 += 1

fill_row(ws3, R3, 1, 6, WHITE, 10)
R3 += 1

# ── Section C: Competitive Position ──────────────────────────────────────────
fill_row(ws3, R3, 1, 6, GREEN, 24)
cell(ws3, R3, 2,
    "C.  BATESVILLE COMPETITIVE POSITION SUMMARY",
    bg=GREEN, tc=WHITE, bold=True, sz=11, mc=5)
R3 += 1

position_rows = [
    ("NPS",           "+20 overall  |  +43 for very small FHs",
     "One of only two suppliers with positive NPS. The #1 competitive moat. NPS leadership must be maintained as the offer expands."),
    ("Satisfaction",  "7.8 / 10 — leads all suppliers",
     "Highest satisfaction score in the category. 'Is invested in my success' is a statistically significant differentiator vs. all competitors."),
    ("Market Reach",  "74% of FHs are current Batesville purchasers",
     "Broad existing distribution. The strategic question is now depth and wallet share, not new account acquisition."),
    ("Demand Growth", "40% of FHs expect to buy MORE from Batesville",
     "Highest demand growth expectation of any supplier (E3). Existing customers are the growth engine."),
    ("Criteria Wins", "Leads on 13 of 17 supplier evaluation criteria",
     "Statistical outperformance vs. competitors on trust, assortment, online tools, customization, and selling resources (B2, Slide 61)."),
    ("Segments",      "4 customer segments identified",
     "Balanced-Criteria · Delivery-Critical · Price-First (highest churn risk) · Value-Conscious. Each requires a differentiated offer and retention strategy."),
]

for i, (label, stat, impl) in enumerate(position_rows):
    row_bg = LT_GREEN if i % 2 == 0 else WHITE
    rh(ws3, R3, 38)
    cell(ws3, R3, 2, label, bg=NAVY, tc=WHITE, bold=True, sz=10, h="center", v="center")
    cell(ws3, R3, 3, stat,  bg=LT_GREEN, tc=GREEN, bold=True, sz=10,
         h="center", v="center", mc=4, wrap=True)
    cell(ws3, R3, 5, impl,  bg=row_bg, tc=DK_GRAY, sz=9, v="center", wrap=True)
    R3 += 1

freeze(ws3, "A6")


# ═════════════════════════════════════════════════════════════════════════════
# TAB 4 — OPPORTUNITY CATALOG
# ═════════════════════════════════════════════════════════════════════════════

ws4 = wb.create_sheet("Opportunity Catalog")
tab_color(ws4, GREEN)
no_grid(ws4)

cw(ws4, [1.5, 22, 13, 10, 22, 22, 32, 13, 1.5])
# A=margin, B=Opp Name, C=Stage, D=Channel, E=Consumer Need, F=FH Need, G=Evidence, H=Priority, I=margin

header_banner(ws4, 1,
    "BATESVILLE  |  Opportunity Catalog — All Identified Opportunities Across the Journey",
    "Grounded in Consumer Survey N=2,006 + Customer Survey N=803 + Conjoint Analysis  ·  ◆ = Direct  ·  ⬡ = Through-FH  ·  ◈ = Both channels",
    9)

R4 = 6
fill_row(ws4, R4, 1, 9, NAVY, 26)
opp_hdrs = {2: "OPPORTUNITY", 3: "JOURNEY STAGE", 4: "CHANNEL",
            5: "CONSUMER NEED MET", 6: "FH / CUSTOMER NEED MET",
            7: "EVIDENCE & RATIONALE", 8: "PRIORITY"}
opp_hdr_bgs = {2: NAVY, 3: NAVY, 4: NAVY, 5: MED_BLUE, 6: TEAL, 7: NAVY, 8: NAVY}
for c2, lbl in opp_hdrs.items():
    cell(ws4, R4, c2, lbl, bg=opp_hdr_bgs[c2], tc=WHITE, bold=True, sz=9, h="center", v="center")
R4 += 1

prio_colors_4 = {
    "Critical":    (RED,    LT_RED),
    "High":        (NAVY,   LT_BLUE),
    "Moderate":    (TEAL,   LT_TEAL),
    "Longer-Term": (DK_GRAY, LT_GRAY),
}
chan_colors_4 = {
    "◆ Direct":     (GREEN,   LT_GREEN),
    "⬡ Through-FH": (GOLD,    LT_GOLD),
    "◈ Both":       (TEAL,    LT_TEAL),
}

catalog = [
    {
        "name": "Pre-Need Planning Tools & Consumer Awareness",
        "stage": "Stage 1\nTrigger / Context",
        "channel": "◆ Direct",
        "consumer": "Reduce family burden; make gradual decisions; ensure wishes are followed",
        "fh": "Drive pre-need revenue; increase call volume; offset declining at-need volume",
        "evidence": "45% At-Need difficulty vs. 8% self-plan (WS3 VOC). 'Reduce family burden' is #1 self-planning motivation (A6a). FHs list pre-need tools as #2 offset to declining volume (E2a). AI search used by 35%+ of cremation self-planners — emerging content opportunity.",
        "priority": "Critical",
    },
    {
        "name": "Family-Facing Marketing Materials",
        "stage": "Stage 2–3\nOrientation & Evaluation",
        "channel": "⬡ Through-FH",
        "consumer": "Understand options and pricing before the FH visit; reduce cognitive overload at arrangement meeting",
        "fh": "Reduce consultation friction; increase selection confidence; reduce FH labor intensity per arrangement",
        "evidence": "62% of FHs say families rely on them for product/brand guidance (C4, Slide 67). Family-facing materials rank #5 in FH offer element importance (B6 MaxDiff). 55%+ of FHs expect to pay more for this (B7). Batesville outperforms competitors on physical selling tools (B2, Slide 61).",
        "priority": "Critical",
    },
    {
        "name": "Next-Day Delivery Guarantee",
        "stage": "Stage 4\nDecision & Purchase",
        "channel": "⬡ Through-FH",
        "consumer": "Ensure product arrives within service window; eliminate at-need delivery risk for the family",
        "fh": "Eliminate delivery uncertainty; protect service commitments; core operational non-negotiable",
        "evidence": "Single highest-priority FH offer element (MaxDiff 444, far ahead of #2 at 300). 70%+ of FHs expect to pay more (B7). Delivery timeframe = 22.1% of customer conjoint importance — #2 after price. Utilities turn sharply negative after 3 days. For Delivery-Critical segment, non-negotiable. Batesville's distribution infrastructure is a structural advantage.",
        "priority": "Critical",
    },
    {
        "name": "Portfolio Clarity Below $2,500",
        "stage": "Stage 3\nEvaluation & Tradeoffs",
        "channel": "⬡ Through-FH",
        "consumer": "Access quality products at a price that fits the family's budget; avoid the $2,500 utility cliff",
        "fh": "Offer competitively priced, strong-margin products that families will actually select in the showroom",
        "evidence": "Consumer conjoint: utility scores drop sharply above $2,500 threshold across all segments (Consumer conjoint Price utilities). Customer conjoint: price = 24.5% of FH purchase decision — #1 importance factor. Both sides of the channel converge on $2,500 as the critical portfolio anchor.",
        "priority": "Critical",
    },
    {
        "name": "US-Made Premium Positioning",
        "stage": "Stage 3–4\nEvaluation & Purchase",
        "channel": "⬡ Through-FH",
        "consumer": "Quality and origin reassurance for burial buyers who prioritize material above all else",
        "fh": "Differentiate from overseas competition; command a price premium; respond to US-sourcing preference",
        "evidence": "'Caskets sourced and manufactured in the US' ranks #3 in FH offer element importance (B6 MaxDiff). 70%+ of casket-purchasing FHs expect to pay more for US-made (B7, Slide 65). Burial consumers index higher on material importance (B5r7: 39% burial self-planners vs. 22% at-need). US manufacturing is a credible premium anchor.",
        "priority": "High",
    },
    {
        "name": "Personalization Offering (Casket + Urn)",
        "stage": "Stage 3–4\nEvaluation & Purchase",
        "channel": "◈ Both",
        "consumer": "Honor the deceased; express personality and life story through product selection",
        "fh": "Differentiate offering; influence casket selection; justify premium pricing; improve margins",
        "evidence": "Batesville significantly outperforms Matthews on 'customized and personalized solutions' — one of only 4 statistically significant attributes (B2, Slide 61). 80%+ of FHs influence casket personalization 'often or almost always' (C14, Slide 73). Consumer burial buyers respond to personalization in conjoint (no personalization = detractor).",
        "priority": "High",
    },
    {
        "name": "Physical + Digital Showroom Tools",
        "stage": "Stage 3\nEvaluation & Tradeoffs",
        "channel": "⬡ Through-FH",
        "consumer": "Compare products in a structured, guided showroom experience; reduce decision anxiety in a 24-hour window",
        "fh": "Increase per-call revenue; reduce FH friction; compress the compressed consumer decision timeline",
        "evidence": "Physical merchandising tools rank #9 and digital tools rank #11 in FH offer elements (B6 MaxDiff). 55%+ of FHs willing to pay more for both (B7). Batesville outperforms on selling tools vs. competitors (B2, Slide 61). Well-designed showroom tools directly address the ≤4 caskets / 24-hour decision problem.",
        "priority": "High",
    },
    {
        "name": "Digital Presence in Consumer Info Seeking",
        "stage": "Stage 2\nOrientation",
        "channel": "◆ Direct",
        "consumer": "Access product information and pricing benchmarks before the FH visit; orient independently via digital research",
        "fh": "Drive informed, prepared families to the arrangement meeting; reduce orientation time per consultation",
        "evidence": "35%+ of cremation self-planners use search/AI before contacting any FH (A1r2c1) — fastest-growing consumer information channel, currently brand-agnostic. FH websites used by 33% of cremation self-planners. Consumer appetite exists for integrated end-of-life digital orientation resources.",
        "priority": "High",
    },
    {
        "name": "Pre-Need Demand Generation for FHs",
        "stage": "Stage 1\nTrigger / Context",
        "channel": "⬡ Through-FH",
        "consumer": "Connect with planning resources at life planning moments (retirement, health events, estate planning)",
        "fh": "Drive traffic; increase pre-need call volume; offset declining at-need casket demand with structural growth",
        "evidence": "Driving traffic/demand generation is the #2–3 FH pain point (~42%) — behind only pricing (E4, Slide 85). FHs facing declining volume list pre-need tools as #2 offset strategy (E2a). 40% of Batesville FHs expect to buy more — highest demand growth of any supplier (E3).",
        "priority": "High",
    },
    {
        "name": "Online Ordering + FH Ordering Platform",
        "stage": "Stage 4\nDecision & Purchase",
        "channel": "⬡ Through-FH",
        "consumer": "N/A — back-end FH operational capability",
        "fh": "Streamline ordering; reduce rep dependency for routine transactions; integrate with existing FH workflows",
        "evidence": "Online ordering capability ranks #8 in FH offer element importance. Supplier/distributor websites are the #1 online purchase channel for digitally-purchasing FHs (A4b, Slide 42). Batesville leads Matthews on online tools (Slide 61). Growing share of FHs purchasing online.",
        "priority": "High",
    },
    {
        "name": "Arrangement Planning Tools + Decision Simplification",
        "stage": "Stage 5\nExecution & Coordination",
        "channel": "⬡ Through-FH",
        "consumer": "Simplify coordination tasks; reduce cognitive overload during grief; provide clear role assignment",
        "fh": "Reduce per-arrangement labor intensity; improve family experience; address persistent staffing constraints",
        "evidence": "Arrangement planning tools rank #10 in FH offer elements (B6 MaxDiff). 'Tools that simplify decision-making for families' is a priority for FHs (E4). Batesville leads tech services supply to FHs and outperforms Matthews on selling tools. Staffing constraints affect ~42% of FHs (E4).",
        "priority": "Moderate",
    },
    {
        "name": "Post-Service Memorialization Products",
        "stage": "Stage 6\nPost-Service",
        "channel": "◈ Both",
        "consumer": "Honor the deceased; provide tangible keepsakes; engage extended family and friends in remembrance",
        "fh": "Extend post-service revenue; retain the family relationship beyond the service; reduce supplier fragmentation",
        "evidence": "58% of FHs purchase memorialization products — but supply is fragmented (Slide 29). Post-service purchase timing extends months post-service: birthdays, anniversaries, holidays (D7a). Amazon/Etsy capture significant volume without FH mediation. Batesville stationery leadership (Slide 29) is the foundation for expansion.",
        "priority": "Moderate",
    },
    {
        "name": "FH Post-Service Re-Engagement Tools",
        "stage": "Stage 6\nPost-Service",
        "channel": "⬡ Through-FH",
        "consumer": "Maintain connection with memorial resources over time; receive timely reminders for meaningful dates",
        "fh": "Drive traffic from warm existing families; build long-term loyalty; generate incremental attach revenue",
        "evidence": "FH largely exits the relationship after the service even though grief-driven purchasing continues for months or years (D7a, D8). Birthday/anniversary reminder systems, curated post-service catalogs, and digital memorial platforms address the FH traffic pain point using warm families rather than cold acquisition.",
        "priority": "Moderate",
    },
    {
        "name": "FH Business Consulting & Demand Gen Support",
        "stage": "Stage 5\nExecution",
        "channel": "⬡ Through-FH",
        "consumer": "Reduced consumer overwhelm through better-supported, more prepared FH staff",
        "fh": "Drive traffic; address staffing gaps; increase profitability; reduce administrative burden",
        "evidence": "Top 3 FH unmet needs: pricing support (~48%), staffing help (~42%), demand generation (~42%) (E4, Slide 85). FHs who feel suppliers are 'invested in their success' are significantly more likely to recommend (B1 driver analysis). 'Is invested in my success' is Batesville's highest-differentiating NPS attribute.",
        "priority": "Moderate",
    },
    {
        "name": "Stationery & Printed Materials Bundling",
        "stage": "Stage 5–6\nExecution & Post-Service",
        "channel": "⬡ Through-FH",
        "consumer": "Personalized printed programs, prayer cards, guest books honoring the deceased",
        "fh": "Incremental revenue attach; single supplier simplification; bundled package convenience",
        "evidence": "Stationery purchased by 60% of FHs — Batesville already leads this category alongside Matthews (Slide 29). Bundling stationery with casket packages increases attach rate. Stationery creates physical touchpoints that keep Batesville and the FH visible throughout the service.",
        "priority": "Longer-Term",
    },
    {
        "name": "Online Direct-to-Consumer Intercept",
        "stage": "Stage 4\nDecision & Purchase",
        "channel": "◆ Direct",
        "consumer": "Access better selection, personalization options, and cost transparency outside the FH environment",
        "fh": "N/A — partially bypasses the FH channel; consider impact on FH relationship if pursued",
        "evidence": "Small but growing share of consumers purchase caskets/urns outside the FH — citing selection, personalization, and cost (B1b, Slide 57). 83% of purchases still flow through FH ecosystem. Disproportionately cremation-oriented and self-planning consumers. Batesville's choice: defend the channel or be present in both.",
        "priority": "Longer-Term",
    },
]

for i, opp in enumerate(catalog):
    p_tc, p_bg = prio_colors_4.get(opp["priority"], (DK_GRAY, LT_GRAY))
    c_tc, c_bg = chan_colors_4.get(opp["channel"], (DK_GRAY, LT_GRAY))
    row_bg = LT_GRAY if i % 2 == 0 else WHITE

    max_len = max(len(opp["consumer"]), len(opp["fh"]), len(opp["evidence"]))
    row_height = max(int(max_len / 4.2) + 14, 54)
    rh(ws4, R4, row_height)

    ws4.cell(row=R4, column=1).fill = fill(NAVY)
    cell(ws4, R4, 2, opp["name"],     bg=row_bg,  tc=NAVY,  bold=True, sz=10, v="top")
    cell(ws4, R4, 3, opp["stage"],    bg=row_bg,  tc=DK_GRAY, sz=9, h="center", v="top")
    cell(ws4, R4, 4, opp["channel"],  bg=c_bg,    tc=c_tc,  bold=True, sz=10, h="center", v="center")
    cell(ws4, R4, 5, opp["consumer"], bg=LT_BLUE, tc=MED_BLUE, sz=9, v="top")
    cell(ws4, R4, 6, opp["fh"],       bg=LT_TEAL, tc=TEAL,  sz=9, v="top")
    cell(ws4, R4, 7, opp["evidence"], bg=row_bg,  tc=DK_GRAY, sz=9, v="top")
    cell(ws4, R4, 8, opp["priority"], bg=p_bg,    tc=p_tc,  bold=True, sz=10, h="center", v="center")
    ws4.cell(row=R4, column=9).fill = fill(NAVY)
    R4 += 1

freeze(ws4, "B7")


# ═════════════════════════════════════════════════════════════════════════════
# TAB 5 — KEY EVIDENCE
# ═════════════════════════════════════════════════════════════════════════════

ws5 = wb.create_sheet("Key Evidence")
tab_color(ws5, GOLD)
no_grid(ws5)

cw(ws5, [1.5, 26, 46, 1.5])

header_banner(ws5, 1,
    "BATESVILLE  |  Key Evidence — Consumer & Customer Findings Summary",
    "Drawn from Consumer Survey N=2,006 · Customer Survey N=803 · Conjoint Analysis · MaxDiff · Customer Segmentation",
    4)

R5 = 6

def evidence_block(ws, r, section_title, section_bg, entries):
    """
    Draw a section: title bar, then paired rows (stat | implication).
    entries = list of (stat_text, implication_text)
    """
    # Section title
    fill_row(ws, r, 1, 4, section_bg, 26)
    cell(ws, r, 2, section_title, bg=section_bg, tc=WHITE, bold=True, sz=13, mc=3)
    r += 1
    # Sub-header
    fill_row(ws, r, 1, 4, section_bg, 18)
    cell(ws, r, 2, "FINDING / KEY STATISTIC", bg=section_bg, tc=WHITE, bold=True, sz=9)
    cell(ws, r, 3, "WHAT IT MEANS FOR BATESVILLE", bg=section_bg, tc=WHITE, bold=True, sz=9)
    r += 1

    for i, (stat, impl) in enumerate(entries):
        # Stat cell gets a slightly lighter version of section color; implication alternates white/gray
        stat_bg  = section_bg
        impl_bg  = LT_GRAY if i % 2 == 0 else WHITE
        row_h = max(int(max(len(stat), len(impl)) / 5.5) + 16, 50)
        rh(ws, r, row_h)
        cell(ws, r, 2, stat, bg=stat_bg, tc=WHITE, bold=True, sz=11, v="center")
        cell(ws, r, 3, impl, bg=impl_bg, tc=DK_GRAY, sz=10, v="center", wrap=True)
        r += 1

    fill_row(ws, r, 1, 4, WHITE, 8)
    return r + 1

consumer_evidence = [
    ("83% of purchases stay within\nthe FH ecosystem",
     "The funeral home is the channel. Batesville's consumer reach is mediated by FH relationships. Every dollar in FH enablement is a dollar in consumer access. Direct-to-consumer is complementary, not primary."),
    ("45% At-Need difficulty\nvs. 8% for pre-need planners",
     "The planning gap is the largest structural opportunity in the journey. At-Need consumers are overwhelmed and arrive without price benchmarks. Pre-need consumers are deliberate, satisfied, and higher-spending. The business case for pre-need engagement is in this 37-point gap."),
    ("≤4 caskets considered;\ndecision in <24 hours",
     "The consumer evaluation window is extremely compressed. How caskets are merchandised and presented by the FH is the most direct lever Batesville has over consumer selection. Portfolio clarity, pricing anchors, and showroom tools matter more than advertising."),
    ("$2,500 price cliff\nacross all consumer segments",
     "Consumer utility scores drop sharply above $2,500. Batesville's portfolio must be competitively strong below this threshold. Products above $2,500 require clear premium differentiation (US-made, personalization, material distinction) to maintain utility."),
    ("Material (26.6%) is the #1 driver\nof consumer casket preference",
     "The product itself — specifically material — drives consumer selection above all else. Finish (14.3%) and price (16.1%) follow. Brand drives only 9.8%. Product investment should prioritize material range and quality over brand advertising to consumers."),
    ("35%+ of cremation self-planners\nuse search/AI tools before FH contact",
     "The fastest-growing consumer information channel is digital, brand-agnostic, and currently unoccupied by Batesville. Cremation self-planners — the most deliberate segment — are researching independently. This is an emerging content and SEO/AI-optimization opportunity."),
    ("Burial ~$12K total cost;\ncremation ~$6K total cost",
     "Burial consumers are twice the revenue opportunity per transaction. Burial self-planners are the highest-spend sub-segment. Product investment and FH enablement should weight accordingly — burial premium products (US-made, wood, personalization) have the strongest ROI case."),
    ("Post-service purchasing continues\nfor months via Amazon/Etsy",
     "The FH exits the consumer relationship after the service, but consumer purchasing continues at birthdays, anniversaries, and holidays. Batesville's stationery leadership creates a foundation for post-service product expansion into currently uncontested category."),
]

customer_evidence = [
    ("Price (24.5%) + delivery (22.1%)\n= 47% of FH purchase decision",
     "Operational factors — not product quality — dominate how FHs buy caskets. Batesville's FH-facing offer must be operationally competitive before product or brand attributes can differentiate. A superior product that cannot deliver next-day at a competitive price will lose FH purchase decisions."),
    ("Next-day delivery MaxDiff score 444\n(#2 is 300; utilities negative after 3 days)",
     "Next-day delivery is not a premium feature — it is table stakes. The gap between #1 (444) and #2 (300) is the widest in the study. Batesville's distribution infrastructure is a structural competitive moat that must be maintained and explicitly communicated to FH customers."),
    ("NPS +20 overall\n(+43 for very small FHs)",
     "These are Batesville's strongest competitive assets. NPS +20 vs. competitors near zero or negative, and industry-leading satisfaction (7.8/10), are the foundation for all FH relationship expansion. Losing ground on either metric would be structurally damaging."),
    ("40% of FHs expect to buy\nMORE from Batesville in 3 years",
     "The highest demand growth expectation of any supplier in the study. Existing Batesville customers are the growth engine. This is a share-of-wallet expansion problem within a warm, loyal existing base — not a market share acquisition problem."),
    ("Batesville leads on\n13 of 17 supplier criteria",
     "Broad-based competitive leadership across trust, assortment, online tools, customization, and physical selling resources. This multi-attribute moat is difficult for competitors to replicate. Sustaining this lead across all 17 criteria is the competitive imperative."),
    ("Pricing support is the\n#1 FH pain point (~48%)",
     "Nearly half of FHs want more pricing support from suppliers. Batesville addressing this pain point more aggressively than competitors would directly increase satisfaction scores and deepen strategic partner relationships."),
    ("74% of FHs are current\nBatesville purchasers",
     "Batesville has already won broad distribution. The strategic question is no longer 'how do we acquire FHs' but 'how do we deepen what each existing FH buys and expand into adjacent categories' (stationery, memorialization, pre-need tools, digital products)."),
    ("4 customer segments:\nBalanced · Delivery-Critical · Price-First · Value-Conscious",
     "Each segment requires a differentiated offer and retention strategy. Delivery-Critical and Price-First (highest churn risk) are most urgent to address. Balanced-Criteria (most receptive to full-service relationships) and Value-Conscious (open to premium if justified) are most receptive to offer expansion."),
]

critical_tensions = [
    ("FH IS the channel\nAND the constraint",
     "83% of consumer purchases flow through FHs. 62% of FHs guide brand selection. But FHs are under pricing pressure, staffing constraints, and declining volume. Batesville's growth depends on FH health — supplier investment in FH success is channel maintenance, not charity."),
    ("Consumers prioritize material;\nFHs prioritize price and delivery",
     "The two purchase logics are fundamentally different. The product that best serves a grieving family (wood, personalized, quality material) is not the same calculus that drives FH buying decisions (price, delivery speed, brand credibility). Batesville must satisfy both simultaneously."),
    ("Brand matters more to FHs\nthan to consumers",
     "Batesville brand utility is 17% of the FH purchase decision but only 9.8% of the consumer decision. Brand investment has asymmetric returns: it primarily retains FHs, not consumers. Marketing strategy should reflect this split across consumer and FH audiences."),
    ("Pre-need is the structural\ngrowth market — but At-Need is\ncurrent volume",
     "The planning gap (45% vs. 8%) makes the pre-need case compellingly. But At-Need consumers represent the majority of current volume. Batesville must simultaneously serve At-Need consumers through FH enablement while building pre-need infrastructure that shifts the consumer mix over time."),
    ("Post-service opportunity is real\nbut requires bypassing or re-routing\nthe FH relationship",
     "The FH exits after service. Post-service purchasing continues via Amazon/Etsy without FH mediation. Batesville can address this through FH re-engagement tools (keeping the FH in the loop) or through direct-to-consumer channels — each has different channel relationship implications."),
    ("$2,500 cliff constrains\nboth consumers AND FHs simultaneously",
     "Consumer utility drops above $2,500. FH price importance is 24.5% of their purchase decision. Batesville's portfolio pricing is simultaneously constrained from both sides of the channel — the consumer won't select above $2,500 without strong differentiation, and the FH won't stock it without clear margin justification."),
]

R5 = evidence_block(ws5, R5, "A.  CONSUMER BEHAVIOR FINDINGS", MED_BLUE, consumer_evidence)
R5 = evidence_block(ws5, R5, "B.  CUSTOMER (FUNERAL HOME) BEHAVIOR FINDINGS", TEAL, customer_evidence)
R5 = evidence_block(ws5, R5, "C.  CRITICAL TENSIONS", ORANGE, critical_tensions)

freeze(ws5, "A6")


# ═════════════════════════════════════════════════════════════════════════════
# Save
# ═════════════════════════════════════════════════════════════════════════════

output_path = "/home/user/Random/Batesville_Consumer_Journey_Dashboard.xlsx"
wb.save(output_path)
print(f"Saved: {output_path}")
