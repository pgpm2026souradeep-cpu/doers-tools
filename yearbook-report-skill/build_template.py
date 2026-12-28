"""Builds Yearbook Data Template.xlsx — the fillable input for the
doers-yearbook-report skill. Run once to (re)generate the template;
not needed by end users, kept here so the template can be rebuilt if
the schema changes.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

HEADER_FILL = PatternFill("solid", fgColor="0F2350")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
INPUT_FONT = Font(name="Arial", color="0000FF", size=11)
EXAMPLE_FONT = Font(name="Arial", italic=True, color="808080", size=11)
TITLE_FONT = Font(name="Arial", bold=True, size=14, color="0F2350")
BODY_FONT = Font(name="Arial", size=11)
THIN = Side(style="thin", color="D0D7E5")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, ncols, row=1):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ---------------------------------------------------------------- Instructions
ws = wb.active
ws.title = "Instructions"
ws["A1"] = "Doers Yearbook Report — Data Template"
ws["A1"].font = Font(name="Arial", bold=True, size=16, color="0F2350")
ws.merge_cells("A1:D1")

lines = [
    ("", ""),
    ("How this works", ""),
    ("Fill in the sheets below (blue text = example values to replace; black = your "
     "real data). Every sheet is linked by page_name — use the exact same page_name "
     "spelling across all sheets for one page.", ""),
    ("Give this file to Claude (in the DOCC project) and say: "
     "\"build the yearbook report from this Excel\". It will add one new deck page "
     "per row in the Pages sheet, styled to match the existing report, and export "
     "the final PDF.", ""),
    ("", ""),
    ("Sheet", "What it's for"),
    ("Pages", "One row per new page: its title, subtitle, which existing page to put it after, "
              "and which of the 4 layout types (archetype) to use."),
    ("Stats", "Up to 2 headline numbers per page (e.g. '84' / 'schools')."),
    ("Quote", "One optional highlighted sentence per page."),
    ("Timeline", "For archetype=programme_overview: one row per phase/milestone."),
    ("Locations", "For archetype=impact_delivery: one row per state/district delivered to."),
    ("Tags", "For archetype=tag_grid: one row per partner/organisation, grouped by category."),
    ("", ""),
    ("Archetypes (layout types) — pick one per page in the Pages sheet:", ""),
    ("programme_overview", "2 stat circles + a quote card + a timeline (used for CLAP, STEP4Schools)"),
    ("impact_delivery", "1 stat circle + an info card + a 2-column location list (used for Road Safety)"),
    ("tag_grid", "Categorised pill/tag grid (used for Partner Organisations)"),
    ("team_stats", "A row of stat columns + one highlight banner (used for Our Growing Team)"),
    ("", ""),
    ("Adding a brand-new programme next year?", "Just add a new row to Pages with a new "
     "page_name, plus matching rows in Stats/Quote/Timeline/Locations/Tags. No redesign needed."),
    ("Need a layout that isn't one of the 4 above?", "Tell Claude directly — it will design it once "
     "and can add it as a 5th archetype for next time."),
]
r = 3
for a, b in lines:
    ws.cell(row=r, column=1, value=a).font = BODY_FONT if r > 6 else Font(name="Arial", bold=True, size=12, color="0F2350")
    ws.cell(row=r, column=2, value=b).font = BODY_FONT
    ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
autosize(ws, [32, 70])
for row in ws.iter_rows(min_row=3, max_row=r):
    ws.row_dimensions[row[0].row].height = 30

# ---------------------------------------------------------------- Pages
ws = wb.create_sheet("Pages")
headers = ["page_name", "archetype", "title", "subtitle", "insert_after",
           "accent_color_1", "accent_color_2"]
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header(ws, len(headers))
example = ["Road Safety 2027", "impact_delivery", "Road Safety Initiative — Phase 2",
           "150 more road signs installed across 3 new states.", "Road Safety Initiative",
           "#e8792b", "#1d4ed8"]
for i, v in enumerate(example, start=1):
    c = ws.cell(row=2, column=i, value=v)
    c.font = EXAMPLE_FONT
    c.border = BORDER
autosize(ws, [20, 20, 32, 42, 24, 16, 16])
ws.freeze_panes = "A2"

# ---------------------------------------------------------------- Stats
ws = wb.create_sheet("Stats")
headers = ["page_name", "value", "label"]
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header(ws, len(headers))
rows = [
    ["Road Safety 2027", "150", "signs installed"],
    ["Road Safety 2027", "3", "new states"],
]
for r_i, row in enumerate(rows, start=2):
    for i, v in enumerate(row, start=1):
        c = ws.cell(row=r_i, column=i, value=v)
        c.font = EXAMPLE_FONT
        c.border = BORDER
autosize(ws, [20, 14, 24])
ws.freeze_panes = "A2"

# ---------------------------------------------------------------- Quote
ws = wb.create_sheet("Quote")
headers = ["page_name", "quote_text"]
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header(ws, len(headers))
c = ws.cell(row=2, column=1, value="Road Safety 2027")
c.font = EXAMPLE_FONT
c.border = BORDER
c = ws.cell(row=2, column=2,
            value="Building on 2026's rollout, the programme expanded into 3 more states "
                  "with SBI General Insurance.")
c.font = EXAMPLE_FONT
c.border = BORDER
autosize(ws, [20, 70])
ws.freeze_panes = "A2"

# ---------------------------------------------------------------- Timeline
ws = wb.create_sheet("Timeline")
headers = ["page_name", "date_label", "description", "color"]
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header(ws, len(headers))
rows = [
    ["CLAP 2027", "JAN–MAR 2027", "Two more colleges onboarded; 400 students trained.", "accent_1"],
    ["CLAP 2027", "APR–JUN 2027", "First cross-college safety drill held.", "accent_2"],
]
for r_i, row in enumerate(rows, start=2):
    for i, v in enumerate(row, start=1):
        c = ws.cell(row=r_i, column=i, value=v)
        c.font = EXAMPLE_FONT
        c.border = BORDER
autosize(ws, [20, 20, 55, 14])
ws.freeze_panes = "A2"

# ---------------------------------------------------------------- Locations
ws = wb.create_sheet("Locations")
headers = ["page_name", "region", "location"]
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header(ws, len(headers))
rows = [
    ["Road Safety 2027", "Punjab", "Amritsar"],
    ["Road Safety 2027", "Haryana", "Gurugram"],
]
for r_i, row in enumerate(rows, start=2):
    for i, v in enumerate(row, start=1):
        c = ws.cell(row=r_i, column=i, value=v)
        c.font = EXAMPLE_FONT
        c.border = BORDER
autosize(ws, [20, 20, 24])
ws.freeze_panes = "A2"

# ---------------------------------------------------------------- Tags
ws = wb.create_sheet("Tags")
headers = ["page_name", "category", "name", "icon"]
for i, h in enumerate(headers, start=1):
    ws.cell(row=1, column=i, value=h)
style_header(ws, len(headers))
rows = [
    ["Partner Organisations 2027", "CORPORATE & CSR", "New Corp Foundation", "🤝"],
    ["Partner Organisations 2027", "EDUCATION", "New Govt. College", "🎓"],
]
for r_i, row in enumerate(rows, start=2):
    for i, v in enumerate(row, start=1):
        c = ws.cell(row=r_i, column=i, value=v)
        c.font = EXAMPLE_FONT
        c.border = BORDER
autosize(ws, [26, 26, 28, 10])
ws.freeze_panes = "A2"

wb.save("Yearbook Data Template.xlsx")
print("saved")
