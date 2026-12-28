"""Converts Doers' real, messy "Report Card" register (Training Facilitaed /
Training Attended / Events / MoU Signed / Interns / Fellows sheets) into a
pre-filled draft of Yearbook Data Template.xlsx, so staff never have to
hand-type data that's already in their working register.

What it CAN auto-fill (reliable, structured columns exist):
- Stats + Timeline for any project found in the "Name of the Sessions
  Facilitated" column of Training Facilitaed (this column is already a clean
  controlled vocabulary: STEP4Schools, CLAP, BLS, ...).
- Tags (Partner Organisations) from MoU Signed's organisation names.
- Stats + a Quote-field fellows list for "Our Growing Team" from
  Interns/Fellows.

What it CANNOT auto-fill (not present in this register at all) and leaves
blank/flagged for a human:
- Quote text and page subtitles (these need narrative judgement).
- impact_delivery data like "215 road signs / 7 ambulances / state-district
  list" — Doers' register tracks training sessions, not physical deliveries,
  so that kind of data still comes from whoever ran the programme, same as
  it did for the 2026 Road Safety page.
- Training Attended and Events sheets — these are staff attending OTHER
  people's events, not Doers' own programme delivery, so they don't map to
  any of the 4 page archetypes yet. Not used by this script.

Run: python parse_report_card.py "Report Card Data_2026.xlsx" "Report Draft (auto-filled).xlsx"
"""
import sys
import datetime
from collections import defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

# ---------------------------------------------------------------------------
# EDIT HERE as Doers' own naming drifts year to year.
# Canonical project name -> substrings (lowercased) that identify it in the
# register's free-text / dropdown columns.
PROJECT_ALIASES = {
    "CLAP": ["clap"],
    "STEP4Schools": ["step4school", "step4community"],
    "Road Safety Project": ["road safety"],
    "School Safety": ["school safety"],
}

# Partner-organisation category heuristic, same grouping used on the 2026
# Partner Organisations page. Order matters — first match wins, so more
# specific keywords (e.g. "college") must come before generic ones that can
# appear inside a college's own name (e.g. "government").
CATEGORY_RULES = [
    ("EDUCATION",
     ["college", "school", "university", "vidyalaya", "mahavidhyalaya"]),
    ("GLOBAL EXPERTISE", ["icimod", "ceew", "council on energy"]),
    # Named NGOs/societies before the generic "foundation"/"insurance" rule below,
    # since e.g. "Sai Eternal Foundation" would otherwise get stolen by CORPORATE.
    ("CIVIL SOCIETY & NGOs",
     ["society", "ngo", "trax", "sai eternal", "helpage", "wash institute",
      "cawst", "water sanitation and hygiene"]),
    ("GOVERNMENT & PUBLIC INSTITUTIONS",
     ["govt", "government", "directorate", "hpu", "mshipa", "mgsipa", "sihfw",
      "hpsdrf", "forest dept", "panchayat", "municipal", "wing of forest"]),
    ("CORPORATE & CSR",  # most generic rule, checked last on purpose
     ["foundation", "insurance", "hexagon", "m3m", "sbi"]),
]

# Partner names are pulled from every sheet that names an outside
# organisation, not just MoU Signed — Doers' partner list (events attended,
# trainings co-run) is broader than who's signed a formal MoU.
PARTNER_SOURCES = [
    ("MoU Signed", 2),                              # Name of the Organisation/Institute
    ("Training Facilitaed", 5),                     # Organiser Institution/ Agency
    ("Training Attended", 3),                       # Organisation
    ("Events ", 3),                                 # Organisation
]
IGNORE_ORG_NAMES = {"doers"}

QUARTERS = [
    ((1, 1), (3, 31), "JAN–MAR"),
    ((4, 1), (6, 30), "APR–JUN"),
    ((7, 1), (9, 30), "JUL–SEP"),
    ((10, 1), (12, 31), "OCT–DEC"),
]

# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="0F2350")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
DATA_FONT = Font(name="Arial", size=11)
REVIEW_FILL = PatternFill("solid", fgColor="FFF9C4")  # yellow = needs a human look
THIN = Side(style="thin", color="D0D7E5")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ACCENTS = ["accent_1", "accent_2"]


def canonical_project(raw):
    if not raw:
        return None
    s = str(raw).strip().lower()
    for canon, keys in PROJECT_ALIASES.items():
        if any(k in s for k in keys):
            return canon
    return None


def categorize(name):
    s = str(name).lower()
    for cat, keys in CATEGORY_RULES:
        if any(k in s for k in keys):
            return cat
    return "UNCATEGORISED — please assign"


def quarter_label(d):
    """Returns (sort_key, label) so Timeline rows can be written in true
    chronological order, not alphabetical order on the label string."""
    if not isinstance(d, datetime.datetime):
        return None
    for i, ((m1, d1), (m2, d2), label) in enumerate(QUARTERS):
        start = datetime.date(d.year, m1, d1)
        end = datetime.date(d.year, m2, d2)
        if start <= d.date() <= end:
            return (d.year, i), f"{label} {d.year}"
    return None


def style_header(ws, ncols, row=1):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def write_row(ws, row_idx, values, review_cols=()):
    for i, v in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=i, value=v)
        cell.font = DATA_FONT
        cell.border = BORDER
        if i in review_cols:
            cell.fill = REVIEW_FILL


def autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def main(src_path, out_path):
    wb = openpyxl.load_workbook(src_path, data_only=True)
    warnings = []

    # ---- Training Facilitaed: aggregate per (project, quarter) ----
    tf = wb["Training Facilitaed"]
    agg = defaultdict(lambda: {"sessions": 0, "participants": 0, "venues": set()})
    totals = defaultdict(lambda: {"participants": 0, "venues": set()})
    unmapped = defaultdict(int)
    projects_seen = set()

    for r in range(2, tf.max_row + 1):
        course_name = tf.cell(row=r, column=2).value
        session_name = tf.cell(row=r, column=3).value
        date = tf.cell(row=r, column=7).value
        venue = tf.cell(row=r, column=8).value
        male = tf.cell(row=r, column=9).value or 0
        female = tf.cell(row=r, column=10).value or 0
        participants = tf.cell(row=r, column=11).value
        if participants is None:
            participants = (male or 0) + (female or 0)
        if not session_name and not course_name:
            continue

        proj = canonical_project(session_name) or canonical_project(course_name)
        if not proj:
            unmapped[session_name or course_name] += 1
            continue
        projects_seen.add(proj)
        totals[proj]["participants"] += participants or 0
        if venue:
            totals[proj]["venues"].add(venue)

        q = quarter_label(date)
        if q is None:
            warnings.append(f"Training Facilitaed row {r}: unparseable date {date!r}, "
                             f"excluded from the Timeline (still counted in totals).")
        else:
            sort_key, label = q
            key = (proj, sort_key, label)
            agg[key]["sessions"] += 1
            agg[key]["participants"] += participants or 0
            if venue:
                agg[key]["venues"].add(venue)

    # ---- Partners: merged from every sheet that names an outside org ----
    partners = {}  # normalized-lower -> (display_name, category)
    for sheet_name, col in PARTNER_SOURCES:
        if sheet_name not in wb.sheetnames:
            continue
        sh = wb[sheet_name]
        for r in range(2, sh.max_row + 1):
            org = sh.cell(row=r, column=col).value
            if not org:
                continue
            org = str(org).strip()
            # Only split the specific "Doers and <partner>" co-facilitation pattern —
            # a blanket split on " and " would wrongly cut single org names that
            # happen to contain "and" (e.g. "Water Sanitation and Hygiene Institute").
            if org.lower().startswith("doers and "):
                pieces = [org[len("Doers and "):]]
            else:
                pieces = [org]
            for piece in pieces:
                name = piece.strip().strip(",")
                key = name.lower()
                if not name or key in IGNORE_ORG_NAMES:
                    continue
                partners.setdefault(key, (name, categorize(name)))

    # MoU Signed also confirms a project exists even with zero training rows.
    mou = wb["MoU Signed"]
    for r in range(2, mou.max_row + 1):
        proj_raw = mou.cell(row=r, column=3).value
        proj = canonical_project(proj_raw)
        if proj:
            projects_seen.add(proj)

    # ---- Interns + Fellows: Our Growing Team ----
    interns_ws = wb["Interns "] if "Interns " in wb.sheetnames else wb.get("Interns")
    intern_rows = []
    state_col_candidates = [3, 5]  # applicant state, institution state
    states = set()
    for r in range(2, interns_ws.max_row + 1):
        name = interns_ws.cell(row=r, column=2).value
        if not name:
            continue
        intern_rows.append(r)
        for c in state_col_candidates:
            v = interns_ws.cell(row=r, column=c).value
            if v:
                states.add(str(v).strip())

    fellows_ws = wb["Fellows"]
    fellows = []
    for r in range(2, fellows_ws.max_row + 1):
        name = fellows_ws.cell(row=r, column=2).value
        if name:
            fellows.append(name.strip())

    # ======================================================================
    out = openpyxl.Workbook()

    # ---- Pages ----
    ws = out.active
    ws.title = "Pages"
    headers = ["page_name", "archetype", "title", "subtitle", "insert_after",
               "accent_color_1", "accent_color_2"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, len(headers))
    r = 2
    for proj in sorted(projects_seen):
        write_row(ws, r, [proj, "programme_overview", proj,
                           "EDIT ME — one-line subtitle", "EDIT ME — existing page title",
                           "", ""],
                  review_cols=(4, 5))
        r += 1
    write_row(ws, r, ["Partner Organisations", "tag_grid", "Partner Organisations",
                       "EDIT ME — one-line subtitle", "EDIT ME — existing page title", "", ""],
              review_cols=(4, 5))
    r += 1
    write_row(ws, r, ["Our Growing Team", "team_stats", "Our Growing Team",
                       "EDIT ME — one-line subtitle", "EDIT ME — existing page title", "", ""],
              review_cols=(4, 5))
    autosize(ws, [22, 20, 32, 42, 28, 16, 16])
    ws.freeze_panes = "A2"

    # ---- Stats ----
    ws = out.create_sheet("Stats")
    headers = ["page_name", "value", "label"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, len(headers))
    r = 2
    for proj in sorted(projects_seen):
        t = totals.get(proj)
        if not t:
            write_row(ws, r, [proj, "", "EDIT ME — no training data found for this project"],
                       review_cols=(2, 3))
            r += 1
            continue
        write_row(ws, r, [proj, t["participants"], "participants"])
        r += 1
        write_row(ws, r, [proj, len(t["venues"]), "schools / venues"])
        r += 1
    write_row(ws, r, ["Our Growing Team", len(intern_rows), "interns"])
    r += 1
    write_row(ws, r, ["Our Growing Team", len(states), "states & countries"])
    r += 1
    write_row(ws, r, ["Our Growing Team", len(fellows), "fellows onboarded"])
    r += 1
    autosize(ws, [22, 14, 34])
    ws.freeze_panes = "A2"

    # ---- Quote ----
    ws = out.create_sheet("Quote")
    headers = ["page_name", "quote_text"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, len(headers))
    r = 2
    for proj in sorted(projects_seen):
        write_row(ws, r, [proj, "EDIT ME — one highlighted sentence for this programme"],
                   review_cols=(2,))
        r += 1
    fellows_line = "  •  ".join(fellows) if fellows else "EDIT ME"
    write_row(ws, r, ["Our Growing Team", fellows_line])
    r += 1
    autosize(ws, [22, 80])
    ws.freeze_panes = "A2"

    # ---- Timeline ----
    ws = out.create_sheet("Timeline")
    headers = ["page_name", "date_label", "description", "color"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, len(headers))
    r = 2
    for proj in sorted(projects_seen):
        keys = sorted((k for k in agg if k[0] == proj), key=lambda k: k[1])
        for i, key in enumerate(keys):
            data = agg[key]
            desc = (f"{data['sessions']} session(s), {data['participants']} trained "
                    f"across {len(data['venues'])} venue(s).")
            write_row(ws, r, [proj, key[2], desc, ACCENTS[i % 2]])
            r += 1
    autosize(ws, [22, 20, 60, 14])
    ws.freeze_panes = "A2"

    # ---- Locations (register has no state/district delivery data — leave manual) ----
    ws = out.create_sheet("Locations")
    headers = ["page_name", "region", "location"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, len(headers))
    note = ws.cell(row=2, column=1,
                    value="The register has no state/district delivery data (e.g. signs, "
                          "ambulances) — fill this sheet by hand if a page needs it, same as "
                          "Road Safety 2026.")
    note.font = Font(name="Arial", italic=True, color="808080")
    ws.merge_cells("A2:C2")
    autosize(ws, [22, 20, 24])

    # ---- Tags (Partner Organisations) ----
    ws = out.create_sheet("Tags")
    headers = ["page_name", "category", "name", "icon"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, len(headers))
    r = 2
    for key in sorted(partners, key=lambda k: partners[k][0]):
        name, cat = partners[key]
        review = (2,) if cat.startswith("UNCATEGORISED") else ()
        write_row(ws, r, ["Partner Organisations", cat, name, ""], review_cols=review)
        r += 1
    autosize(ws, [22, 30, 36, 8])
    ws.freeze_panes = "A2"

    # ---- Review notes ----
    ws = out.create_sheet("Review Notes", 0)
    ws["A1"] = "Auto-filled from Report Card Data — please review before running the skill"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color="0F2350")
    ws.merge_cells("A1:B1")
    lines = [
        ("", ""),
        ("Yellow cells", "Need a quick human decision (a quote, a subtitle, which existing "
                          "page to insert after, or an uncategorised partner)."),
        ("Projects found", ", ".join(sorted(projects_seen)) or "(none)"),
        ("Training sessions NOT mapped to a project", str(sum(unmapped.values())) +
         (" — " + ", ".join(sorted(unmapped)[:8]) if unmapped else "")),
        ("Fix for unmapped sessions", "Add the missing keyword to PROJECT_ALIASES at the top "
                                       "of parse_report_card.py and re-run."),
        ("Interns parsed", str(len(intern_rows))),
        ("Distinct intern states/countries", str(len(states))),
        ("Fellows parsed", str(len(fellows))),
        ("Partners needing a category", str(sum(1 for _, c in partners.values()
                                                   if c.startswith("UNCATEGORISED")))),
        ("Not used by this script", "Training Attended and Events sheets — they're staff "
         "attending other people's events, not Doers' own programme delivery, so they don't "
         "map to any page archetype yet."),
        ("Check the Tags sheet for near-duplicates", "The register sometimes spells the same "
         "partner slightly differently across sheets (e.g. 'MSHIPA' vs 'MSHIPA, Fairlawn', or "
         "'M3M Foundation' vs 'Docc- M3M Foundation'). This script doesn't guess which rows "
         "are the same org — delete the extra row(s) by hand."),
    ]
    r = 3
    for a, b in lines:
        ws.cell(row=r, column=1, value=a).font = Font(name="Arial", bold=True)
        c2 = ws.cell(row=r, column=2, value=b)
        c2.font = DATA_FONT
        c2.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30
        r += 1
    autosize(ws, [34, 90])
    if warnings:
        ws.cell(row=r + 1, column=1, value="Data-quality warnings:").font = Font(name="Arial", bold=True)
        r += 2
        for w in warnings:
            ws.cell(row=r, column=1, value=w).font = DATA_FONT
            r += 1

    out.save(out_path)
    print(f"saved {out_path}")
    print(f"projects: {sorted(projects_seen)}")
    print(f"unmapped sessions: {dict(unmapped)}")
    print(f"partners needing category: "
          f"{[n for n, c in partners.values() if c.startswith('UNCATEGORISED')]}")


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else "Report Card Data_2026.xlsx"
    out = sys.argv[2] if len(sys.argv) > 2 else "Report Draft (auto-filled).xlsx"
    main(src, out)
