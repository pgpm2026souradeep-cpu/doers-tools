---
name: doers-yearbook-report
description: Build or update the Doers NGO yearbook report (a Canva deck) from either Doers' real "Report Card" register (Training Facilitaed/Attended, Events, MoU Signed, Interns, Fellows sheets) or the clean "Yearbook Data Template.xlsx". Use whenever the user provides/updates either of these Excel files and asks to build, update, or refresh the Doers yearbook / annual report / programme report in Canva. Produces a full set of visually consistent programme pages in the existing Canva design, then exports the PDF.
---

# Doers Yearbook Report Builder

Turns a filled Excel workbook into finished pages in the Doers Canva yearbook deck,
matching the established visual language (colors, fonts, card layouts), with no manual
design work. Built from the 2026 yearbook (design id `DAHcAaNRWWE`), which is the
reference/base deck to keep duplicating or extending each year.

## Inputs you need before starting

1. The target Canva design id (ask the user, or reuse the last one they mentioned —
   check `docc-submission-source.md` / project memory first).
2. Data, in ONE of two forms:
   - **Doers' real working file** — their "Report Card" register (sheets like
     `Training Facilitaed`, `Training Attended`, `Events`, `MoU Signed`, `Interns`,
     `Fellows`; exact sheet/column names may drift year to year). This is the normal
     case — Doers should never have to hand-type data into a separate file.
   - The clean `Yearbook Data Template.xlsx` filled in directly (rare — only if
     there's no Report Card register available, or for data the register can't
     capture, like a page's narrative quote or its sign/ambulance-type delivery
     counts).

### Step 0 — if given the raw Report Card register

Run the converter first, then hand its output to steps 1–6 below as if it were a
filled `Yearbook Data Template.xlsx`:

```
python parse_report_card.py "<path to Report Card xlsx>" "Report Draft (auto-filled).xlsx"
```

It auto-fills what the register reliably contains: Stats + Timeline per project
(grouped by the register's own "Name of the Sessions Facilitated" column, which is
already a clean controlled vocabulary — don't re-parse free-text course names unless
that column is missing), Tags for Partner Organisations (merged from every sheet that
names an outside org — MoU Signed, Training Facilitaed's organiser column, Training
Attended, Events — not just MoU, since Doers' real partner list is broader than who's
signed a formal MoU), and Stats/fellows-list for "Our Growing Team" from
Interns/Fellows.

It leaves blank/yellow-flagged exactly what the register can't answer: quote text,
page subtitles, which existing page to insert after, a handful of partner names it
couldn't categorise, and anything needing physical-delivery data (signs, ambulances,
state/district lists) that the register simply doesn't track. **Tell the user to do a
quick review pass on the yellow cells and the output's "Review Notes" sheet before you
build any pages** — don't silently invent subtitles, quotes, or page order yourself.

If sheet or column names have changed since this was written (the register is a
living file — expect typos like "Facilitaed" to get fixed eventually, columns to be
added/reordered), open `parse_report_card.py`, re-point the column indices /
`PROJECT_ALIASES` / `PARTNER_SOURCES` near the top to match, and re-run. Don't
silently guess at a changed layout — if more than a couple of columns moved, read the
new header row back to the user and confirm the mapping first.

If the script reports unmapped training sessions (session names it couldn't match to
a known project), that's often correct — one-off trainings (CPR, BLS, DRR workshops)
genuinely aren't tied to one of the named programmes. Only add a new alias to
`PROJECT_ALIASES` if the user confirms a cluster of them really does belong to an
existing or new programme.

## Excel schema (long/repeatable format — this is what makes it future-proof)

Every sheet is keyed by `page_name`, a short unique label the user picks per page
(e.g. "CLAP", "STEP4Schools", "Road Safety 2027"). Adding a brand-new programme next
year is just adding more rows under a new `page_name` — never a new sheet, never a
design change.

- **Pages** (one row per page): `page_name`, `archetype`, `title`, `subtitle`,
  `insert_after` (the `page_name` or exact existing page title to insert after),
  `accent_color_1`, `accent_color_2` (hex, e.g. `#2f9e52` / `#e8792b` — pick two from
  the palette below, or leave blank to reuse the deck's default blue/orange).
- **Stats** (0–2 rows per page_name): `page_name`, `value` (e.g. "84", "215"), `label`
  (e.g. "schools", "states covered").
- **Quote** (0–1 row per page_name): `page_name`, `quote_text`.
- **Timeline** (0–N rows per page_name, used by archetype `programme_overview`):
  `page_name`, `date_label`, `description`, `color` (hex or "accent_1"/"accent_2").
- **Locations** (0–N rows per page_name, used by archetype `impact_delivery`):
  `page_name`, `region`, `location` (rendered as "Region — Location").
- **Tags** (0–N rows per page_name, used by archetype `tag_grid`): `page_name`,
  `category` (e.g. "GOVERNMENT & PUBLIC INSTITUTIONS"), `name`, `icon` (optional emoji).

`archetype` must be one of the four below. If a user's request doesn't fit any of
them, say so explicitly and propose a fifth archetype rather than forcing a fit —
then add it to this file once approved, so it's reusable next time too.

## Page archetypes (exact layout to replicate)

All coordinates assume the deck's standard 1920×1080 page. Build each new page with
`edit-design` (`add_page` background_color `#f4f8ff`, then `reorder_page` using
`insert_after`), always in one open transaction per page, `finalize: "commit"` only
after a `design_content` read confirms the page landed where expected (see Gotchas).

Common chrome, every archetype:
- Background photo via `insert_fill` (reuse an existing deck photo's mediaId unless
  the user supplies a new one), top=-180 left=0 width=1920 height=1440.
- Wash shape `insert_shape`, color `#f4f8ff`, opacity 0.55, full 1920×1080.
- Four `#e8792b` (or `accent_color_1`) 10px border bars at the four edges.
- Title: fontSize 64, bold, color `#0f2350`, top=70 left=96 width=1700.
- Subtitle: fontSize 28, normal, color `#334155`, top=164.

### `programme_overview` (CLAP / STEP4Schools pattern)
- Up to 2 stat circles (200×200, cornerRounding 100) at top=232, left=330 and left=580,
  colors = accent_1 (green `#2f9e52` default) / accent_2 (orange `#e8792b` default).
  Value text fontSize 44–48 bold white centered; label fontSize 27 white centered.
- Quote card: blue `#1d4ed8` (or accent_2) rounded rect (cornerRounding 20),
  836×200, top=232 left=900; body text fontSize 26 bold white.
- Timeline card: white rounded rect (cornerRounding 18), 1728×500, top=480 left=96.
  One row per Timeline entry, ~93px apart starting top=505:
  - accent bar: width=95 height=8, **left=165** (left margin — must NOT share a column
    with the text, see Gotchas).
  - date label: fontSize 26 bold, color = row's `color`, **left=290** width=280.
  - description: fontSize 26 normal, color `#16213d`, **left=590** width=1170.

### `impact_delivery` (Road Safety pattern)
- One stat circle (red or accent_1), 200×200, top with "value"/"label" as above.
- Info card to its right: white rounded rect, heading (bold, accent color) + body text.
- Below, a white rounded rect (1728×450, cornerRounding 18) with a small bold header
  in accent_1, then Locations rendered in two columns (left=140 and left=1000),
  fontSize 28 bold `#0f2350`, ~75px row spacing.

### `tag_grid` (Partner Organisations pattern)
- Rounded-pill shapes grouped under bold category headers (color accent_1), each pill
  colored per category (reuse the deck's category→color mapping: government=blue,
  education=green, corporate/CSR=orange, civil society=purple, global=teal, unless
  the user's Tags rows specify otherwise).

### `team_stats` (Our Growing Team pattern)
- N stat columns in a row (icon/value/label triples), plus one dark navy banner card
  (`#0f2350`-ish) for a highlighted list (e.g. named fellows), plus a small italic
  footnote in muted gray if the user supplies one.

## Palette (reuse exactly; only vary which role gets which color)

`#0f2350` navy (titles/footnotes) · `#334155` slate (subtitles) · `#1d4ed8` blue ·
`#2f9e52` green · `#e8792b` orange · `#9333ea` purple · `#16213d` dark navy (body text
on white cards) · `#f4f8ff` pale wash (page background) · `#16a34a`/other accents only
if the user explicitly asks for a new program color family.

## Workflow

1. Read the Excel (pandas/openpyxl, or the Step 0 draft output) into the five sheets above.
2. Read the current Canva design (`read-design`, `filter.fields: ["design_content"]`)
   to find anchor page ids for each `insert_after` value (match by title text).
3. For each `page_name` in Pages, in document order of `insert_after`: open one
   transaction, `add_page`, `reorder_page`, build the chrome + archetype blocks per
   the spec above, `format_text` every `add_text` call immediately after adding it
   (new text defaults to plain 16px black), verify via a `design_content` read scoped
   to the new page's index, then `finalize: "commit"`.
4. After all pages are built, do a full-deck consistency pass: read thumbnails for
   every page and check for overlap, illegible text, or stray placeholder content.
5. `export-design` (`{"type": "pdf", "export_quality": "pro"}`), download the PDF
   with curl into the project's Resources folder (reuse the existing canonical
   filename if the user has one; if the download fails with a write error, the file
   is likely open elsewhere — save as a new filename instead and say so).
6. Deliver the PDF with `SendUserFile` and a short caption naming what changed.

## Known gotchas (hard-won, don't re-debug these)

- **`page_metadata` goes stale mid-transaction.** After `add_page` + `reorder_page`
  inside an open transaction, `read-design` with `filter.fields: ["page_metadata"]`
  can return the pre-edit page order. Always verify with `filter.fields:
  ["design_content"]` instead while a transaction is open.
- **Accent bar must not share a column with its text.** The bar sits in the left
  margin (`left=165`); the date label starts at `left=290` and description at
  `left=590`. Putting the bar at the same `left` as the text renders it as a
  strikethrough through the text.
- **Canva thumbnails can return a stale cached fallback** (URL param
  `fallbackstale=T`) right after a commit. Don't trust a thumbnail alone to prove an
  edit landed — cross-check with a `design_content` read of that page.
- **`insert_shape` takes `page_id` + `path` + `view_box_width/height`**, not
  `page_index` — a common copy-paste mistake from `insert_fill`/`add_text` calls.
- **`add_text` never carries formatting.** Every new text element needs an
  immediate follow-up `format_text` call or it renders as 16px black.
- **File-lock on export:** if overwriting the canonical PDF filename fails (curl
  write error), the file is probably open in a viewer on the user's machine — save to
  a new filename instead of fighting the lock, and tell the user why.

## When a request doesn't fit

If the user asks for a layout that isn't one of the four archetypes (a map, a photo
grid, a chart), don't force the Excel schema to cover it — build it once by hand as
in the original session, then come back and add it here as a fifth archetype so it's
reusable going forward.
