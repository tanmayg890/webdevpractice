# PA Blog Intelligence — Executive Web App

A premium, single-page **competitive-intelligence briefing** that turns
`PA_Blog_Analysis.xlsx` into an executive-grade experience, built on
**Google Apps Script** (HTML Service). Designed for a CEO who wants every
detail but no clutter.

> Every number, title, URL and tag in the app is generated **directly from
> the spreadsheet** by `build_data.py` — nothing is hand-typed, so the app
> and the sheet can never disagree.

---

## What's inside

| Section | What the executive sees |
|---|---|
| **Briefing** | Hero summary, the field by library size, and four data-driven takeaways (concentration, theme centre-of-gravity, PhonePe's consumer tilt, underserved segments). |
| **Landscape** | The 9-theme × 7-competitor heatmap (counts or share-of-mix), theme leadership, merchant-segment focus, and a segment × theme matrix. |
| **Competitors** | A deep-dive per competitor: KPI hero, theme mix, segment mix, and the **complete blog library** — every post, searchable and filterable by theme/relevance. |
| **Topic Library** | All **2,133 deduplicated topics**, filterable by theme, searchable, with "shared-only" whitespace mode and per-competitor coverage. |
| **Strategy** | The GTM blog pipeline: theme priorities, first-5 blogs, feedback rubrics, next-5 blogs, and the production calendar. |
| **Methodology** | MECE validation, classification methodology, the nine theme definitions, boundary rules, the reclassification log, and supporting evidence. |

### Why it feels fast
All analytical data is embedded at serve time (`Data.html`). After the first
load there are **zero server round-trips** — every section switch, search and
filter is instant. Long lists (e.g. Razorpay's 1,103 blogs) render
incrementally so the DOM stays light.

---

## Project files

```
Code.gs          doGet() + include() — serves the app
appsscript.json  manifest (web app, executes as deployer)
Index.html       page shell (loads fonts, includes the parts below)
Styles.html      design system (CSS)
Scripts.html     application logic (vanilla JS, no libraries)
Data.html        AUTO-GENERATED dataset — do not edit by hand
build_data.py    regenerates Data.html from the .xlsx (source of truth)
preview_build.py local-only: inlines includes into preview.html for testing
```

---

## Deploy to Google Apps Script

### Option A — clasp (recommended)
```bash
npm install -g @google/clasp
clasp login
clasp create --type webapp --title "PA Blog Intelligence"
# copy Code.gs, appsscript.json, Index.html, Styles.html,
# Scripts.html and Data.html into the clasp project folder
clasp push
clasp deploy
```
Open the deployment's **Web app URL** and share it with the CEO.

### Option B — manual (script.google.com)
1. Create a new project at <https://script.google.com>.
2. Add files matching the names above. In the editor, HTML files are added
   **without** the `.html` extension (e.g. file named `Index`, `Styles`,
   `Scripts`, `Data`). `Code.gs` is the script file.
3. Paste each file's contents.
4. **Deploy → New deployment → Web app**, *Execute as: Me*,
   *Who has access: Anyone* (or *Anyone within your org*).
5. Share the generated URL.

---

## Refreshing the data

When the spreadsheet changes, regenerate the embedded dataset:

```bash
python3 build_data.py /path/to/PA_Blog_Analysis.xlsx
# then re-push Data.html (clasp push, or paste it into the 'Data' file)
```

`build_data.py` reconciles every total on the way out (per-competitor blog
counts, YES totals, the theme matrix column totals, and the 2,133-topic
count), so a broken extract fails loudly instead of shipping silently.

---

## Local preview (no Apps Script needed)

```bash
python3 build_data.py        # writes Data.html
python3 preview_build.py     # writes preview.html (includes inlined)
# open preview.html in any browser
```
Note: `preview.html` is a throwaway build artifact (git-ignored). Google
Fonts require internet; offline it falls back to system fonts gracefully.
