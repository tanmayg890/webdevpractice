#!/usr/bin/env python3
"""
Generates Data.html (window.DATA = {...}) DIRECTLY from PA_Blog_Analysis.xlsx.

This script is the single source of truth for the app's data. Running it
guarantees byte-for-byte fidelity between the spreadsheet and the web app:
every number, title, URL and tag is read straight from the workbook -- nothing
is hand-transcribed.

Usage:  python3 build_data.py /path/to/PA_Blog_Analysis.xlsx
Output: Data.html  (an HtmlService include containing the embedded dataset)
"""
import openpyxl, json, sys, os

XLSX = sys.argv[1] if len(sys.argv) > 1 else \
    '/root/.claude/uploads/f38041a5-2fe2-51c5-a3a6-9dda9bd9b2c4/413c3dd0-PA_Blog_Analysis.xlsx'
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Data.html')

wb = openpyxl.load_workbook(XLSX, data_only=True)


def col(ws, min_c=2, max_c=None):
    """Return list of row tuples (1-indexed rows map to list index row-1)."""
    return list(ws.iter_rows(min_row=1, max_row=ws.max_row,
                             min_col=min_c, max_col=max_c or ws.max_column,
                             values_only=True))


# ---------------------------------------------------------------- COVER
ws = wb['Cover']
r = col(ws, 2, 7)
cover = {
    'title': r[1][0],            # B2
    'subtitle': r[2][0],         # B3
    'metrics': [],
}
# Key metrics rows: B7..B13 (index 6..12). Tuple = (B,C,D,E,F,G)
for i in range(6, 13):
    row = r[i]
    cover['metrics'].append({
        'name': row[0], 'homepage': row[1], 'total': row[2],
        'yes': row[3], 'no': row[4], 'pct': row[5],
    })
total_row = r[13]                # B14 TOTAL
cover['total'] = {'total': total_row[2], 'yes': total_row[3],
                  'no': total_row[4], 'pct': total_row[5]}

# ---------------------------------------------------------------- CONSOLIDATED
ws = wb['Consolidated']
r = col(ws, 2, 11)
COMPS = ['Razorpay', 'Cashfree', 'PayU', 'Easebuzz', 'ZaakPay', 'PhonePe', 'Paytm']


def find_row(rows, label, c=0):
    for i, row in enumerate(rows):
        if row[c] == label:
            return i
    return None

# Theme x competitor count matrix: header at "Theme" (B5 -> index 4)
hdr = find_row(r, 'Theme')
theme_matrix = []   # rows of {theme, counts:{comp:n}, total, pct}
i = hdr + 1
while i < len(r):
    row = r[i]
    if row[0] in (None, 'COLUMN TOTAL') or row[0] == 'PERCENTAGE MATRIX (Theme Count / Total YES per Competitor)':
        break
    theme_matrix.append({
        'theme': row[0],
        'counts': {COMPS[j]: row[1 + j] for j in range(7)},
        'total': row[8], 'pct': row[9],
    })
    i += 1
col_total_row = r[find_row(r, 'COLUMN TOTAL')]
col_totals = {COMPS[j]: col_total_row[1 + j] for j in range(7)}
col_totals['total'] = col_total_row[8]

# Percentage matrix
phdr = find_row(r, 'Theme %')
pct_matrix = []
i = phdr + 1
while i < len(r):
    row = r[i]
    if row[0] in (None, 'TOTAL %'):
        break
    pct_matrix.append({'theme': row[0],
                       'pct': {COMPS[j]: row[1 + j] for j in range(7)}})
    i += 1

# Segment distribution by theme
SEG_LABELS = None
shdr = find_row(r, 'all')   # first 'all' under SEGMENT DISTRIBUTION BY THEME header
# the header row right above contains 'Theme' + segment names
seg_theme_hdr = None
for i, row in enumerate(r):
    if row[0] == 'Theme' and row[1] == 'all':
        seg_theme_hdr = i
        break
seg_names = [r[seg_theme_hdr][k] for k in range(1, 10)]
seg_by_theme = []
i = seg_theme_hdr + 1
while i < len(r):
    row = r[i]
    if row[0] in (None, 'TOTAL'):
        if row[0] == 'TOTAL':
            seg_theme_total = {seg_names[k - 1]: row[k] for k in range(1, 10)}
        break
    seg_by_theme.append({'theme': row[0],
                         'segs': {seg_names[k - 1]: row[k] for k in range(1, 10)}})
    i += 1

# Segment distribution by competitor
seg_comp_hdr = None
for i, row in enumerate(r):
    if row[0] == 'Competitor' and row[1] == 'all':
        seg_comp_hdr = i
        break
seg_by_comp = []
i = seg_comp_hdr + 1
while i < len(r):
    row = r[i]
    if row[0] in (None, 'TOTAL'):
        break
    seg_by_comp.append({'name': row[0],
                        'segs': {seg_names[k - 1]: row[k] for k in range(1, 10)}})
    i += 1

consolidated = {
    'themeMatrix': theme_matrix, 'colTotals': col_totals,
    'pctMatrix': pct_matrix, 'segNames': seg_names,
    'segByTheme': seg_by_theme, 'segThemeTotal': seg_theme_total,
    'segByComp': seg_by_comp,
}

# ---------------------------------------------------------------- TOPIC LIBRARY
ws = wb['Topic Library']
r = col(ws, 2, 6)
tl_summary = []
for i in range(6, 16):           # rows 7..16 (themes + Other + TOTAL)
    row = r[i]
    if row[0]:
        tl_summary.append({'theme': row[0], 'unique': row[1], 'raw': row[2],
                           'dedup': row[3], 'multi': row[4]})
themes = []
cur = None
for row in r:
    b = row[0]
    if isinstance(b, str) and b.startswith('THEME:'):
        if cur:
            themes.append(cur)
        name = b.split('|')[0].replace('THEME:', '').strip()
        cur = {'name': name, 'header': b, 'definition': None, 'topics': []}
    elif cur is not None:
        if isinstance(b, str) and b.startswith('DEFINITION'):
            cur['definition'] = row[1]
        elif isinstance(b, (int, float)) and row[1]:
            # [title, coveredBy, urls]
            cur['topics'].append([row[1], row[2], row[3]])
if cur:
    themes.append(cur)
topic_library = {'summary': tl_summary, 'themes': themes}

# ---------------------------------------------------------------- BLOG PRIORITY (GTM)
ws = wb['Blog Priority']
r = col(ws, 2, 6)
gtm = {'title': r[1][0], 'subtitle': r[2][0]}
# 1. Theme selection logic
h = find_row(r, 'Theme')
sel = []
i = h + 1
while i < len(r) and r[i][0]:
    row = r[i]
    sel.append({'theme': row[0], 'priority': row[1], 'why': row[2],
                'fit': row[3], 'credibility': row[4]})
    i += 1
gtm['themeSelection'] = sel
# 2 & 4. blog lists (two '#'-headed tables). first5 has 'Rationale', next5 'Condition to Deploy'
def is_num(v):
    return isinstance(v, (int, float)) or (isinstance(v, str) and v.strip().isdigit())


blog_tables = []
for i, row in enumerate(r):
    if row[0] == '#':
        last_col = row[4]    # E header label
        items = []
        j = i + 1
        while j < len(r) and is_num(r[j][0]):
            rr = r[j]
            items.append({'n': str(rr[0]), 'title': rr[1], 'theme': rr[2],
                          'segment': rr[3], 'note': rr[4]})
            j += 1
        blog_tables.append({'noteLabel': last_col, 'items': items})
gtm['first5'] = blog_tables[0]['items']
gtm['next5'] = blog_tables[1]['items'] if len(blog_tables) > 1 else []
# 3. rubrics
h = find_row(r, 'Metric')
rub = []
i = h + 1
while i < len(r) and r[i][0]:
    row = r[i]
    rub.append({'metric': row[0], 'target': row[1], 'below': row[2], 'above': row[3]})
    i += 1
gtm['rubrics'] = rub
# 5. production calendar
h = find_row(r, 'Month')
cal = []
i = h + 1
while i < len(r) and r[i][0]:
    row = r[i]
    cal.append({'month': row[0], 'blogs': row[1], 'themes': row[2],
                'segments': row[3], 'focus': row[4]})
    i += 1
gtm['calendar'] = cal

# ---------------------------------------------------------------- AUDIT / METHODOLOGY
ws = wb['Audit Logs']
r = col(ws, 2, 11)


def kv_block(rows, start_label, stop_labels):
    out = []
    started = False
    for row in rows:
        if row[0] == start_label:
            started = True
            continue
        if started:
            if row[0] in stop_labels or (row[0] is None and row[1] is None):
                if row[0] in stop_labels:
                    break
                # blank row inside? stop
                break
            if row[0] is not None:
                out.append({'k': row[0], 'v': row[1]})
    return out


audit = {'title': r[1][0], 'subtitle': r[2][0]}
audit['validation'] = kv_block(r, 'MECE VALIDATION RESULTS', {'SEGMENT CLASSIFICATION METHODOLOGY'})
audit['methodology'] = kv_block(r, 'SEGMENT CLASSIFICATION METHODOLOGY', {'MECE FIX BREAKDOWN'})
# Fix breakdown (Change/Details)
h = find_row(r, 'Change')
fixes = []
i = h + 1
while i < len(r):
    row = r[i]
    if row[0] is None:
        break
    fixes.append({'change': row[0], 'details': row[1]})
    i += 1
audit['fixes'] = fixes
# Theme definitions
defs = []
h = find_row(r, 'FINAL MECE THEME DEFINITIONS')
i = h + 1
while i < len(r):
    row = r[i]
    if row[0] is None:
        break
    defs.append({'theme': row[0], 'definition': row[1]})
    i += 1
audit['themeDefs'] = defs
# Boundary rules (col C strings under KEY BOUNDARY RULES)
rules = []
h = find_row(r, 'KEY BOUNDARY RULES')
i = h + 1
while i < len(r):
    row = r[i]
    if row[0] == 'SEGMENT SUMMARY ACROSS COMPETITORS':
        break
    if row[1] and isinstance(row[1], str):
        rules.append(row[1].strip())
    i += 1
audit['boundaryRules'] = rules
# Supporting files (col C strings under SUPPORTING FILES)
files = []
h = find_row(r, 'SUPPORTING FILES')
if h is not None:
    for row in r[h + 1:]:
        if row[1] and isinstance(row[1], str):
            files.append(row[1].strip())
audit['supportingFiles'] = files

# ---------------------------------------------------------------- PER-COMPETITOR
competitors = {}
for name in COMPS:
    ws = wb[name]
    r = col(ws, 2, 7)
    subtitle = r[2][0]   # B3
    # theme summary
    h = find_row(r, 'Theme')
    themes_c = []
    i = h + 1
    while i < len(r):
        row = r[i]
        if row[0] in (None, 'TOTAL YES', 'TOTAL NO', 'GRAND TOTAL'):
            break
        themes_c.append({'theme': row[0], 'count': row[1], 'pct': row[2],
                         'examples': row[3]})
        i += 1
    totals = {}
    for lbl in ['TOTAL YES', 'TOTAL NO', 'GRAND TOTAL']:
        ix = find_row(r, lbl)
        if ix is not None:
            totals[lbl] = r[ix][1]
    # segment tag distribution
    h = find_row(r, 'Segment Tag')
    segs = []
    if h is not None:
        i = h + 1
        while i < len(r):
            row = r[i]
            if row[0] in (None, 'COMPLETE BLOG LIST'):
                break
            segs.append({'tag': row[0], 'count': row[1], 'pct': row[2]})
            i += 1
    # complete blog list  header '#'
    h = find_row(r, '#')
    blogs = []
    if h is not None:
        for row in r[h + 1:]:
            if row[0] is None:
                continue
            # (#, URL, Title, SMB_RELEVANT, Theme, Segment_tags)
            blogs.append([row[1], row[2], row[3], row[4], row[5]])
    competitors[name] = {
        'name': name, 'subtitle': subtitle,
        'themes': themes_c, 'totals': totals, 'segments': segs, 'blogs': blogs,
    }

# ---------------------------------------------------------------- ASSEMBLE
DATA = {
    'meta': {
        'generated': 'from PA_Blog_Analysis.xlsx',
        'period': 'June 2025',
    },
    'cover': cover,
    'consolidated': consolidated,
    'topicLibrary': topic_library,
    'gtm': gtm,
    'audit': audit,
    'competitors': competitors,
    'compOrder': COMPS,
}

payload = json.dumps(DATA, ensure_ascii=False, separators=(',', ':'))
html = ('<!-- AUTO-GENERATED by build_data.py from PA_Blog_Analysis.xlsx. '
        'Do not edit by hand. -->\n'
        '<script>\nwindow.DATA = ' + payload + ';\n</script>\n')
with open(OUT, 'w', encoding='utf-8') as f:
    f.write(html)

print('Wrote', OUT)
print('Payload bytes:', len(payload))
print('Competitors:', {k: len(v['blogs']) for k, v in competitors.items()})
print('Topic themes:', [(t['name'], len(t['topics'])) for t in themes])
print('GTM first5:', len(gtm['first5']), 'next5:', len(gtm['next5']),
      'rubrics:', len(gtm['rubrics']), 'calendar:', len(gtm['calendar']))
print('Audit defs:', len(audit['themeDefs']), 'rules:', len(audit['boundaryRules']),
      'fixes:', len(audit['fixes']), 'files:', len(audit['supportingFiles']))
