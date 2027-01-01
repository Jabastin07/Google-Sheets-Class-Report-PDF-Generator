"""
Class report -> PDF  (layout and structure detected from the VALUES in the sheet)

Usage:
    python class_report.py                         # uses the defaults below
    python class_report.py "SHEET NAME" creds.json out.pdf

Nothing depends on heading names or on a fixed column order:
  * student rows are found by their values (numbers + a name)
  * every column is classified from its values:
        serial / register number / name / text  -> "info" columns (any order, any count)
        numbers (marks, attendance ...)         -> "data" columns
  * the 1-2 header rows are the rows directly above the first student
  * subject groups are worked out from where the subject names sit:
        name in the 1st column, in the 2nd column, or a subject with a single column
  * faculty block = the row containing the word "faculty" (+ rows under it)
  * signature row = the row containing coordinator / HOD / principal ...
  * letterhead = every line above the header rows
"""
import re
import sys
from xml.sax.saxutils import escape

import gspread
from google.oauth2.service_account import Credentials
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, PageBreak, Spacer, Paragraph,
)
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER

# ----------------------------------------------------------------------------
# SETTINGS (only about WHERE the data is - never about layout)
# ----------------------------------------------------------------------------
SHEET_NAME = "I IA REPORT TO PDF"
CREDS_FILE = "credentialsIA.json"
OUTPUT_FILE = "DS_report_sem5-1.pdf"
WORKSHEET = None               # None = first tab, or e.g. "Sheet2"
DROP_EMPTY_SUBJECTS = True     # drop subjects that have no marks for anyone

if len(sys.argv) > 1:
    SHEET_NAME = sys.argv[1]
if len(sys.argv) > 2:
    CREDS_FILE = sys.argv[2]
if len(sys.argv) > 3:
    OUTPUT_FILE = sys.argv[3]

# ----------------------------------------------------------------------------
# LOAD SHEET
# ----------------------------------------------------------------------------
scope = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]
creds = Credentials.from_service_account_file(CREDS_FILE, scopes=scope)
client = gspread.authorize(creds)
book = client.open(SHEET_NAME)
sheet = book.worksheet(WORKSHEET) if WORKSHEET else book.sheet1
data = sheet.get_all_values()
if not data:
    raise SystemExit("The sheet is empty.")

# ----------------------------------------------------------------------------
# SMALL HELPERS
# ----------------------------------------------------------------------------
NUM_RE = re.compile(r"^\d+(\.\d+)?$")
REG_RE = re.compile(r"^[A-Za-z]*\d{6,}[A-Za-z0-9]*$")
SIGN_RE = re.compile(
    r"\b(class\s+coordinators?|coordinator|hod|head\s+of\s+(the\s+)?department|"
    r"principal|signature|dean)\b", re.I)


def blank(v):
    return v is None or not str(v).strip()


def is_num(v):
    return bool(NUM_RE.match(v.strip()))


def has_alpha(v):
    return any(ch.isalpha() for ch in v)


def pad(row, n):
    row = list(row)
    if len(row) < n:
        row += [""] * (n - len(row))
    return row[:n]


def norm(v):
    """Letters only, lower case: 'ATT.\\nHRS\\n( 32)' -> 'atthrs'"""
    return re.sub(r"[^a-z]", "", (v or "").lower())


def heal(text):
    """'Sl.\\nN\\no' (typed one letter per line in the sheet) -> 'Sl.No'."""
    out = []
    for p in text.strip().split("\n"):
        p = p.strip()
        if out and len(p) <= 1:
            out[-1] += p
        else:
            out.append(p)
    return "\n".join(out)


def first_nonblank(row, cols):
    for c in cols:
        if not blank(row[c]):
            return row[c].strip()
    return ""


W = max(len(r) for r in data)
data = [pad(r, W) for r in data]


def n_numeric(row):
    return sum(1 for v in row if not blank(v) and is_num(v))


def n_alpha(row):
    return sum(1 for v in row if not blank(v) and not is_num(v) and has_alpha(v))


def is_faculty_row(row):
    return any("faculty" in v.lower() for v in row)


def is_signature_row(row):
    return bool(SIGN_RE.search(" ".join(row)))


def student_like(row, strict=False):
    nn, na = n_numeric(row), n_alpha(row)
    if strict:
        return nn >= 2 and na >= 1
    return nn >= 2 or (nn >= 1 and na >= 1)


# ----------------------------------------------------------------------------
# 1) FIND STUDENT ROWS / FACULTY BLOCK / SIGNATURE BY THEIR VALUES
# ----------------------------------------------------------------------------
data_start = next((r for r, row in enumerate(data) if student_like(row, strict=True)), None)
if data_start is None:
    raise SystemExit("Could not find any student rows (rows with numbers and a name).")

students, faculty_raw, sig_texts = [], None, []
i = data_start
while i < len(data):
    row = data[i]
    if student_like(row):
        students.append(row)
        i += 1
        continue
    if is_signature_row(row):
        sig_texts = [v.strip() for v in row if v.strip()]
        break
    if is_faculty_row(row):
        j, block = i + 1, [row]
        while j < len(data):
            nxt = data[j]
            if student_like(nxt) or is_signature_row(nxt) or is_faculty_row(nxt):
                break
            block.append(nxt)
            j += 1
        while len(block) > 1 and all(blank(v) for v in block[-1]):
            block.pop()
        if faculty_raw is None:
            faculty_raw = block
        i = j
        continue
    i += 1

if faculty_raw is None:
    faculty_raw = [[""] * W]

# ----------------------------------------------------------------------------
# 2) CLASSIFY EVERY COLUMN FROM ITS VALUES
# ----------------------------------------------------------------------------
def classify(c, first_value_col):
    vals = [s[c].strip() for s in students if not blank(s[c])]
    n = len(vals)
    if n == 0:
        return "blank"
    if sum(1 for v in vals if REG_RE.match(v)) / n >= 0.8:
        return "register"
    nums = [v for v in vals if is_num(v)]
    if len(nums) == n and all(v.isdigit() for v in nums):
        ints = [int(v) for v in nums]
        consecutive = all(b - a == 1 for a, b in zip(ints, ints[1:]))
        if consecutive and (n >= 4 or (ints[0] == 1 and c == first_value_col)):
            return "serial"
    if sum(1 for v in vals if sum(ch.isalpha() for ch in v) >= 2) / n >= 0.6 \
            and len(nums) / n < 0.5:
        return "name"
    if len(nums) / n >= 0.5:
        return "data"
    avg_len = sum(len(v) for v in vals) / n
    return "text" if avg_len > 3 else "data"


first_value_col = next((c for c in range(W) if any(not blank(s[c]) for s in students)), 0)
roles = [classify(c, first_value_col) for c in range(W)]
is_info_role = lambda r: r in ("serial", "register", "name", "text")

# ----------------------------------------------------------------------------
# 3) HEADER ROWS = the 1-2 rows directly above the first student
# ----------------------------------------------------------------------------
r = data_start - 1
while r >= 0 and data_start - r <= 3 and all(blank(v) for v in data[r]):
    r -= 1
data_like_cols = [c for c in range(W) if roles[c] in ("data", "blank")]


def n_data_cells(row):
    return sum(1 for c in data_like_cols if not blank(row[c]))


header_rows = []   # indices, top to bottom
if r >= 0 and n_data_cells(data[r]) >= 1:
    header_rows = [r]
    if r - 1 >= 0 and n_data_cells(data[r - 1]) >= 1:
        header_rows = [r - 1, r]

header_start = header_rows[0] if header_rows else data_start
if len(header_rows) == 2:
    upper, lower = data[header_rows[0]], data[header_rows[1]]
    # the names row is the sparser one (names span several columns)
    if n_data_cells(upper) > n_data_cells(lower):
        upper, lower = lower, upper
    T_raw, B_raw = upper, lower
elif len(header_rows) == 1:
    T_raw, B_raw = data[header_rows[0]], None
else:
    T_raw, B_raw = [""] * W, None
H_rows = [x for x in (T_raw, B_raw) if x is not None]

# ----------------------------------------------------------------------------
# 4) KEEP COLUMNS THAT MATTER (blank columns with no heading are removed)
# ----------------------------------------------------------------------------
kept, kroles = [], []
for c in range(W):
    role = roles[c]
    if role == "blank":
        if any(not blank(row[c]) for row in H_rows):
            role = "data"
        else:
            continue
    kept.append(c)
    kroles.append("info" if is_info_role(role) else "data")
    if role == "serial":
        pass
K = len(kept)
serial_k = [k for k, c in enumerate(kept) if roles[c] == "serial"]


def sel(row):
    return [row[c] for c in kept]


T = sel(T_raw)
B = sel(B_raw) if B_raw is not None else None
stu = [sel(s) for s in students]
fac_rows = [sel(f) for f in faculty_raw]
info_text = {}
for k in range(K):
    if kroles[k] == "info":
        info_text[k] = heal(first_nonblank(T, [k]) or (first_nonblank(B, [k]) if B else ""))

# ----------------------------------------------------------------------------
# 5) SUBJECT GROUPS (name in 1st col, 2nd col, or single-column subjects)
# ----------------------------------------------------------------------------
def make_groups():
    groups, k = [], 0
    while k < K:
        if kroles[k] != "data":
            k += 1
            continue
        a = k
        while k < K and kroles[k] == "data":
            k += 1
        b = k - 1
        names = [c for c in range(a, b + 1) if not blank(T[c])]
        if not names:
            groups.append((a, b, ""))
            continue
        first_label = norm(B[a]) if B else ""
        offset = names[0] - a
        starts = [a]
        for p_prev, p in zip(names, names[1:]):
            cand = [c for c in range(p_prev + 1, p + 1)
                    if first_label and norm(B[c]) == first_label]
            starts.append(max(cand) if cand else max(p_prev + 1, p - offset))
        ends = [s - 1 for s in starts[1:]] + [b]
        for s, e in zip(starts, ends):
            nm = first_nonblank(T, range(s, e + 1))
            groups.append((s, e, nm))
    return groups


groups0 = make_groups()

# drop subjects nobody has marks for
drop = set()
if DROP_EMPTY_SUBJECTS:
    for s, e, nm in groups0:
        if all(blank(row[c]) for row in stu for c in range(s, e + 1)):
            print("Skipping subject with no marks:", (nm or "(no name)").replace("\n", " "))
            drop.update(range(s, e + 1))

final = [k for k in range(K) if k not in drop]
remap = {k: n for n, k in enumerate(final)}
NUM_COLS = len(final)


def fin(row):
    return [row[k] for k in final]


T = fin(T)
B = fin(B) if B else None
stu = [fin(s) for s in stu]
fac_rows = [fin(f) for f in fac_rows]
IS_INFO = [kroles[k] == "info" for k in final]
INFO_TEXT = {remap[k]: v for k, v in info_text.items() if k in remap}
SERIAL = {remap[k] for k in serial_k if k in remap}
GROUPS = [(remap[s], remap[e], nm) for s, e, nm in groups0 if s not in drop]
START_TO_GROUP = {g[0]: g for g in GROUPS}
LEAD = next((c for c in range(NUM_COLS) if not IS_INFO[c]), NUM_COLS)  # leading info columns
INFO_COLS = [c for c in range(NUM_COLS) if IS_INFO[c]]
DATA_COLS = [c for c in range(NUM_COLS) if not IS_INFO[c]]
HR = 2 if B is not None else 1
if NUM_COLS == 0:
    raise SystemExit("No usable columns found.")

# ----------------------------------------------------------------------------
# PAGE + COLUMN WIDTHS (all computed)
# ----------------------------------------------------------------------------
PAGE_WIDTH, PAGE_HEIGHT = landscape(A4)
LEFT_MARGIN = RIGHT_MARGIN = 20
TOP_MARGIN = BOTTOM_MARGIN = 20
FRAME_PAD = 12
SAFETY = 6
usable_width = PAGE_WIDTH - LEFT_MARGIN - RIGHT_MARGIN

TEXT_PAD = 8
MIN_DATA_COL = 28
MAX_INFO_NATURAL = 170


def natural_width(c, size=10):
    w = max([stringWidth(r[c].strip(), "Helvetica", size) for r in stu] + [10])
    return min(w + TEXT_PAD, MAX_INFO_NATURAL)


nat = {c: natural_width(c) for c in INFO_COLS}
for c in INFO_COLS:
    if c in SERIAL:
        head = (INFO_TEXT.get(c) or "Sl.No").replace("\n", "")
        nat[c] = max(nat[c], stringWidth(head, "Helvetica-Bold", 8) + 6)

nat_sum = sum(nat.values()) or 1
avail_info = max(usable_width - len(DATA_COLS) * MIN_DATA_COL, 80)
scale = min(1.0, avail_info / nat_sum)
INFO_WIDTH = {c: nat[c] * scale for c in INFO_COLS}
TEXT_SIZES = {
    c: max(4.0, min(10.0, 10 * (INFO_WIDTH[c] - TEXT_PAD) / max(nat[c] - TEXT_PAD, 1)))
    for c in INFO_COLS
}

per_col_width = (usable_width - sum(INFO_WIDTH.values())) / max(len(DATA_COLS), 1)
col_widths = [INFO_WIDTH[c] if IS_INFO[c] else per_col_width for c in range(NUM_COLS)]

widest_1pt = max(
    [stringWidth(s[c].strip(), "Helvetica", 1) for s in stu for c in DATA_COLS]
    + [stringWidth("100", "Helvetica", 1)]
)
MARK_FONT = max(5.0, min(18.0, (per_col_width - 3) / widest_1pt))

HEADER_ROW_HEIGHTS = [32, 28] if HR == 2 else [44]
HEADER_H = sum(HEADER_ROW_HEIGHTS)
STUDENT_ROW_H = 25

# ----------------------------------------------------------------------------
# AUTO FONT SIZE FOR HEADINGS / FACULTY NAMES
# ----------------------------------------------------------------------------
LINE_FACTOR = 1.15


def fit_font_size(text, font, width, height=None, max_size=10, min_size=3.5,
                  pad_x=4, max_lines=3):
    avail = max(width - pad_x, 1)
    words = text.split()
    size = max_size
    while size >= min_size:
        lines, cur, too_wide = 1, "", False
        for w in words:
            if stringWidth(w, font, size) > avail:
                too_wide = True
                break
            trial = (cur + " " + w).strip()
            if stringWidth(trial, font, size) <= avail:
                cur = trial
            else:
                lines += 1
                cur = w
        if not too_wide and lines <= max_lines:
            if height is None or lines * size * LINE_FACTOR <= height - 2:
                return size
        size -= 0.25
    return min_size


def fit_paragraph(text, width, height=None, font="Helvetica-Bold",
                  max_size=10, max_lines=3):
    if blank(text):
        return ""
    text = text.strip()
    size = fit_font_size(text.replace("\n", " "), font, width, height,
                         max_size=max_size, max_lines=max_lines)
    style = ParagraphStyle("auto", fontName=font, fontSize=size,
                           leading=size * LINE_FACTOR, alignment=TA_CENTER)
    return Paragraph(escape(text).replace("\n", "<br/>"), style)


def span_width(start, end):
    return sum(col_widths[start:end + 1])


def make_header_rows():
    rows = [[""] * NUM_COLS for _ in range(HR)]
    for c in INFO_COLS:
        rows[0][c] = fit_paragraph(INFO_TEXT.get(c, ""), col_widths[c], HEADER_H, max_size=10)
    for s, e, nm in GROUPS:
        rows[0][s] = fit_paragraph(nm, span_width(s, e), HEADER_ROW_HEIGHTS[0], max_size=10)
    if HR == 2:
        for c in DATA_COLS:
            rows[1][c] = fit_paragraph(B[c], col_widths[c], HEADER_ROW_HEIGHTS[1], max_size=8)
    return rows


HEADER_ROWS = make_header_rows()

# ----------------------------------------------------------------------------
# LETTERHEAD (every line above the header rows; positions and sizes computed)
# ----------------------------------------------------------------------------
def build_letterhead():
    rows = []   # (kind, label, rest)
    in_title = True
    for rr in range(header_start):
        row = data[rr]
        vals = [(c, v.strip()) for c, v in enumerate(row) if v.strip()]
        if not vals:
            rows.append(("gap", "", ""))
            if len(rows) > 1:
                in_title = False
        elif in_title and len(vals) == 1 and vals[0][0] == 0:
            rows.append(("center", vals[0][1], ""))
        else:
            in_title = False
            label = row[0].strip()
            rest = " ".join(v for c, v in vals if c > 0)
            rows.append(("left", label, rest))
    while rows and rows[-1][0] == "gap":
        rows.pop()
    while rows and rows[0][0] == "gap":
        rows.pop(0)

    tw = lambda s, z: stringWidth(s, "Helvetica-Bold", z)
    label_ws = [tw(l, 14) for k, l, rest in rows if k == "left" and rest and l]
    x_val = 30 + (max(label_ws) + 14 if label_ws else 0)

    items, y = [], PAGE_HEIGHT - 25
    seen_center = seen_left = False
    prev, last_size = None, 12
    for kind, label, rest in rows:
        if kind == "gap":
            y -= 8
            prev = kind
            continue
        if kind == "center":
            size = 12 if seen_center else 14
            seen_center = True
        else:
            size = 12 if seen_left else 14
            seen_left = True
            if prev == "center":
                y -= 8
        while size > 6 and (
            (kind == "center" and tw(label, size) > PAGE_WIDTH - 60) or
            (kind == "left" and (tw(label, size) > PAGE_WIDTH - 60 or
                                 (rest and x_val + tw(rest, size) > PAGE_WIDTH - 30)))
        ):
            size -= 0.5
        if kind == "center":
            items.append((label, (PAGE_WIDTH - tw(label, size)) / 2, y, size))
        else:
            if label:
                items.append((label, 30, y, size))
            if rest:
                items.append((rest, x_val if label else 30, y, size))
        last_size = size
        y -= size * 1.45
        prev = kind

    y_last = y + last_size * 1.45
    top_of_frame = PAGE_HEIGHT - TOP_MARGIN - FRAME_PAD / 2
    spacer = max(0, top_of_frame - (y_last - last_size * 0.25) + 6) if items else 0
    return items, spacer


LETTER_ITEMS, LETTERHEAD_SPACER = build_letterhead()


def draw_header(canvas, doc):
    canvas.saveState()
    for text, x, y, size in LETTER_ITEMS:
        canvas.setFont("Helvetica-Bold", size)
        canvas.drawString(x, y, text)
    canvas.restoreState()


# ----------------------------------------------------------------------------
# TABLES
# ----------------------------------------------------------------------------
def span_cmds(row_index):
    return [("SPAN", (s, row_index), (e, row_index)) for s, e, nm in GROUPS if e > s]


def faculty_style():
    spans = []
    for row_i in range(len(fac_rows)):
        if LEAD > 1:
            spans.append(("SPAN", (0, row_i), (LEAD - 1, row_i)))
        spans += span_cmds(row_i)
    return TableStyle(spans + [
        ("GRID", (0, 0), (-1, -1), 1, colors.black),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ])


def build_faculty_table():
    block = []
    for row in fac_rows:
        new_row = [""] * NUM_COLS
        if LEAD >= 1:
            new_row[0] = fit_paragraph(first_nonblank(row, range(LEAD)),
                                       span_width(0, LEAD - 1), max_size=8, max_lines=2)
        for c in INFO_COLS:
            if c >= LEAD:
                new_row[c] = fit_paragraph(row[c], col_widths[c], max_size=8, max_lines=2)
        for s, e, nm in GROUPS:
            new_row[s] = fit_paragraph(first_nonblank(row, range(s, e + 1)),
                                       span_width(s, e), max_size=8, max_lines=3)
        block.append(new_row)
    t = Table(block, colWidths=col_widths, rowHeights=None)
    t.setStyle(faculty_style())
    return t


def build_signature_table():
    n = len(sig_texts)
    bounds = [round(k * NUM_COLS / n) for k in range(n + 1)]
    row = [""] * NUM_COLS
    spans = []
    for k, text in enumerate(sig_texts):
        row[bounds[k]] = text
        if bounds[k + 1] - 1 > bounds[k]:
            spans.append(("SPAN", (bounds[k], 0), (bounds[k + 1] - 1, 0)))
    t = Table([row], colWidths=col_widths)
    t.setStyle(TableStyle(spans + [
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    return t


def student_style():
    cmds = span_cmds(0)
    if HR == 2:
        cmds += [("SPAN", (c, 0), (c, 1)) for c in INFO_COLS]
    cmds += [
        ("GRID", (0, 0), (-1, -1), 1, colors.black),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]
    for c in DATA_COLS:
        cmds.append(("FONTSIZE", (c, HR), (c, -1), MARK_FONT))
    for c in INFO_COLS:
        cmds.append(("FONTSIZE", (c, HR), (c, -1), TEXT_SIZES[c]))
    return TableStyle(cmds)


def build_student_table(chunk):
    t = Table(
        HEADER_ROWS + chunk,
        colWidths=col_widths,
        rowHeights=HEADER_ROW_HEIGHTS + [STUDENT_ROW_H] * len(chunk),
        repeatRows=HR,
    )
    t.setStyle(student_style())
    return t


# ----------------------------------------------------------------------------
# PAGINATION (real measured heights)
# ----------------------------------------------------------------------------
usable_full = PAGE_HEIGHT - TOP_MARGIN - BOTTOM_MARGIN - FRAME_PAD - SAFETY
first_page_avail = usable_full - LETTERHEAD_SPACER

FACULTY_H = build_faculty_table().wrap(usable_width, 10000)[1]
SIGNATURE_H = (build_signature_table().wrap(usable_width, 10000)[1] + 15) if sig_texts else 0


def rows_that_fit(avail_height, extra=0):
    return max(1, int((avail_height - HEADER_H - FACULTY_H - extra) // STUDENT_ROW_H))


pages, idx = [], 0
while idx < len(stu):
    cap = rows_that_fit(first_page_avail if not pages else usable_full)
    pages.append(stu[idx: idx + cap])
    idx += cap

if pages and SIGNATURE_H:
    avail = first_page_avail if len(pages) == 1 else usable_full
    cap_sig = rows_that_fit(avail, extra=SIGNATURE_H)
    lastp = pages[-1]
    if len(lastp) > cap_sig:
        pages[-1] = lastp[:cap_sig]
        pages.append(lastp[cap_sig:])

elements = [Spacer(1, LETTERHEAD_SPACER)] if LETTERHEAD_SPACER else []
for n, chunk in enumerate(pages):
    elements.append(build_student_table(chunk))
    elements.append(build_faculty_table())
    if n == len(pages) - 1:
        if sig_texts:
            elements.append(Spacer(1, 15))
            elements.append(build_signature_table())
    else:
        elements.append(PageBreak())

doc = SimpleDocTemplate(
    OUTPUT_FILE,
    pagesize=landscape(A4),
    leftMargin=LEFT_MARGIN, rightMargin=RIGHT_MARGIN,
    topMargin=TOP_MARGIN, bottomMargin=BOTTOM_MARGIN,
)
doc.build(elements, onFirstPage=draw_header)
print("PDF Successfully Generated!")
