"""Generate org chart PDFs from HR Excel exports.

Every *.xlsx file in the data folder becomes one PDF in the output folder. A file
with the Mayor's position (Position ID 12007, Job Code MA01, Job Title Mayor) is
one chart that starts at the Mayor: everyone who reports to the Mayor, everyone
who reports to them, and so on. A file without it gets a chart per "Division Name"
(and --pdf per-division always makes one PDF per division).

Rules
-----
* Boxes are linked through "Reports To Position ID" -> the box holding that
  "Position ID".
* One box per Job Code and Reports To Position ID: rows with the same Job Code
  reporting to the same position share a box.
* A position with someone reporting to it gets a box of its own, even when
  others under the same position have the same Job Code.
* Each box shows: Job Title, (Job Code) count, then one line per seat:
  "Legal First Name Legal Last Name", or VACANT when both names are empty.
* Temporary positions (Position_Employment Type contains "Temporary") get their
  own dashed box, like the dotted boxes in the sample chart.
* Boxes that have direct reports are drawn with a double border.
* An "Interim"/"Acting" position is drawn right beside its real position (titles
  matched ignoring "Interim", "of" and text in brackets); each keeps its own reports below it.
* Approved Core Complement (shown only with --show-complement) = number of distinct
  Position IDs whose Position_Employment Type is "Regular ..." (override with --complement).
* Page titles: "<Division Name> - <Department Name>" without their prefix, e.g.
  "Revenue Division - Financial Services Department"; on the Mayor's chart each
  page uses the Division and Department most of its seats are in.
* Name codes (see legend): l = on leave (Employment Status "Unpaid Leave" or "Paid Leave"),
  PT = part-time (employment type "Part Time" or FTE < 1), tt/ttf = temporary
  transfer (same Person ID External in a regular and a temporary position).
  An optional "Org Chart Code" column adds codes by hand, e.g. "l" or "ttf0502".

Usage
-----
    python orgchart.py                       # all Excel files in ./data -> ./output
    python orgchart.py data/TIS.xlsx          # a single file
    python orgchart.py --page auto            # one big page sized to the whole chart
    python orgchart.py --page tabloid         # default: 11x17 landscape, big charts split into pages
    python orgchart.py --page letter --no-split   # force each division onto one page
    python orgchart.py --pdf per-division     # a PDF per division instead of one PDF per file
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from collections import Counter
from dataclasses import dataclass, field, replace
from pathlib import Path

import openpyxl
from reportlab.lib.colors import black, HexColor
from reportlab.lib.pagesizes import landscape, letter, legal, TABLOID
from reportlab.lib.units import inch
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

# ---------------------------------------------------------------- column names
COL_POS_ID = "Position ID"
COL_TITLE = "Position Title"
COL_JOB_TITLE = "Job Title"       # box title (Position Title is used when Job Title is blank or missing)
COL_FIRST = "Legal First Name"
COL_LAST = "Legal Last Name"
COL_JOB = "Job Code"
COL_DEPT = "Department Name"
COL_DIV = "Division Name"
COL_MANAGER = "Manager Name"
COL_REPORTS_TO = "Reports To Position ID"
COL_PERSON = "Person ID External"
COL_EMP_TYPE = "Position_Employment Type"
COL_STATUS = "Employment Status"
COL_FTE = "FTE"
COL_CODE = "Org Chart Code"   # optional column: codes typed in by hand, e.g. "l" or "tt1498"

LEAVE_STATUSES = {"unpaid leave", "paid leave"}   # Employment Status values shown as "(l)"

REQUIRED = [COL_POS_ID, COL_FIRST, COL_LAST, COL_JOB, COL_REPORTS_TO]
NO_POSITION = "no position: "        # id prefix for a person row without a Position ID

# The chart always starts here; found by Position ID, else Job Code, else Job Title.
ROOT_POS_ID, ROOT_JOB, ROOT_TITLE = "12007", "MA01", "Mayor"
REQUIRED_ONE_OF = [(COL_JOB_TITLE, COL_TITLE)]

# ---------------------------------------------------------------- layout (points)
BOX_W = 160          # box width
PAD = 5              # inner padding
FONT = "Helvetica"
FONT_BOLD = "Helvetica-Bold"
FONT_SIZE = 8
LINE_H = 10          # text line height
H_GAP = 18           # gap between sibling subtrees
V_GAP = 34           # gap between a parent box and its row of children
STACK_INDENT = 22    # indent of stacked (leaf) boxes from their connector line
STACK_GAP = 12       # vertical gap between stacked boxes
MARGIN = 36
HEADER_H = 60
FOOTER_H = 110


# ================================================================= data model
@dataclass
class Seat:
    pos_id: str
    reports_to: str
    title: str
    job: str
    name: str | None      # None = vacant
    last: str
    temporary: bool
    manager_name: str
    person_id: str = ""
    emp_type: str = ""
    codes: list[str] = field(default_factory=list)   # legend codes: l, tt####, ttf####, PT
    division: str = ""    # as in the file, e.g. "COR-Technology Innovation and Services Division"
    department: str = ""  # as in the file, e.g. "COR-Corporate Services Department"

    @property
    def label(self) -> str:
        return f"{self.name}({', '.join(self.codes)})" if self.codes else self.name


@dataclass
class Box:
    title: str
    job: str
    seats: list[Seat]
    temporary: bool = False
    external: bool = False          # placeholder for a manager not in the file
    children: list["Box"] = field(default_factory=list)
    has_reports: bool = False       # reports are drawn on another page
    see_page: str = ""              # e.g. "See page 4" when reports are on another page

    def header(self) -> list[str]:
        if self.external:
            return [self.title, f"(Position {self.job})"]
        if not self.job:   # several job codes share this Job Title
            return [self.title, str(len(self.seats))]
        return [self.title, f"({self.job}) {len(self.seats)}"]

    def names(self) -> list[str]:
        filled = sorted((s for s in self.seats if s.name), key=lambda s: (s.last.lower(), s.name.lower()))
        return [s.label for s in filled] + ["VACANT" for s in self.seats if not s.name]


def _norm_id(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _norm_job(v) -> str:
    s = _norm_id(v)
    return s.zfill(4) if s.isdigit() else s


def _clean(v) -> str:
    return "" if v is None else str(v).strip()


def _strip_prefix(s: str) -> str:
    """'COR-Technology Innovation...' -> 'Technology Innovation...'"""
    return re.sub(r"^[A-Z]{2,5}-\s*", "", s).strip()


def _row_codes(person, status, fte, emp_type, manual) -> list[str]:
    """Legend codes that can be read from a single row."""
    codes: list[str] = []
    manual = _clean(manual)
    if manual:
        codes += [c.strip() for c in re.split(r"[,;]", manual.strip("() ")) if c.strip()]
    if not person:
        return codes
    status = _clean(status).lower()
    if status in LEAVE_STATUSES:
        codes.append("l")
    emp_type = _clean(emp_type).lower().replace("-", " ")
    try:
        part_fte = 0 < float(fte) < 1
    except (TypeError, ValueError):
        part_fte = False
    if "part time" in emp_type or part_fte:
        codes.append("PT")
    return codes


def _add_transfer_codes(seats: list[Seat]) -> None:
    """A person in more than one position is on a temporary transfer.

    In the regular (home) position they get "tt<job code of the temporary one>";
    in the temporary position they get "ttf<job code of the home one>".
    """
    by_person: dict[str, list[Seat]] = {}
    for s in seats:
        if s.person_id:
            by_person.setdefault(s.person_id, []).append(s)
    for rows in by_person.values():
        if len({r.pos_id for r in rows}) < 2:
            continue
        temps = [r for r in rows if r.temporary]
        homes = [r for r in rows if not r.temporary]
        if not temps or not homes:
            continue
        for h in homes:
            for t in temps:
                code = f"tt{t.job}"
                if not any(c.lower() == code.lower() for c in h.codes):
                    h.codes.append(code)
        for t in temps:
            for h in homes:
                code = f"ttf{h.job}"
                if not any(c.lower() == code.lower() for c in t.codes):
                    t.codes.append(code)


def read_excel(path: Path) -> list[Seat]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return _read_rows(path, wb.worksheets[0])
    finally:
        wb.close()   # read-only workbooks keep the file open (and locked on Windows) until closed


def _read_rows(path: Path, ws) -> list[Seat]:
    # Exporters sometimes write a wrong <dimension> tag; in read-only mode openpyxl
    # would then silently stop reading early. Ignore it and read every row.
    ws.reset_dimensions()
    rows = ws.iter_rows(values_only=True)
    first = next(rows, None)
    if first is None:
        raise ValueError(f"{path.name}: the first worksheet is empty")
    header = [_clean(h) for h in first]
    missing = [c for c in REQUIRED if c not in header]
    missing += [" or ".join(alts) for alts in REQUIRED_ONE_OF if not any(a in header for a in alts)]
    if missing:
        raise ValueError(f"{path.name}: missing columns {missing}")
    idx = {h: i for i, h in enumerate(header)}

    def get(row, col):
        i = idx.get(col)
        return row[i] if i is not None and i < len(row) else None

    seats = []
    for row in rows:
        pos_id = _norm_id(get(row, COL_POS_ID))
        person = _norm_id(get(row, COL_PERSON))
        first, last = _clean(get(row, COL_FIRST)), _clean(get(row, COL_LAST))
        name = f"{first} {last}".strip() or None   # no first and no last name = VACANT
        if not pos_id:
            if not name:
                continue
            pos_id = f"{NO_POSITION}{person or name}"   # a person with no position, e.g. a co-op student
        seats.append(Seat(
            pos_id=pos_id,
            reports_to=_norm_id(get(row, COL_REPORTS_TO)),
            title=_clean(get(row, COL_JOB_TITLE)) or _clean(get(row, COL_TITLE)),
            job=_norm_job(get(row, COL_JOB)),
            name=name,
            last=last,
            temporary="temporary" in _clean(get(row, COL_EMP_TYPE)).lower(),
            manager_name=_clean(get(row, COL_MANAGER)),
            person_id=person,
            emp_type=_clean(get(row, COL_EMP_TYPE)),
            codes=_row_codes(name, get(row, COL_STATUS), get(row, COL_FTE),
                             get(row, COL_EMP_TYPE), get(row, COL_CODE)),
            division=_clean(get(row, COL_DIV)),
            department=_clean(get(row, COL_DEPT)),
        ))
    _add_transfer_codes(seats)   # across the whole file, so transfers between divisions show
    return seats


def find_root(seats: list[Seat]) -> str | None:
    """Position ID of the Mayor: by Position ID, else Job Code, else Job Title."""
    ids = {s.pos_id for s in seats}
    if ROOT_POS_ID in ids:
        return ROOT_POS_ID
    for test in (lambda s: s.job.upper() == ROOT_JOB, lambda s: s.title.lower() == ROOT_TITLE.lower()):
        hit = next((s.pos_id for s in seats if test(s)), None)
        if hit:
            return hit
    return None


@dataclass
class Chart:
    """One org chart: the positions of one division."""
    key: str             # Division Name as in the file (Department Name if the division is blank)
    title: str           # "Technology Innovation and Services Division - Corporate Services Department"
    seats: list[Seat]
    root: str | None = None   # Position ID drawn first, at the top (the Mayor)


def div_dept_title(division: str, department: str) -> str:
    """'FIN-Revenue Division', 'FIN-Financial Services Department'
    -> 'Revenue Division - Financial Services Department'."""
    parts = [_strip_prefix(x) for x in (division, department) if x]
    return " - ".join(dict.fromkeys(parts))   # "Data Migration - Data Migration" -> once


def whole_chart(seats: list[Seat], fallback: str) -> Chart | None:
    """One chart for the whole file, starting at the Mayor; None if there is no Mayor."""
    root = find_root(seats)
    if root is None:
        return None
    return Chart(fallback, "Organization Chart", seats, root)


def split_by_division(seats: list[Seat], fallback: str) -> list[Chart]:
    """One chart per Division Name. Rows with no division are grouped by their
    Department Name instead. Sorted by the full Division Name, e.g. "CAO-..." before "COR-..."."""
    groups: dict[tuple[str, str], list[Seat]] = {}
    for s in seats:
        groups.setdefault((s.department, s.division), []).append(s)
    by_div: dict[str, list[Seat]] = {}
    for (dept, div), ss in groups.items():
        key = div or dept or fallback
        by_div.setdefault(key, []).extend(ss)
    charts = []
    for key, ss in by_div.items():
        div = Counter(s.division for s in ss).most_common(1)[0][0]
        dept = Counter(s.department for s in ss if s.department).most_common(1)
        parts = [_strip_prefix(x) for x in (div, dept[0][0] if dept else "") if x]
        charts.append(Chart(key, div_dept_title(div, dept[0][0] if dept else "") or fallback, ss))
    charts.sort(key=lambda ch: ch.key.lower())
    return charts


# ================================================================= tree build
def _group(seats: list[Seat], with_reports: set[str] = frozenset()) -> list[Box]:
    """Group seats into boxes by (Job Code, Reports To Position ID, temporary),
    keeping first-seen order: the same Job Code under different positions is split.
    with_reports: positions someone reports to; each of those gets a box of its
    own, even when others have the same Job Code."""
    groups: dict[tuple, list[Seat]] = {}
    for s in seats:
        own = s.pos_id if s.pos_id in with_reports else None
        key = s.job.lower() or s.title.lower()
        groups.setdefault((key, s.reports_to, s.temporary, own), []).append(s)
    boxes = []
    for (_, _, temp, _), ss in groups.items():
        title = Counter(s.title for s in ss).most_common(1)[0][0]
        jobs = Counter(s.job for s in ss if s.job)
        job = jobs.most_common(1)[0][0] if len(jobs) == 1 else ""
        boxes.append(Box(title=title, job=job, seats=ss, temporary=temp))
    return boxes


def build_tree(seats: list[Seat], root: str | None = None) -> list[Box]:
    """root: Position ID whose tree comes first (the Mayor); it is a top box even
    if its Reports To Position ID is filled in."""
    pos_ids = {s.pos_id for s in seats}
    managers = {s.reports_to for s in seats} & pos_ids   # positions with someone reporting to them
    by_parent: dict[str, list[Seat]] = {}
    for s in seats:
        by_parent.setdefault(s.reports_to, []).append(s)

    placed: set[int] = set()      # rows already in a box (by id(); one position can
                                  # be shared by people under different managers)
    expanded: set[str] = set()    # positions whose reports are already drawn

    def attach(box: Box):
        placed.update(id(s) for s in box.seats)
        mine = {s.pos_id for s in box.seats} - expanded
        expanded.update(mine)
        kids = [s for pid in sorted(mine) for s in by_parent.get(pid, []) if id(s) not in placed]
        placed.update(id(s) for s in kids)
        box.children = _group(kids, managers)
        for c in box.children:
            attach(c)

    # Roots: seats whose manager position is not in this file.
    # They hang off a placeholder box for that outside manager.
    roots: list[Box] = []
    outside: dict[str, list[Seat]] = {}
    for s in seats:
        if s.pos_id == root:
            outside.setdefault("", []).append(s)
        elif s.reports_to not in pos_ids or s.reports_to == s.pos_id:
            outside.setdefault(s.reports_to, []).append(s)
    if "" in outside:   # top boxes with no manager at all; the root first
        outside = {"": sorted(outside[""], key=lambda s: s.pos_id != root), **outside}
    for ext_id, ss in outside.items():
        kids = _group(ss, managers)
        if ext_id and ext_id != ss[0].pos_id:
            mgr = Counter(s.manager_name for s in ss if s.manager_name).most_common(1)
            ext_seat = Seat(ext_id, "", "", ext_id, mgr[0][0] if mgr else None, "", False, "")
            top = Box(title="Reports To", job=ext_id, seats=[ext_seat], external=True, children=kids)
            expanded.add(ext_id)
            for k in kids:
                attach(k)
            roots.append(top)
        else:
            for k in kids:
                attach(k)
            roots.extend(kids)

    # Anything left over sits in a reporting cycle; show it as extra roots.
    leftover = [s for s in seats if id(s) not in placed]
    while leftover:
        b = _group([leftover[0]], managers)[0]
        b.seats = [s for s in leftover if s.pos_id == leftover[0].pos_id
                   and s.reports_to == leftover[0].reports_to and s.title == leftover[0].title]
        attach(b)
        roots.append(b)
        leftover = [s for s in seats if id(s) not in placed]

    def sort_rec(b: Box):
        # managers (boxes with reports) first, then by job code
        b.children.sort(key=lambda c: (not c.children, c.title.lower(), c.job, c.temporary))
        for c in b.children:
            sort_rec(c)

    for r in roots:
        sort_rec(r)
    return roots


# ================================================================= interim pairing
INTERIM_WORDS = ("interim", "acting")
PAIR_GAP = 8         # gap between an interim box and its real position


def _is_interim(box: Box) -> bool:
    return box.title.lower().split(" ", 1)[0] in INTERIM_WORDS


def _title_key(title: str) -> str:
    """'Interim Manager of Systems Architecture and Development' and
    'Manager, Systems Architecture and Development' -> same key."""
    t = re.sub(r"\(.*?\)", " ", title.lower())
    words = re.sub(r"[^a-z0-9]+", " ", t).split()
    return " ".join(w for w in words if w not in INTERIM_WORDS and w not in {"of", "the"})


def row_clusters(children: list[Box]) -> tuple[list[list[Box]], list[Box]]:
    """Split a box's reports into the horizontal row and the stacked leaf column.

    Row = boxes with their own reports, plus any interim position together with
    its real position. Each row item is a cluster: [interim, real] or [box].
    """
    partner: dict[int, Box] = {}
    reals = [c for c in children if not _is_interim(c)]
    for c in children:
        if _is_interim(c):
            key = _title_key(c.title)
            match = next((r for r in reals if id(r) not in partner and _title_key(r.title) == key), None)
            if match is not None:
                partner[id(c)], partner[id(match)] = match, c
    clusters, leaves, done = [], [], set()
    for c in children:
        if id(c) in done:
            continue
        if id(c) in partner:
            other = partner[id(c)]
            pair = [c, other] if _is_interim(c) else [other, c]   # interim on the left
            clusters.append(pair)
            done.update({id(c), id(other)})
        elif c.children or c.has_reports:
            clusters.append([c])
        else:
            leaves.append(c)
    return clusters, leaves


# ================================================================= layout
def wrap(text: str, font: str, size: float, width: float) -> list[str]:
    words, lines, cur = text.split(), [], ""
    for w in words:
        trial = f"{cur} {w}".strip()
        if stringWidth(trial, font, size) <= width or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines or [""]


MAX_NAME_ROWS = 40          # a box with more names than this lists them in several columns
COL_W = BOX_W - 2 * PAD     # width of one column of names


@dataclass
class Geom:
    w: float
    h: float
    head: list[str]           # title + job code lines
    cols: list[list[str]]     # names, one list per column
    foot: list[str]           # "See page N"


def box_geom(box: Box) -> Geom:
    names = [ln for t in box.names() for ln in wrap(t, FONT, FONT_SIZE, COL_W)]
    ncols = max(1, -(-len(names) // MAX_NAME_ROWS))
    rows = -(-len(names) // ncols) if names else 0
    w = ncols * COL_W + 2 * PAD
    head = [ln for t in box.header() for ln in wrap(t, FONT, FONT_SIZE, w - 2 * PAD)]
    foot = wrap(box.see_page, FONT_BOLD, FONT_SIZE, w - 2 * PAD) if box.see_page else []
    cols = [names[i * rows:(i + 1) * rows] for i in range(ncols)]
    h = (len(head) + rows + len(foot)) * LINE_H + 2 * PAD + 2
    return Geom(w, h, head, cols, foot)


def box_height(box: Box) -> float:
    return box_geom(box).h


def box_width(box: Box) -> float:
    return box_geom(box).w


@dataclass
class Placed:
    width: float
    height: float
    anchor: float                       # x where the connector from above attaches
    anchor_top: float = 0               # y where that connector ends (above a pair)
    boxes: list = field(default_factory=list)   # (x, y, w, h, Box)
    lines: list = field(default_factory=list)   # (x1, y1, x2, y2)

    def shifted(self, dx: float, dy: float):
        return (
            [(x + dx, y + dy, w, h, b) for x, y, w, h, b in self.boxes],
            [(x1 + dx, y1 + dy, x2 + dx, y2 + dy) for x1, y1, x2, y2 in self.lines],
        )


STACK_MAX_H: float | None = None   # when set, a taller leaf stack wraps into more columns


def layout_stack(leaves: list[Box]) -> Placed:
    """Leaf boxes stacked vertically, hanging off a line on their left (top at y=0).
    A stack taller than STACK_MAX_H continues in another column to the right."""
    bus_x = STACK_INDENT / 2
    geoms = [box_geom(b) for b in leaves]
    cols: list[list[int]] = [[]]
    y = STACK_GAP
    for i, g in enumerate(geoms):
        if STACK_MAX_H and cols[-1] and y + g.h > STACK_MAX_H:
            cols.append([])
            y = STACK_GAP
        cols[-1].append(i)
        y += g.h + STACK_GAP

    p = Placed(width=0, height=0, anchor=bus_x)
    x, bus_xs = 0.0, []
    for col in cols:
        y, last_mid, cw = STACK_GAP, 0.0, 0.0
        for i in col:
            g = geoms[i]
            p.boxes.append((x + STACK_INDENT, y, g.w, g.h, leaves[i]))
            last_mid = y + g.h / 2
            p.lines.append((x + bus_x, last_mid, x + STACK_INDENT, last_mid))
            y += g.h + STACK_GAP
            cw = max(cw, g.w)
        p.lines.append((x + bus_x, 0, x + bus_x, last_mid))
        bus_xs.append(x + bus_x)
        p.height = max(p.height, y - STACK_GAP)
        x += STACK_INDENT + cw + H_GAP
    p.width = x - H_GAP
    if len(bus_xs) > 1:
        p.lines.append((bus_xs[0], 0, bus_xs[-1], 0))
    return p


def layout(box: Box) -> Placed:
    return layout_group([box])


def layout_pair(heads: list[Box]) -> Placed:
    """An interim box and its real position side by side, joined by a small cap
    above so one connector reaches both. Each keeps its own reports below it:
    nobody is drawn as reporting to both."""
    subs = [layout_group([b]) for b in heads]
    gap = H_GAP if any(b.children for b in heads) else PAIR_GAP
    p = Placed(0, 0, 0)
    x, anchors = 0.0, []
    for s in subs:
        bx, ln = s.shifted(x, 0)
        p.boxes += bx
        p.lines += ln
        anchors.append(x + s.anchor)
        p.height = max(p.height, s.height)
        x += s.width + gap
    p.width = x - gap
    cap = -V_GAP / 4
    p.lines.append((anchors[0], cap, anchors[-1], cap))
    for a in anchors:
        p.lines.append((a, cap, a, 0))
    p.anchor = (anchors[0] + anchors[-1]) / 2
    p.anchor_top = cap
    return p


def layout_group(heads: list[Box]) -> Placed:
    """Lay out one box with all its reports below, or an interim pair (see
    layout_pair). y grows downward; (0,0) is the top-left of the subtree."""
    if len(heads) > 1:
        return layout_pair(heads)
    hs = [box_height(b) for b in heads]
    ws = [box_width(b) for b in heads]
    h = max(hs)
    xs, x = [], 0.0
    for w in ws:
        xs.append(x)
        x += w + PAIR_GAP
    head_w = x - PAIR_GAP
    centers = [xi + w / 2 for xi, w in zip(xs, ws)]
    children = [c for b in heads for c in b.children]

    def place_heads(p: Placed, x0: float):
        for b, bx, bw, bh in zip(heads, xs, ws, hs):
            p.boxes.append((x0 + bx, 0, bw, bh, b))
        if len(heads) > 1:
            # small cap above the pair so one connector from above reaches both
            cap = -V_GAP / 4
            p.lines.append((x0 + centers[0], cap, x0 + centers[-1], cap))
            for cx in centers:
                p.lines.append((x0 + cx, cap, x0 + cx, 0))
            p.anchor_top = cap

    def drop_lines(p: Placed, x0: float, join_y: float, extra_xs: list[float]):
        """Lines from the bottom of every head box down to a shared horizontal line."""
        xs = [x0 + cx for cx in centers]
        for (x, bh) in zip(xs, hs):
            p.lines.append((x, bh, x, join_y))
        allx = xs + extra_xs
        if max(allx) - min(allx) > 0.01:
            p.lines.append((min(allx), join_y, max(allx), join_y))

    if not children:
        p = Placed(head_w, h, head_w / 2)
        place_heads(p, 0)
        return p

    clusters, leaves = row_clusters(children)

    if not clusters:
        # all reports are leaves: stack them under the box(es), offset right
        stack = layout_stack(leaves)
        drop = V_GAP / 2
        join_y = h + drop - STACK_GAP / 2
        if stack.width > 2 * head_w:
            # the leaves wrap into several columns: centre the box(es) above them
            hx = max(stack.width / 2 - head_w / 2, 0)
            p = Placed(max(stack.width, hx + head_w), h + drop + stack.height, hx + head_w / 2)
            place_heads(p, hx)
            bx, ln = stack.shifted(0, join_y)
            p.boxes += bx
            p.lines += ln
            drop_lines(p, hx, join_y, [stack.anchor])
            return p
        dx = max(head_w / 2 - stack.anchor - STACK_INDENT, 0)
        p = Placed(max(head_w, dx + stack.width), h + drop + stack.height, head_w / 2)
        place_heads(p, 0)
        bx, ln = stack.shifted(dx, join_y)
        p.boxes += bx
        p.lines += ln
        drop_lines(p, 0, join_y, [dx + stack.anchor])
        return p

    # horizontal row of manager subtrees, plus one stacked column of leaves
    subs = [layout_group(cl) for cl in clusters]
    if leaves:
        subs.append(layout_stack(leaves))
    row_top = h + V_GAP
    x = 0
    offsets = []
    for sub in subs:
        offsets.append(x)
        x += sub.width + H_GAP
    row_w = x - H_GAP
    anchors = [o + sub.anchor for o, sub in zip(offsets, subs)]
    # centred over the whole row of reports (a stacked column at the end
    # sticks out to the right of its connector, so not over the connectors)
    parent_x = row_w / 2 - head_w / 2
    shift = -min(parent_x, 0)
    parent_x += shift

    p = Placed(max(row_w + shift, parent_x + head_w), 0, parent_x + head_w / 2)
    place_heads(p, parent_x)
    bus_y = h + V_GAP / 2
    drop_lines(p, parent_x, bus_y, [a + shift for a in anchors])
    height = 0
    for o, sub, a in zip(offsets, subs, anchors):
        bx, ln = sub.shifted(o + shift, row_top)
        p.boxes += bx
        p.lines += ln
        p.lines.append((a + shift, bus_y, a + shift, row_top + sub.anchor_top))
        height = max(height, row_top + sub.height)
    p.height = height
    return p


def centre_on_anchor(p: Placed) -> Placed:
    """Pad the narrower side so the top box sits in the middle of the width."""
    left, right = p.anchor, p.width - p.anchor
    if left < right:
        dx = right - left
        p.boxes, p.lines = p.shifted(dx, 0)
        p.anchor += dx
    p.width += abs(right - left)
    return p


def layout_forest(groups: list[list[Box]]) -> Placed:
    """Several trees side by side. Each group is one box, or an interim pair.
    A single tree is padded so its top box is centred on the page."""
    if len(groups) == 1:
        return centre_on_anchor(layout_group(groups[0]))
    p = Placed(0, 0, 0)
    x = 0
    for g in groups:
        s = layout_group(g)
        bx, ln = s.shifted(x, 0)
        p.boxes += bx
        p.lines += ln
        p.height = max(p.height, s.height)
        x += s.width + H_GAP * 3
    p.width = x - H_GAP * 3
    return p


# ================================================================= render
def draw_box(c: canvas.Canvas, x, y_top, w, h, box: Box, page_h):
    """x, y_top in layout coordinates (y down); converts to PDF coordinates."""
    y = page_h - y_top - h
    c.setStrokeColor(black)
    c.setFillColor(HexColor("#FFFFFF"))
    if box.temporary:
        c.setDash(2, 2)
        c.setStrokeColor(HexColor("#555555"))
        c.rect(x, y, w, h, stroke=1, fill=1)
        c.setDash()
    elif box.external:
        c.setFillColor(HexColor("#F2F2F2"))
        c.rect(x, y, w, h, stroke=1, fill=1)
    else:
        c.rect(x, y, w, h, stroke=1, fill=1)
        if box.children or box.has_reports:
            c.rect(x + 2.5, y + 2.5, w - 5, h - 5, stroke=1, fill=0)
    c.setFillColor(black)
    g = box_geom(box)
    ty = page_h - y_top - PAD - 1 - FONT_SIZE
    c.setFont(FONT, FONT_SIZE)
    for text in g.head:
        c.drawCentredString(x + w / 2, ty, text)
        ty -= LINE_H
    rows = max((len(col) for col in g.cols), default=0)
    for ci, col in enumerate(g.cols):
        cx = x + PAD + ci * COL_W + COL_W / 2
        for ri, text in enumerate(col):
            c.drawCentredString(cx, ty - ri * LINE_H, text)
    ty -= rows * LINE_H
    c.setFont(FONT_BOLD, FONT_SIZE)
    for text in g.foot:
        c.drawCentredString(x + w / 2, ty, text)
        ty -= LINE_H


LEGEND_CODES = [
    ("PT", "part-time"),
]
LEGEND_BOXES = [
    ("double", "Position with direct reports"),
    ("dash", "Temporary position / employee"),
]
LEGEND_W = 210
LEGEND_H = 14 + 12 * len(LEGEND_CODES) + 14 * len(LEGEND_BOXES) + 4


def draw_legend(c: canvas.Canvas, x, y):
    w, h = LEGEND_W, LEGEND_H
    c.setLineWidth(0.6)
    c.roundRect(x, y, w, h, 6)
    c.setFont(FONT_BOLD, 8)
    c.drawString(x + 8, y + h - 11, "LEGEND")
    c.setFont(FONT, 8)
    yy = y + h - 23
    for code, text in LEGEND_CODES:
        c.drawString(x + 8, yy, f"{code} = {text}")
        yy -= 12
    yy -= 3
    for kind, label in LEGEND_BOXES:
        if kind == "dash":
            c.setDash(2, 2)
        c.rect(x + 8, yy - 1, 18, 9)
        c.setDash()
        if kind == "double":
            c.rect(x + 10, yy + 1, 14, 5)
        c.drawString(x + 34, yy + 1, label)
        yy -= 14


PAGES = {"letter": landscape(letter), "legal": landscape(legal), "tabloid": landscape(TABLOID)}


LOGO_H = 58        # logo height in points (top-left corner)
LOGO_RATIO = 1.4  # width / height, read from the image at start-up
MIN_SCALE = 0.8   # charts are split into pages so text is never shrunk below this


@dataclass
class PageSpec:
    groups: list[list[Box]]              # trees on this page (a group = box or interim pair)
    crumbs: list[str] = field(default_factory=list)   # titles of the positions above
    from_ref: int | None = None          # this page continues the branch with this ref
    continued: bool = False              # 2nd+ page of the same manager's reports


def paginate(roots: list[Box], max_w: float, max_h: float, first_page: int = 1) -> list[PageSpec]:
    """Split the chart into pages that each fit max_w x max_h (layout units).

    A branch that fits goes on the page whole. A branch that doesn't is drawn
    as its manager box with "See page N", and the branch gets its own page(s)
    starting from that manager, the same way down the tree. When a manager's
    reports are still too wide, they're spread across several pages, each one
    repeating the manager. Small separate trees share a page.
    first_page: number of the first page, for "See page N" when charts share a PDF.
    """
    def fits(p: Placed) -> bool:
        return p.width <= max_w and p.height <= max_h

    pages: list[PageSpec] = []
    links: dict[int, tuple[list[Box], int]] = {}   # ref -> (collapsed boxes, page they're on)
    counter = 0

    def do_group(heads: list[Box], crumbs: list[str], from_ref: int | None, chain: list[Box] = ()):
        """chain: managers drawn above heads on every page (a single line of command)."""
        nonlocal counter

        def top(hs: list[Box]) -> list[Box]:
            for parent in reversed(chain):
                hs = [replace(parent, children=hs)]
            return hs

        if fits(layout_forest([top(heads)])):
            pages.append(PageSpec([top(heads)], crumbs, from_ref))
            return
        clusters, leaves = row_clusters([c for b in heads for c in b.children])
        chain_h = sum(box_height(b) + V_GAP for b in [*chain, heads[0]])
        if (len(heads) == 1 and len(clusters) == 1 and not leaves and len(chain) < 3
                and chain_h <= max_h / 3):
            # only one branch below: keep this manager on top of that branch's pages
            do_group(clusters[0], crumbs, from_ref, [*chain, heads[0]])
            return
        repl: dict[int, Box] = {}

        def under(ids: set[int]) -> list[Box]:
            return top([replace(h, children=[repl.get(id(c), c) for c in h.children if id(c) in ids])
                        for h in heads])

        def fits_with(ids: set[int]) -> bool:
            return fits(layout_forest([under(ids)]))

        items: list[set[int]] = []
        deferred: list[tuple[list[Box], int]] = []
        for cl in clusters:
            ids = {id(b) for b in cl}
            if not fits_with(ids):
                # too big: show only the manager box(es) here, the branch on its own page(s)
                counter += 1
                copies = []
                for b in cl:
                    cp = replace(b, children=[], has_reports=True, see_page="See page 000")
                    repl[id(b)] = cp
                    copies.append(cp)
                links[counter] = (copies, -1)
                deferred.append((cl, counter))
            items.append(ids)
        chunk: set[int] = set()
        for b in leaves:
            if chunk and not fits_with(chunk | {id(b)}):
                items.append(chunk)
                chunk = set()
            chunk.add(id(b))
        if chunk:
            items.append(chunk)

        groups: list[set[int]] = []
        cur: set[int] = set()
        for ids in items:
            if cur and not fits_with(cur | ids):
                groups.append(cur)
                cur = set()
            cur |= ids
        groups.append(cur)

        first = len(pages)
        for i, g in enumerate(groups):
            pages.append(PageSpec([under(g)], crumbs, from_ref if i == 0 else None, continued=i > 0))
        here = crumbs + [b.title for b in chain] + [" / ".join(h.title for h in heads)]
        for cl, ref in deferred:
            on = first + next(i for i, g in enumerate(groups) if id(cl[0]) in g)
            links[ref] = (links[ref][0], on)
            do_group(cl, here, ref)

    loose: list[list[Box]] = []   # small separate trees, packed together
    for r in roots:
        if fits(layout_forest([[r]])):
            if loose and not fits(layout_forest(loose + [[r]])):
                pages.append(PageSpec(loose))
                loose = []
            loose.append([r])
        else:
            if loose:
                pages.append(PageSpec(loose))
                loose = []
            do_group([r], [], None)
    if loose:
        pages.append(PageSpec(loose))

    # fill in the page numbers now that the order is known
    starts = {p.from_ref: i for i, p in enumerate(pages) if p.from_ref is not None}
    for ref, (copies, _) in links.items():
        for cp in copies:
            cp.see_page = f"See page {starts[ref] + first_page}"
    for p in pages:
        if p.from_ref is not None:
            p.crumbs = p.crumbs + [f"(continued from page {links[p.from_ref][1] + first_page})"]
        elif p.continued:
            p.crumbs = p.crumbs + ["(continued)"]
    return pages


def fit_text(text: str, font: str, size: float, width: float) -> str:
    """Cut text from the left so it fits in width."""
    if stringWidth(text, font, size) <= width:
        return text
    while text and stringWidth("… " + text, font, size) > width:
        text = text[1:]
    return "… " + text.lstrip()


def chart_pages(chart: Chart, page: str, split: bool, first_page: int) -> list[PageSpec]:
    roots = build_tree(chart.seats, chart.root)
    if page == "auto" or not split:
        return [PageSpec([[r] for r in roots])]
    page_w, page_h = PAGES[page]
    max_w = (page_w - 2 * MARGIN) / MIN_SCALE
    max_h = (page_h - 2 * MARGIN - HEADER_H - FOOTER_H) / MIN_SCALE
    return paginate(roots, max_w, max_h, first_page)


def _page_seats(groups) -> list[Seat]:
    out: list[Seat] = []

    def walk(b: Box):
        if not b.external:
            out.extend(b.seats)
        for k in b.children:
            walk(k)

    for g in groups:
        for b in g:
            walk(b)
    return out


def page_title(spec: PageSpec, chart: Chart) -> str:
    """The Mayor's chart spans the whole organization, so each page is titled
    from the Division Name and Department Name most of its seats are in."""
    if chart.root is None:
        return chart.title
    pairs = Counter((s.division, s.department) for s in _page_seats(spec.groups))
    if not pairs:
        return chart.title
    div, dept = pairs.most_common(1)[0][0]
    return div_dept_title(div, dept) or chart.title


def chart_stats(chart: Chart, complement: int | None, show_complement: bool = False) -> tuple[str | None, str]:
    seats = chart.seats
    positions = {s.pos_id for s in seats if not s.pos_id.startswith(NO_POSITION)}
    filled = len({s.person_id or id(s) for s in seats if s.name})
    vacant = sum(1 for s in seats if not s.name)
    if not show_complement:
        complement_text = None
    elif complement is None and any(s.emp_type for s in seats):
        # approved core complement = regular positions (not temporary, not students)
        complement_text = len({s.pos_id for s in seats if "regular" in s.emp_type.lower()})
    else:
        # a typed number, or no Position_Employment Type in the file: count every position
        complement_text = complement if complement is not None else len(positions)
    if complement_text is not None:
        complement_text = f"Approved Core Complement: {complement_text}"
    return (complement_text,
            f"Positions: {len(positions)}   Employees: {filled}   Vacant: {vacant}")


def draw_page(c: canvas.Canvas, spec: PageSpec, chart: Chart, stats: tuple[str | None, str], page: str,
              number: int, total: int, updated: str, source: str, logo: Path | None) -> float:
    """Draw one page; returns the scale used."""
    tree = layout_forest(spec.groups)
    content_w = max(tree.width, 600)
    if page == "auto":
        page_w = content_w + 2 * MARGIN
        page_h = tree.height + 2 * MARGIN + HEADER_H + FOOTER_H
        scale = 1.0
    else:
        page_w, page_h = PAGES[page]
        avail_w = page_w - 2 * MARGIN
        avail_h = page_h - 2 * MARGIN - HEADER_H - FOOTER_H
        scale = min(1.0, avail_w / content_w, avail_h / max(tree.height, 1))
    c.setPageSize((page_w, page_h))

    # header
    if logo:
        lh = LOGO_H
        c.drawImage(str(logo), MARGIN, page_h - MARGIN - lh + 12, height=lh,
                    width=lh * LOGO_RATIO, mask="auto")
    c.setFont(FONT_BOLD, 14)
    c.drawCentredString(page_w / 2, page_h - MARGIN - 6,
                        fit_text(page_title(spec, chart), FONT_BOLD, 14, page_w - 2 * (MARGIN + 130)))
    c.setFont(FONT_BOLD, 10)
    c.drawCentredString(page_w / 2, page_h - MARGIN - 21, f"Updated {updated}")
    pills = [(stats[0], 10), (stats[1], 8)] if stats[0] else [(stats[1], 8)]
    for (text, size), y in zip(pills, (page_h - MARGIN - 32, page_h - MARGIN - 54)):
        c.setFont(FONT_BOLD, size)
        sw = stringWidth(text, FONT_BOLD, size) + 22
        c.roundRect(page_w - MARGIN - sw, y, sw, size + 9, (size + 9) / 2)
        c.drawCentredString(page_w - MARGIN - sw / 2, y + 5, text)
    c.setFont(FONT_BOLD, 10)
    c.drawRightString(page_w - MARGIN, page_h - MARGIN - 6, f"Page {number} of {total}")
    if spec.crumbs:
        crumb = "  ›  ".join(spec.crumbs)
        crumb = fit_text(crumb, FONT, 9, page_w - 2 * (MARGIN + 230))
        c.setFont(FONT, 9)
        c.drawCentredString(page_w / 2, page_h - MARGIN - 35, crumb)

    # chart: layout coords have y pointing down from the top-left corner
    c.saveState()
    c.translate((page_w - tree.width * scale) / 2, page_h - MARGIN - HEADER_H)
    c.scale(scale, scale)
    c.setLineWidth(0.8)
    for x1, y1, x2, y2 in tree.lines:
        c.line(x1, -y1, x2, -y2)
    for x, y, w, h, b in tree.boxes:
        draw_box(c, x, y, w, h, b, 0)
    c.restoreState()

    draw_legend(c, page_w - MARGIN - LEGEND_W, MARGIN)
    c.setFont(FONT, 7)
    c.drawString(MARGIN, MARGIN, f"Source: {source}")
    c.showPage()
    return scale


_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(10)), *(f"LPT{i}" for i in range(10))}


def safe_filename(name: str) -> str:
    """Turn spreadsheet text into a safe Windows file name (no folders, devices or control chars)."""
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f\x7f]+', " ", name)
    name = re.sub(r"\s+", " ", name).strip(" .")[:120].strip(" .")
    if name.split(".")[0].upper() in _RESERVED:
        name = f"_{name}"
    return name or "chart"


def unique_name(name: str, used: set[str]) -> str:
    """name, or name (2), name (3)... so two inputs never overwrite one output (case-insensitive)."""
    cand, n = name, 1
    while cand.lower() in used:
        n += 1
        cand = f"{name} ({n})"
    used.add(cand.lower())
    return cand


PDF_MODES = {"one": "all divisions in one PDF", "per-division": "one PDF per division"}


def render(path: Path, out_dir: Path, page: str, updated: str, split: bool = True,
           logo: Path | None = None, complement: int | None = None, pdf: str = "one",
           log=print, stem: str | None = None, show_complement: bool = False) -> list[Path]:
    """Render one Excel file, one chart per division. Returns the PDFs written.

    pdf="one":          <out_dir>/<file>_orgchart.pdf, a bookmark per division
    pdf="per-division": <out_dir>/<file>_orgchart/<Division Name>.pdf
    stem: output name to use instead of path.stem (see generate)
    """
    global STACK_MAX_H
    stem = stem or path.stem
    seats = read_excel(path)
    if not seats:
        log(f"  skipped {path.name}: no rows")
        return []
    whole = whole_chart(seats, path.stem) if pdf == "one" else None
    charts = [whole] if whole else split_by_division(seats, path.stem)
    if show_complement and complement is not None and len(charts) > 1:
        log(f"  note: {path.name} has {len(charts)} divisions; --complement is ignored, "
            "each division's complement is counted from the data")
        complement = None
    STACK_MAX_H = None
    if page != "auto" and split:
        _, page_h = PAGES[page]
        STACK_MAX_H = (page_h - 2 * MARGIN - HEADER_H - FOOTER_H) / MIN_SCALE * 0.6

    written: list[Path] = []
    if pdf == "per-division":
        folder = out_dir / f"{stem}_orgchart"
        folder.mkdir(parents=True, exist_ok=True)
        used: set[str] = set()
        for ch in charts:
            # two divisions can clean up to the same name ("A/B", "A?B"): never overwrite
            out = folder / f"{unique_name(safe_filename(ch.key), used)}.pdf"
            specs = chart_pages(ch, page, split, 1)
            stats = chart_stats(ch, complement, show_complement)
            c = canvas.Canvas(str(out))
            c.setTitle(f"Org Chart - {ch.title}")
            for i, spec in enumerate(specs, 1):
                draw_page(c, spec, ch, stats, page, i, len(specs), updated, path.name, logo)
            c.save()
            written.append(out)
        log(f"  {path.name} -> {folder}  ({len(seats)} rows, {len(charts)} division PDF(s))")
        return written

    out = out_dir / f"{stem}_orgchart.pdf"
    out.parent.mkdir(parents=True, exist_ok=True)
    plan, next_page = [], 1
    for ch in charts:
        specs = chart_pages(ch, page, split, next_page)
        plan.append((ch, specs, chart_stats(ch, complement, show_complement)))
        next_page += len(specs)
    total = next_page - 1
    c = canvas.Canvas(str(out))
    c.setTitle(f"Org Chart - {stem}")
    number, scales = 1, []
    for k, (ch, specs, stats) in enumerate(plan):
        c.bookmarkPage(f"div{k}")
        c.addOutlineEntry(ch.title, f"div{k}", level=0)
        last_title = None
        for spec in specs:
            title = page_title(spec, ch)
            if ch.root is not None and len(specs) > 1 and title != last_title:
                # the Mayor's chart: a bookmark at the first page of each division
                c.bookmarkPage(f"p{number}")
                c.addOutlineEntry(title, f"p{number}", level=1)
            last_title = title
            scales.append(draw_page(c, spec, ch, stats, page, number, total, updated, path.name, logo))
            number += 1
    if len(plan) > 1 or total > 1:
        c.showOutline()
    c.save()
    log(f"  {path.name} -> {out}  ({len(seats)} rows, {len(charts)} division(s), {total} page(s), "
        f"smallest scale {min(scales):.2f})")
    return [out]


if getattr(sys, "frozen", False):
    # running as a packaged .exe: data/output sit next to the exe,
    # bundled files (the logo) are unpacked to a temp folder
    HERE = Path(sys.executable).resolve().parent
    BUNDLE = Path(getattr(sys, "_MEIPASS", HERE))
else:
    HERE = BUNDLE = Path(__file__).resolve().parent
DEFAULT_DATA = HERE / "data"
DEFAULT_OUT = HERE / "output"
DEFAULT_LOGO = BUNDLE / "assets" / "kitchener_logo.png"
PAGE_CHOICES = ["auto", *PAGES]


def today_text() -> str:
    return dt.date.today().strftime("%B %d, %Y").replace(" 0", " ")


def find_excel_files(folder: Path) -> list[Path]:
    return sorted(p for p in Path(folder).glob("*.xls[xm]") if not p.name.startswith("~$"))


def generate(files: list[Path], out_dir: Path, page: str = "tabloid", split: bool = True,
             logo: Path | None = DEFAULT_LOGO, complement: int | None = None,
             updated: str | None = None, pdf: str = "one", log=print,
             show_complement: bool = False) -> list[Path]:
    """Render each Excel file, one chart per division (see render). Returns the PDFs written."""
    global LOGO_RATIO
    updated = updated or today_text()
    if logo and not Path(logo).is_file():
        log(f"  logo not found: {logo} (continuing without it)")
        logo = None
    if logo:
        from reportlab.lib.utils import ImageReader
        iw, ih = ImageReader(str(logo)).getSize()
        LOGO_RATIO = iw / ih
    if complement is not None and complement < 0:
        raise ValueError("Approved Core Complement cannot be negative")
    written = []
    stems: set[str] = set()
    for f in files:
        f = Path(f)
        # TIS.xlsx and TIS.xlsm (or two folders' TIS.xlsx) would both write TIS_orgchart.pdf
        stem = unique_name(f.stem, stems)
        try:
            written += render(f, Path(out_dir), page, updated, split=split, logo=logo,
                              complement=complement, pdf=pdf, log=log, stem=stem,
                              show_complement=show_complement)
        except PermissionError as e:
            log(f"  ERROR {f.name}: cannot write {e.filename or 'the PDF'} - "
                "is it open in a PDF viewer? Close it and try again.")
        except Exception as e:  # keep going with the other files
            log(f"  ERROR {f.name}: {type(e).__name__}: {e}")
    return written


def _non_negative(text: str) -> int:
    n = int(text)
    if n < 0:
        raise argparse.ArgumentTypeError("must be 0 or more")
    return n


def main(argv=None):
    ap = argparse.ArgumentParser(description="Generate org chart PDFs from HR Excel files.")
    ap.add_argument("files", nargs="*", type=Path, help="Excel files (default: every .xlsx in --data)")
    ap.add_argument("--data", type=Path, default=DEFAULT_DATA, help="folder with Excel files")
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT, help="output folder for PDFs")
    ap.add_argument("--page", choices=PAGE_CHOICES, default="tabloid",
                    help="landscape page size (default tabloid 11x17); auto = one page sized to the whole chart")
    ap.add_argument("--no-split", action="store_true",
                    help="with a fixed --page, keep everything on one page instead of splitting")
    ap.add_argument("--logo", type=Path, default=DEFAULT_LOGO,
                    help='logo image for the top-left corner; use --logo "" for none')
    ap.add_argument("--show-complement", action="store_true",
                    help="show the Approved Core Complement box (default: not shown)")
    ap.add_argument("--complement", type=_non_negative,
                    help="with --show-complement: the number to show, for a file with one chart "
                         "(default: count of Regular positions in each division)")
    ap.add_argument("--pdf", choices=list(PDF_MODES), default="one",
                    help="one = all divisions in one PDF (default); per-division = a PDF per division")
    ap.add_argument("--date", default=today_text(), help='text after "Updated" in the header')
    args = ap.parse_args(argv)

    files = args.files or find_excel_files(args.data)
    if not files:
        sys.exit(f"No Excel files found in {args.data}")
    logo = args.logo if args.logo and str(args.logo) not in ("", ".") else None
    generate(files, args.out, args.page, not args.no_split, logo, args.complement, args.date, args.pdf,
             show_complement=args.show_complement)


if __name__ == "__main__":
    main()
