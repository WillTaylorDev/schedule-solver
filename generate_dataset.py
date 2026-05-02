"""Generate an example scheduling dataset as a single XLSX workbook.

Sheets:
  README          - format documentation
  PrimaryPrefs    - lookup table for hard-constraint codes (time + attributes)
  SecondaryPrefs  - lookup table for soft-preference codes
  Techs           - one row per tech; cell value 'X' = has / is available
  Clients         - one row per client; cell value '+' = require / available,
                    '-' = exclude / avoid

The PrimaryPrefs and SecondaryPrefs sheets are intentionally heterogeneous —
they contain rows of several different `Type` labels (Gender, Capability,
Certification, Tenure). The matcher in schedule.py treats every non-`Time`
primary row identically as an opaque hard-constraint attribute, and every
secondary row identically as an opaque soft-pref attribute. The `Type`
column is purely for the human reader. Add as many rows as you want of any
type; nothing in the scheduler needs to change.

Run:  python3 generate_dataset.py
Output: scheduling_example.xlsx (in the same directory)
"""

import random
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

random.seed(42)

# --- configuration ----------------------------------------------------------

DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri"]
START_HOUR = 9
END_HOUR = 17
BLOCK_MIN = 30
BLOCKS_PER_DAY = (END_HOUR - START_HOUR) * 60 // BLOCK_MIN  # 16

# Primary attributes (non-time hard constraints).
#
# Two kinds of attribute groups, just to keep the example interesting:
#   - "exclusive": each tech has exactly one value (e.g., Gender)
#   - "boolean":   each tech independently has-or-doesn't (e.g., Drives)
#
# The matcher does not know about either of these — they only describe HOW
# the generator assigns attributes to techs. To the scheduler, every entry
# below is just an opaque code that a tech either has or doesn't.
PRIMARY_GROUPS = [
    {
        "type": "Gender",
        "kind": "exclusive",
        "values": ["Male", "Female"],
    },
    {
        "type": "Capability",
        "kind": "boolean",
        # (label, probability the tech has it)
        "values": [
            ("Drives", 0.70),
            ("SpeaksSpanish", 0.30),
            ("OutdoorOK", 0.50),
        ],
    },
]

# Secondary attributes (soft prefs). Same opacity rule applies.
SECONDARY_GROUPS = [
    {
        "type": "Certification",
        "values": ["First Aid", "CPR", "Sign Language", "Spanish", "Pediatric"],
    },
    {
        "type": "Tenure",
        "values": ["Senior"],
    },
]

# How likely a CLIENT is to express +/- on each non-time primary attr.
# Only used by the generator; the scheduler is agnostic.
CLIENT_PRIMARY_PREFS = {
    # name: (P(require), P(exclude))
    "Male":         (0.20, 0.20),  # 40% have a gender preference
    "Female":       (0.20, 0.20),
    "Drives":       (0.30, 0.05),
    "SpeaksSpanish":(0.15, 0.00),
    "OutdoorOK":    (0.15, 0.05),
}

# How likely a CLIENT is to express +/- on each secondary attr.
CLIENT_SECONDARY_PREFS = {
    "First Aid":     (0.30, 0.05),
    "CPR":           (0.20, 0.10),
    "Sign Language": (0.15, 0.00),
    "Spanish":       (0.20, 0.00),
    "Pediatric":     (0.15, 0.05),
    "Senior":        (0.30, 0.00),
}

TECH_NAMES = ["Foo", "Bar", "Baz", "Qux"]   # 4 techs (was 5 — tighter)

CLIENT_NAMES = [
    "Alice", "Bob", "Charlie", "Dana", "Eve", "Frank", "Greg", "Heidi",
    "Ivan", "Judy", "Karl", "Laura", "Mallory", "Nate", "Olivia", "Peggy",
    "Quinn", "Ruth", "Sybil", "Trent", "Uma", "Victor", "Wendy", "Xander",
    "Yvonne", "Zelda",
]


# --- code helpers -----------------------------------------------------------

def code_seq(i: int) -> str:
    """1 -> A, 26 -> Z, 27 -> AA, 28 -> AB, ..."""
    s = ""
    while i > 0:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def fmt_clock(minutes: int) -> str:
    h, mm = divmod(minutes, 60)
    ampm = "a" if h < 12 else "p"
    h12 = h % 12 or 12
    return f"{h12}:{mm:02d}{ampm}"


def block_label(day: str, b: int) -> str:
    start = START_HOUR * 60 + b * BLOCK_MIN
    return f"{day} {fmt_clock(start)}-{fmt_clock(start + BLOCK_MIN)}"


# --- build the lookup tables ------------------------------------------------

# primary_rows: list of (code, type_label, description, kind, key)
# kind is 'time' or one of the PRIMARY_GROUPS kinds. key is whatever the
# matrix builders need to decide whether a tech/client should mark this col.
primary_rows = []
i = 1
for day in DAYS:
    for b in range(BLOCKS_PER_DAY):
        primary_rows.append((
            code_seq(i), "Time", block_label(day, b),
            "time", ("time", day, b),
        ))
        i += 1
for group in PRIMARY_GROUPS:
    for entry in group["values"]:
        label = entry if isinstance(entry, str) else entry[0]
        primary_rows.append((
            code_seq(i), group["type"], label,
            group["kind"], ("attr", label),
        ))
        i += 1

# secondary_rows: (code, type_label, description, key)
secondary_rows = []
sec_i = 1
for group in SECONDARY_GROUPS:
    for v in group["values"]:
        secondary_rows.append((f"{sec_i:02d}", group["type"], v, v))
        sec_i += 1


# --- generate techs ---------------------------------------------------------
#
# Tighter than before:
#   - 4 techs (was 5)
#   - each tech works 3-5 days (sometimes skips full days)
#   - per worked day, only 50-75% of blocks available, in 1-2 chunks

techs = []
for name in TECH_NAMES:
    avail = set()
    work_days = random.sample(DAYS, random.randint(3, 5))
    for day in work_days:
        # 1-2 contiguous chunks each day
        n_chunks = random.choice([1, 1, 2])
        for _ in range(n_chunks):
            chunk_len = random.randint(4, 10)        # 2-5 hours
            start = random.randint(0, BLOCKS_PER_DAY - chunk_len)
            for b in range(start, start + chunk_len):
                avail.add((day, b))

    # Assign primary attrs.
    primary_attrs: set[str] = set()
    for group in PRIMARY_GROUPS:
        if group["kind"] == "exclusive":
            primary_attrs.add(random.choice(group["values"]))
        else:  # boolean
            for label, prob in group["values"]:
                if random.random() < prob:
                    primary_attrs.add(label)

    # Assign 1-3 random secondary attrs (certs / tenure / etc.).
    flat_sec = [v for g in SECONDARY_GROUPS for v in g["values"]]
    secondary_attrs = set(random.sample(flat_sec, random.randint(1, 3)))

    techs.append({
        "name": name,
        "avail": avail,
        "primary_attrs": primary_attrs,
        "secondary_attrs": secondary_attrs,
    })


# --- generate clients -------------------------------------------------------
#
# Tighter than before:
#   - duration weighted toward 2-3 blocks (1-1.5 hours)
#   - availability windows narrower
#   - each client gets prefs rolled per-attribute from CLIENT_*_PREFS

clients = []
for name in CLIENT_NAMES:
    duration = random.choices([1, 2, 3, 4], weights=[15, 35, 35, 15])[0]
    avail = set()
    n_days = random.randint(1, 3)
    for day in random.sample(DAYS, n_days):
        # window length: just enough to fit duration plus a small buffer
        window = random.randint(duration + 1, duration + 4)
        if window > BLOCKS_PER_DAY:
            window = BLOCKS_PER_DAY
        start = random.randint(0, BLOCKS_PER_DAY - window)
        for b in range(start, start + window):
            avail.add((day, b))

    # Primary attr prefs. Roll +, -, or none per attr. For mutually-exclusive
    # groups (Gender) we still allow one + and one - across siblings; the
    # generator just rolls each independently. The scheduler treats them
    # identically to any other attr, so this is fine.
    primary_pref_marks: dict[str, str] = {}  # label -> '+' or '-'
    rolled_in_exclusive: dict[str, str] = {}  # group type -> sign already applied
    for group in PRIMARY_GROUPS:
        for entry in group["values"]:
            label = entry if isinstance(entry, str) else entry[0]
            p_plus, p_minus = CLIENT_PRIMARY_PREFS.get(label, (0.0, 0.0))
            roll = random.random()
            if group["kind"] == "exclusive":
                # Constrain so a client doesn't say both "+Male" and "+Female".
                # Allow at most one + and at most one - per exclusive group.
                if roll < p_plus and "plus" not in rolled_in_exclusive.get(group["type"], ""):
                    primary_pref_marks[label] = "+"
                    rolled_in_exclusive[group["type"]] = (
                        rolled_in_exclusive.get(group["type"], "") + "plus"
                    )
                elif roll < p_plus + p_minus and "minus" not in rolled_in_exclusive.get(group["type"], ""):
                    primary_pref_marks[label] = "-"
                    rolled_in_exclusive[group["type"]] = (
                        rolled_in_exclusive.get(group["type"], "") + "minus"
                    )
            else:
                if roll < p_plus:
                    primary_pref_marks[label] = "+"
                elif roll < p_plus + p_minus:
                    primary_pref_marks[label] = "-"

    # Secondary prefs. Same independent-roll model.
    secondary_pref_marks: dict[str, str] = {}
    for group in SECONDARY_GROUPS:
        for v in group["values"]:
            p_plus, p_minus = CLIENT_SECONDARY_PREFS.get(v, (0.0, 0.0))
            roll = random.random()
            if roll < p_plus:
                secondary_pref_marks[v] = "+"
            elif roll < p_plus + p_minus:
                secondary_pref_marks[v] = "-"

    clients.append({
        "name": name,
        "duration": duration,
        "avail": avail,
        "primary_pref_marks": primary_pref_marks,
        "secondary_pref_marks": secondary_pref_marks,
    })


# --- build the workbook -----------------------------------------------------

wb = openpyxl.Workbook()

bold = Font(bold=True)
header_fill = PatternFill("solid", fgColor="D9E1F2")
time_fill = PatternFill("solid", fgColor="FFF2CC")
attr_fill = PatternFill("solid", fgColor="E2EFDA")
sec_fill = PatternFill("solid", fgColor="FCE4D6")
plus_fill = PatternFill("solid", fgColor="C6EFCE")
minus_fill = PatternFill("solid", fgColor="FFC7CE")
x_fill = PatternFill("solid", fgColor="BDD7EE")

rotated = Alignment(horizontal="center", vertical="center", text_rotation=90)
center = Alignment(horizontal="center", vertical="center")


# README
ws = wb.active
ws.title = "README"
n_time = sum(1 for r in primary_rows if r[3] == "time")
n_primary_attr = len(primary_rows) - n_time
readme_lines = [
    "Scheduling Example Dataset",
    "",
    "Sheets:",
    "  PrimaryPrefs    Lookup. Code -> meaning. HARD constraints.",
    "  SecondaryPrefs  Lookup. Code -> meaning. SOFT preferences.",
    "  Techs           One row per tech. 'X' = tech has this attribute or",
    "                  is available in this slot.",
    "  Clients         One row per client. '+' = require / available,",
    "                  '-' = exclude / avoid.",
    "",
    f"Time blocks are {BLOCK_MIN} minutes, Mon-Fri "
    f"{fmt_clock(START_HOUR * 60)}-{fmt_clock(END_HOUR * 60)} "
    f"({BLOCKS_PER_DAY} blocks per day, {n_time} total).",
    f"Other primary attributes: {n_primary_attr}.",
    f"Secondary preferences:    {len(secondary_rows)}.",
    "",
    "Generic pref model (the scheduler does NOT special-case any pref name):",
    "  PRIMARY rows with Type='Time' carry day + 30-min block index.",
    "  Every OTHER primary row is an opaque boolean attribute. The scheduler",
    "  treats them all identically:",
    "    - client '+' on attribute X => tech must have 'X' on that column",
    "    - client '-' on attribute X => tech must NOT have 'X' on that column",
    "  Every SECONDARY row is an opaque soft-pref attribute. Scoring:",
    "    +1 per code where client '+' AND tech 'X'",
    "    -1 per code where client '-' AND tech 'X'",
    "  Add new rows to either lookup sheet without touching the scheduler.",
    "",
    "Scheduler objective:",
    "  PRIMARY:   maximize number of clients placed (coverage).",
    "  SECONDARY: among schedules with equal coverage, maximize total score.",
    "  Constraint: no tech may be double-booked.",
    "",
    "Color legend:",
    "  Yellow header = time slot code",
    "  Green  header = primary non-time attribute code",
    "  Orange header = secondary code",
    "  Green cell    = '+'",
    "  Red   cell    = '-'",
    "  Blue  cell    = 'X' (tech)",
]
for line in readme_lines:
    ws.append([line])
ws["A1"].font = Font(bold=True, size=14)
ws.column_dimensions["A"].width = 100


# PrimaryPrefs
ws = wb.create_sheet("PrimaryPrefs")
ws.append(["Code", "Type", "Description"])
for code, ptype, desc, _kind, _key in primary_rows:
    ws.append([code, ptype, desc])
for cell in ws[1]:
    cell.font = bold
    cell.fill = header_fill
ws.column_dimensions["A"].width = 8
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 32
ws.freeze_panes = "A2"


# SecondaryPrefs
ws = wb.create_sheet("SecondaryPrefs")
ws.append(["Code", "Type", "Description"])
for code, ptype, desc, _ in secondary_rows:
    ws.append([code, ptype, desc])
for cell in ws[1]:
    cell.font = bold
    cell.fill = header_fill
ws.column_dimensions["A"].width = 8
ws.column_dimensions["B"].width = 16
ws.column_dimensions["C"].width = 24
ws.freeze_panes = "A2"


def _build_matrix_header(ws, leading_cols):
    """Append the header row covering leading cols + every primary + secondary code."""
    header = list(leading_cols)
    fills = [None] * len(leading_cols)
    for code, _ptype, _desc, kind, _key in primary_rows:
        header.append(code)
        fills.append(time_fill if kind == "time" else attr_fill)
    for code, _ptype, _desc, _key in secondary_rows:
        header.append(code)
        fills.append(sec_fill)
    ws.append(header)
    for col_idx, cell in enumerate(ws[1], 1):
        cell.font = bold
        cell.alignment = (
            center if col_idx <= len(leading_cols) else rotated
        )
        fill = fills[col_idx - 1]
        if fill is not None:
            cell.fill = fill
    return header


# Techs sheet
ws = wb.create_sheet("Techs")
header = _build_matrix_header(ws, ["Name"])
for tech in techs:
    row = [tech["name"]]
    for _code, _ptype, desc, kind, key in primary_rows:
        if kind == "time":
            _, day, b = key
            row.append("X" if (day, b) in tech["avail"] else "")
        else:
            row.append("X" if desc in tech["primary_attrs"] else "")
    for _code, _ptype, desc, _ in secondary_rows:
        row.append("X" if desc in tech["secondary_attrs"] else "")
    ws.append(row)

for r in range(2, 2 + len(techs)):
    for c in range(2, len(header) + 1):
        cell = ws.cell(row=r, column=c)
        cell.alignment = center
        if cell.value == "X":
            cell.fill = x_fill

ws.column_dimensions["A"].width = 12
for c in range(2, len(header) + 1):
    ws.column_dimensions[get_column_letter(c)].width = 4
ws.row_dimensions[1].height = 80
ws.freeze_panes = "B2"


# Clients sheet
ws = wb.create_sheet("Clients")
header = _build_matrix_header(ws, ["Name", "Duration"])
ws["B1"].alignment = center
for cli in clients:
    row = [cli["name"], cli["duration"]]
    for _code, _ptype, desc, kind, key in primary_rows:
        if kind == "time":
            _, day, b = key
            row.append("+" if (day, b) in cli["avail"] else "")
        else:
            row.append(cli["primary_pref_marks"].get(desc, ""))
    for _code, _ptype, desc, _ in secondary_rows:
        row.append(cli["secondary_pref_marks"].get(desc, ""))
    ws.append(row)

for r in range(2, 2 + len(clients)):
    for c in range(3, len(header) + 1):
        cell = ws.cell(row=r, column=c)
        cell.alignment = center
        if cell.value == "+":
            cell.fill = plus_fill
        elif cell.value == "-":
            cell.fill = minus_fill
    ws.cell(row=r, column=2).alignment = center

ws.column_dimensions["A"].width = 12
ws.column_dimensions["B"].width = 10
for c in range(3, len(header) + 1):
    ws.column_dimensions[get_column_letter(c)].width = 4
ws.row_dimensions[1].height = 80
ws.freeze_panes = "C2"


out = Path(__file__).with_name("scheduling_example.xlsx")
wb.save(out)
print(f"wrote {out}")
print(f"  techs:    {len(techs)}")
print(f"  clients:  {len(clients)}")
print(
    f"  primary:  {len(primary_rows)} "
    f"({n_time} time + {n_primary_attr} attribute)"
)
print(f"  secondary: {len(secondary_rows)}")
