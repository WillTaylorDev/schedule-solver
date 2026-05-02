"""Schedule clients to techs based on scheduling_example.xlsx.

Reads the workbook, computes a schedule that maximizes client coverage,
writes results back as two new sheets ('Schedule' and 'Unscheduled'),
and prints a summary to stdout.

Pref model (fully generic):
  - Time slots are the only structurally-special primary code (rows in
    PrimaryPrefs whose Type column == "Time"). They carry day + 30-min block
    index and are matched as <duration> consecutive blocks.
  - EVERY OTHER row in PrimaryPrefs is an opaque boolean attribute. Code
    treats them all the same way: client '+' = tech must have 'X' on it,
    client '-' = tech must NOT have 'X' on it. Add as many as you want.
  - EVERY row in SecondaryPrefs is an opaque soft-pref attribute. Same
    deal: '+1' if tech has it and client '+'d it, '-1' if tech has it and
    client '-'d it. Add as many as you want.

Algorithm:
  1. For every client, enumerate valid (tech, day, start_block) candidates.
     A candidate is valid iff:
       - Duration consecutive 30-min blocks are in BOTH client's '+' and
         tech's 'X' on the same day.
       - Every primary code the client '+'d is in the tech's 'X' set.
       - No primary code the client '-'d is in the tech's 'X' set.
  2. Score each candidate by set intersection against secondary attrs:
     score = |client.sec_plus & tech.sec_attrs| - |client.sec_minus & tech.sec_attrs|.
  3. Order clients most-constrained first (fewest candidates, then longest
     duration, then name). This is the standard MCV heuristic.
  4. Run a quick greedy pass to seed a lower bound on coverage.
  5. Branch-and-bound search: for each client (in MCV order) try every
     candidate in score-priority order, then try SKIP. Prune any branch
     where current_assigned + remaining_clients < best_count. On ties,
     prefer higher total secondary score.
  6. Bail out at ITER_LIMIT explored nodes and return the best found so far.

Primary objective:  maximize number of scheduled clients.
Secondary objective: among solutions with the same coverage, maximize score.

Run:  python3 schedule.py
"""

from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill


DAY_ORDER = {"Mon": 0, "Tue": 1, "Wed": 2, "Thu": 3, "Fri": 4}
START_HOUR = 9
END_HOUR = 17
BLOCK_MIN = 30
BLOCKS_PER_DAY = (END_HOUR - START_HOUR) * 60 // BLOCK_MIN  # 16


# --- data classes -----------------------------------------------------------

@dataclass
class Tech:
    name: str
    avail: set                       # {(day, block_idx)}
    primary_attrs: frozenset         # {primary code} this tech HAS (non-time)
    secondary_attrs: frozenset       # {secondary code} this tech HAS


@dataclass
class Client:
    name: str
    duration: int                    # consecutive 30-min blocks
    avail: set                       # {(day, block_idx)}
    primary_plus: frozenset          # primary codes the client REQUIRES
    primary_minus: frozenset         # primary codes the client EXCLUDES
    secondary_plus: frozenset        # secondary codes the client prefers
    secondary_minus: frozenset       # secondary codes the client wants to avoid


@dataclass
class Assignment:
    client: str
    tech: str
    day: str
    start_block: int
    end_block: int  # exclusive
    score: int


# --- helpers ----------------------------------------------------------------

def parse_clock(s: str) -> int:
    """'9:00a' or '12:30p' -> minutes since midnight."""
    ampm = s[-1]
    h_str, mm_str = s[:-1].split(":")
    h = int(h_str)
    mm = int(mm_str)
    if ampm == "p" and h != 12:
        h += 12
    elif ampm == "a" and h == 12:
        h = 0
    return h * 60 + mm


def block_to_clock(b: int) -> str:
    mins = START_HOUR * 60 + b * BLOCK_MIN
    h, mm = divmod(mins, 60)
    ampm = "a" if h < 12 else "p"
    h12 = h % 12 or 12
    return f"{h12}:{mm:02d}{ampm}"


# --- parsing ----------------------------------------------------------------

def _parse_primary_prefs(ws):
    """Split PrimaryPrefs rows into time slots and opaque attributes.

    Returns (time_codes, attr_codes) where:
      time_codes: {code: (day, block_idx)} for rows where Type == "Time"
      attr_codes: {code} for every other row, treated as an opaque
                  boolean attribute. The Type and Description columns are
                  for the human reader; the matcher does not look at them.
    """
    time_codes = {}
    attr_codes = set()
    for row in list(ws.iter_rows(values_only=True))[1:]:
        code, ptype, desc = row[0], row[1], row[2]
        if code is None:
            continue
        if ptype == "Time":
            day, span = desc.split(" ", 1)
            start_str = span.split("-", 1)[0]
            mins = parse_clock(start_str)
            b = (mins - START_HOUR * 60) // BLOCK_MIN
            time_codes[code] = (day, b)
        else:
            attr_codes.add(code)
    return time_codes, attr_codes


def _parse_secondary_prefs(ws):
    """Return the set of secondary-pref codes. All are opaque to the matcher."""
    return {
        row[0]
        for row in list(ws.iter_rows(values_only=True))[1:]
        if row[0] is not None
    }


def _parse_techs(ws, time_codes, primary_attr_codes, secondary_codes):
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    techs = []
    for row in rows[1:]:
        if row[0] is None:
            continue
        name = row[0]
        avail = set()
        primary_attrs: set[str] = set()
        secondary_attrs: set[str] = set()
        for code, val in zip(header[1:], row[1:]):
            if val != "X":
                continue
            if code in time_codes:
                avail.add(time_codes[code])
            elif code in primary_attr_codes:
                primary_attrs.add(code)
            elif code in secondary_codes:
                secondary_attrs.add(code)
        techs.append(Tech(
            name=name,
            avail=avail,
            primary_attrs=frozenset(primary_attrs),
            secondary_attrs=frozenset(secondary_attrs),
        ))
    return techs


def _parse_clients(ws, time_codes, primary_attr_codes, secondary_codes):
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    clients = []
    for row in rows[1:]:
        if row[0] is None:
            continue
        name = row[0]
        duration = int(row[1])
        avail = set()
        primary_plus: set[str] = set()
        primary_minus: set[str] = set()
        secondary_plus: set[str] = set()
        secondary_minus: set[str] = set()
        for code, val in zip(header[2:], row[2:]):
            if val not in ("+", "-"):
                continue
            if code in time_codes:
                # '-' on a time slot is meaningless: absence already means
                # "not available". We only honour '+' for time.
                if val == "+":
                    avail.add(time_codes[code])
            elif code in primary_attr_codes:
                (primary_plus if val == "+" else primary_minus).add(code)
            elif code in secondary_codes:
                (secondary_plus if val == "+" else secondary_minus).add(code)
        clients.append(Client(
            name=name, duration=duration, avail=avail,
            primary_plus=frozenset(primary_plus),
            primary_minus=frozenset(primary_minus),
            secondary_plus=frozenset(secondary_plus),
            secondary_minus=frozenset(secondary_minus),
        ))
    return clients


def parse_workbook(path: Path):
    wb = openpyxl.load_workbook(path)
    time_codes, primary_attr_codes = _parse_primary_prefs(wb["PrimaryPrefs"])
    secondary_codes = _parse_secondary_prefs(wb["SecondaryPrefs"])
    techs = _parse_techs(
        wb["Techs"], time_codes, primary_attr_codes, secondary_codes
    )
    clients = _parse_clients(
        wb["Clients"], time_codes, primary_attr_codes, secondary_codes
    )
    return clients, techs


# --- matching ---------------------------------------------------------------

def find_candidates(client: Client, techs: list[Tech]):
    """Return [(tech, day, start_block, score), ...] for every valid placement.

    Hard constraints (all generic, no special-cased pref names):
      - client.primary_plus  must be a subset of tech.primary_attrs
      - client.primary_minus must be disjoint from tech.primary_attrs
      - <duration> consecutive blocks present in BOTH avail sets, same day
    Score is set-arithmetic on secondary attrs (+1 each on the +'d ones the
    tech has, -1 each on the -'d ones the tech has).
    """
    candidates = []
    days_in_play = {d for d, _ in client.avail}
    for tech in techs:
        # Generic primary-attr hard checks.
        if not client.primary_plus <= tech.primary_attrs:
            continue
        if client.primary_minus & tech.primary_attrs:
            continue
        # Score is independent of slot — compute once per tech.
        score = (
            len(client.secondary_plus & tech.secondary_attrs)
            - len(client.secondary_minus & tech.secondary_attrs)
        )
        for day in days_in_play:
            for start in range(0, BLOCKS_PER_DAY - client.duration + 1):
                if all(
                    (day, b) in client.avail and (day, b) in tech.avail
                    for b in range(start, start + client.duration)
                ):
                    candidates.append((tech, day, start, score))
    return candidates


# Soft cap on search nodes, so pathological inputs don't hang. With good
# pruning + seeding the example dataset finishes well below this.
ITER_LIMIT = 20_000_000


def _greedy_seed(ordered_clients, client_candidates):
    """Quick greedy pass to seed the search with a feasible lower bound.

    Returns (assignments, count, score). Same shape as branch-and-bound
    output so we can use it directly if search times out.
    """
    tech_busy: dict[str, set[tuple[str, int]]] = defaultdict(set)
    assignments: list[Assignment] = []
    score_total = 0
    for client in ordered_clients:
        for tech_name, day, start, cand_score, blocks in client_candidates[client.name]:
            if blocks & tech_busy[tech_name]:
                continue
            tech_busy[tech_name] |= blocks
            assignments.append(Assignment(
                client=client.name, tech=tech_name, day=day,
                start_block=start, end_block=start + client.duration,
                score=cand_score,
            ))
            score_total += cand_score
            break
    return assignments, len(assignments), score_total


def solve(clients: list[Client], techs: list[Tech]):
    """Return (assignments, unscheduled-with-reason).

    Maximizes number of scheduled clients (primary objective), then total
    secondary score (tiebreak). Guarantees no tech is double-booked.
    """
    # Build per-client candidate lists. Each candidate stores its block
    # footprint as a frozenset for O(1) conflict checks against tech_busy.
    client_candidates: dict[str, list] = {}
    for c in clients:
        items = []
        for t, day, start, score in find_candidates(c, techs):
            blocks = frozenset((day, b) for b in range(start, start + c.duration))
            items.append((t.name, day, start, score, blocks))
        # Try high-score, earliest-day, earliest-start, lexicographic-tech first.
        items.sort(key=lambda x: (-x[3], DAY_ORDER[x[1]], x[2], x[0]))
        client_candidates[c.name] = items

    # Most-constrained-variable order: fewest candidates first, then longer
    # duration first, then name. Empty-candidate clients are batched up at
    # the front, but the search treats them as forced skips.
    ordered_clients = sorted(
        clients,
        key=lambda c: (len(client_candidates[c.name]), -c.duration, c.name),
    )

    # Seed with greedy so the bound prunes aggressively from the start.
    seed_assignments, seed_count, seed_score = _greedy_seed(
        ordered_clients, client_candidates
    )

    best = {
        "count": seed_count,
        "score": seed_score,
        "assignments": list(seed_assignments),
    }

    n = len(ordered_clients)

    # Hard ceiling on coverage: a client with zero candidates can never be
    # placed, so the maximum possible count is bounded above by the number
    # of clients that have at least one candidate. Once best['count'] hits
    # this ceiling, we have proved optimal coverage and only need to keep
    # searching to refine the score (within branches that still match it).
    coverage_ceiling = sum(
        1 for c in ordered_clients if client_candidates[c.name]
    )

    # Suffix max-score: highest possible score the remaining clients could
    # contribute if every one of them landed on its best-scoring candidate.
    # This is a (loose but valid) upper bound used to prune score-only
    # search once coverage is locked in.
    suffix_max_score = [0] * (n + 1)
    for i in range(n - 1, -1, -1):
        cands = client_candidates[ordered_clients[i].name]
        best_here = max((c[3] for c in cands), default=0)
        # max(best_here, 0) because skipping yields 0, never negative.
        suffix_max_score[i] = suffix_max_score[i + 1] + max(best_here, 0)

    cur: list[Assignment] = []
    tech_busy: dict[str, set[tuple[str, int]]] = defaultdict(set)
    iters = [0]
    bailed = [False]

    def backtrack(i: int, cur_score: int):
        if bailed[0]:
            return
        iters[0] += 1
        if iters[0] > ITER_LIMIT:
            bailed[0] = True
            return

        cur_count = len(cur)
        remaining = n - i
        max_count_here = cur_count + remaining

        # Coverage upper bound. If we can't even reach best['count'], stop.
        if max_count_here < best["count"]:
            return

        # If coverage is tied at best, we can only improve via score. Use
        # the suffix score upper bound to prune branches that can't beat it.
        if max_count_here == best["count"]:
            if cur_score + suffix_max_score[i] <= best["score"]:
                return

        if i == n:
            if (
                cur_count > best["count"]
                or (cur_count == best["count"] and cur_score > best["score"])
            ):
                best["count"] = cur_count
                best["score"] = cur_score
                best["assignments"] = list(cur)
            return

        client = ordered_clients[i]
        cands = client_candidates[client.name]

        # Try assigning each candidate in priority order. tech_busy rejects
        # any overlap — this is what enforces "no double-booking".
        assigned_any = False
        for tech_name, day, start, cand_score, blocks in cands:
            if blocks & tech_busy[tech_name]:
                continue
            assigned_any = True
            tech_busy[tech_name] |= blocks
            cur.append(Assignment(
                client=client.name, tech=tech_name, day=day,
                start_block=start, end_block=start + client.duration,
                score=cand_score,
            ))
            backtrack(i + 1, cur_score + cand_score)
            cur.pop()
            tech_busy[tech_name] -= blocks
            if not tech_busy[tech_name]:
                del tech_busy[tech_name]
            if bailed[0]:
                return

        # Skip branch. Two cases require it:
        #   1. assigned_any is False — this client cannot be placed in the
        #      current state, so we must skip and continue.
        #   2. Skipping might free up a tech slot later. Necessary for true
        #      optimality, but only worth exploring while we could still
        #      improve count or score.
        # Skip when we still need it to potentially beat best:
        if not assigned_any:
            backtrack(i + 1, cur_score)
        elif max_count_here - 1 >= best["count"]:
            # Even after skipping (count - 1), we could still tie best. Try.
            backtrack(i + 1, cur_score)
        # else: skipping reduces max-achievable below best, no point.

    backtrack(0, 0)

    assignments = best["assignments"]

    # Hard verification: no tech may be booked into two overlapping slots.
    _verify_no_double_booking(assignments)

    scheduled_names = {a.client for a in assignments}
    unscheduled: list[tuple[Client, str]] = []
    for c in clients:
        if c.name in scheduled_names:
            continue
        n_cands = len(client_candidates[c.name])
        if n_cands == 0:
            reason = (
                "no valid (tech, slot) candidates: primary attrs and/or "
                "availability cannot be satisfied by any tech"
            )
        elif bailed[0]:
            reason = (
                f"{n_cands} candidates exist; search hit the iteration limit "
                f"before fitting this client"
            )
        else:
            reason = f"all {n_cands} candidates conflict in the optimal schedule"
        unscheduled.append((c, reason))

    return assignments, unscheduled


def _verify_no_double_booking(assignments: list[Assignment]) -> None:
    """Raise AssertionError if any tech has two overlapping assignments."""
    seen: dict[tuple[str, str, int], str] = {}
    for a in assignments:
        for b in range(a.start_block, a.end_block):
            key = (a.tech, a.day, b)
            if key in seen:
                raise AssertionError(
                    f"double-booking detected: tech {a.tech} on {a.day} "
                    f"block {b} ({block_to_clock(b)}) is assigned to both "
                    f"{seen[key]} and {a.client}"
                )
            seen[key] = a.client


# --- output -----------------------------------------------------------------

def write_results(path: Path, assignments, unscheduled):
    wb = openpyxl.load_workbook(path)
    for sheet_name in ("Schedule", "Unscheduled"):
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]

    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    score_pos = PatternFill("solid", fgColor="C6EFCE")
    score_neg = PatternFill("solid", fgColor="FFC7CE")

    # Schedule
    ws = wb.create_sheet("Schedule")
    ws.append(["Client", "Tech", "Day", "Start", "End", "Score"])
    for cell in ws[1]:
        cell.font = bold
        cell.fill = header_fill
    for a in sorted(assignments, key=lambda a: (DAY_ORDER[a.day], a.start_block, a.tech)):
        ws.append([
            a.client, a.tech, a.day,
            block_to_clock(a.start_block),
            block_to_clock(a.end_block),
            a.score,
        ])
    for r in range(2, 2 + len(assignments)):
        score_cell = ws.cell(row=r, column=6)
        if isinstance(score_cell.value, int):
            if score_cell.value > 0:
                score_cell.fill = score_pos
            elif score_cell.value < 0:
                score_cell.fill = score_neg
    for col, w in zip("ABCDEF", [12, 10, 6, 8, 8, 8]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    # Unscheduled
    ws = wb.create_sheet("Unscheduled")
    ws.append(["Client", "Duration", "Reason"])
    for cell in ws[1]:
        cell.font = bold
        cell.fill = header_fill
    for client, reason in unscheduled:
        ws.append([client.name, client.duration, reason])
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 70
    ws.freeze_panes = "A2"

    wb.save(path)


def print_summary(clients, techs, assignments, unscheduled):
    print(f"loaded:    {len(clients)} clients, {len(techs)} techs")
    print(f"scheduled: {len(assignments)}")
    print(f"unmatched: {len(unscheduled)}")
    print()
    if assignments:
        print("Schedule:")
        print(f"  {'Day':<4} {'Start':<6} {'End':<6} {'Tech':<6} {'Client':<10} {'Score':>5}")
        for a in sorted(assignments, key=lambda a: (DAY_ORDER[a.day], a.start_block, a.tech)):
            print(
                f"  {a.day:<4} {block_to_clock(a.start_block):<6} "
                f"{block_to_clock(a.end_block):<6} {a.tech:<6} "
                f"{a.client:<10} {a.score:>5}"
            )
    if unscheduled:
        print()
        print("Unscheduled:")
        for client, reason in unscheduled:
            print(f"  {client.name:<10} (dur={client.duration})  {reason}")


# --- entrypoint -------------------------------------------------------------

if __name__ == "__main__":
    path = Path(__file__).with_name("scheduling_example.xlsx")
    clients, techs = parse_workbook(path)
    assignments, unscheduled = solve(clients, techs)
    write_results(path, assignments, unscheduled)
    print_summary(clients, techs, assignments, unscheduled)
    print()
    print(f"wrote Schedule + Unscheduled sheets to {path}")
