#!/usr/bin/env python3
"""
generate_schedule.py
--------------------
Reads employee data from 'Employee Setup' tab of the scheduling workbook,
auto-generates a valid 4-week schedule, and writes it to a new Excel file.

Usage:
    python generate_schedule.py [--file path/to/workbook.xlsx] [--start YYYY-MM-DD]

    --file    Path to the source workbook (default: full_schedule_v2.xlsx)
    --start   Start date of the 4-week schedule (default: today)

Output:
    schedule_YYYY-MM-DD_to_YYYY-MM-DD.xlsx  in the same directory as this script

Scheduling model (CP-SAT, one joint solve per day):
    Hard constraints
      - capability: only Role Coverage / Can-Also-Fill roles
      - availability: day off blocks work unless an Overtime signup unlocks it
      - at most 1 FT role + 1 PT role per person per day; the pair's actual
        shift times must not overlap (Shift Times tab)
      - holding 2 roles requires a same-day OT signup whose declared type
        allows the PT add-on (PT or FT/PT)
      - no downgrade: a Full Time employee is never given a PT-only day
        (PT allowed only stacked on top of an FT role); their own off-day
        OT signup declaring PT is the one exception
    Soft objective (strict priority tiers, high to low)
      1. fill every role
      2. every native (non-OFF/PTO) employee gets at least one role
      3. avoid using OT (off-day shifts / stacked second shifts)
      4. avoid pushing anyone past 40 paid hours per week
      5. prefer priority holder > backups (in order) > general pool
"""

import argparse
import re
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── CLI args ───────────────────────────────────────────────────
parser = argparse.ArgumentParser(description="Auto-generate a 4-week shift schedule.")
parser.add_argument("--file",  default="full_schedule_v2.xlsx",
                    help="Path to source workbook (default: full_schedule_v2.xlsx)")
parser.add_argument("--start", default=None,
                    help="Schedule start date YYYY-MM-DD (default: today)")
args = parser.parse_args()

_raw_start = date.fromisoformat(args.start) if args.start else date.today()
# Snap to the next Sunday on or after the given date (week layout: Sun → Sat,
# matching the day columns in the Employee Setup / Overtime tabs)
START_DATE = _raw_start + timedelta(days=(6 - _raw_start.weekday()) % 7)
END_DATE   = START_DATE + timedelta(days=27)
SOURCE     = Path(args.file)

print(f"📅  Schedule period : {START_DATE} → {END_DATE}")
print(f"📂  Source workbook : {SOURCE}")

# ── Constants ──────────────────────────────────────────────────
ROLES = [
    "AM Diet Clerk","AM Food Prep","AM Food Prep 2","AM Transporter","AM Elevator","AM Retherm Aide",
    "B/L Ware Wash #1","B/L Ware Wash #2 Soup","B/L Ware Wash #3","B/L Ware Wash #4","Nourishment/Supplement",
    "TL Starter","TL Cold","Coffee/Soup TL","TL Entrees/Starch","TL Veg/Soup","TL Loader/Docker","TL Checker",
    "Cold Production/Bag Meal","Maternity Clinics & Catering","AM Porter/Potwasher","Store Room",
    "PM Diet Clerk","PM Food Prep","PM Transporter","PM Elevator","Salad & Supplement Prep","PM Retherm Aide","Coffee Production",
    "D Ware Wash #1","D Ware Wash #2","D Ware Wash #3","D Ware Wash #4",
    "FSA-1 AM","FSA-2 AM","FSA-3 AM","FSA-4 AM","FSA-5 AM","FSA-6 AM","FSA-7 AM",
    "FSA-1 PM","FSA-2 PM","FSA-3 PM","FSA-4 PM","FSA-5 PM","FSA-6 PM","FSA-7 PM",
]
ROLE_SET   = set(ROLES)
PT_ROLES   = {  # roles that are part-time by nature
    "Store Room","PM Transporter","PM Elevator","Salad & Supplement Prep",
    "PM Retherm Aide","Coffee Production",
    "D Ware Wash #1","D Ware Wash #2","D Ware Wash #3","D Ware Wash #4",
    "FSA-1 PM","FSA-2 PM","FSA-3 PM","FSA-4 PM","FSA-5 PM","FSA-6 PM","FSA-7 PM",
}
WEEKEND_CLOSED_ROLES = {"Maternity Clinics & Catering", "Store Room"}

DAYS       = 28   # 4 weeks x 7 days
DAY_NAMES  = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"]
WEEKEND_IDX = {DAY_NAMES.index("Sat"), DAY_NAMES.index("Sun")}
def is_weekend(day_idx):
    return day_idx % 7 in WEEKEND_IDX
WEEKS      = 4

# ── Role group info for colours ────────────────────────────────
ROLE_GROUPS = [
    (0,  5,  "AM Shifts",               "EFF6FF", "2563EB"),
    (6,  10, "B/L Ware Wash & Nourish", "F0F9FF", "0284C7"),
    (11, 17, "Tray Line (TL)",           "CCFBF1", "0D9488"),
    (18, 21, "Cold / Special",           "F0FDF4", "059669"),
    (22, 28, "PM Shifts",                "FEF3C7", "D97706"),
    (29, 32, "Dinner Ware Wash",         "EDE9FE", "7C3AED"),
    (33, 46, "FSA",                      "FCE7F3", "DB2777"),
]
def role_accent(ri):
    for s,e,_,bg,acc in ROLE_GROUPS:
        if s<=ri<=e: return bg, acc
    return "FFFFFF","111827"

# ── Styling helpers ────────────────────────────────────────────
C_NAVY="1E3A5F"; C_DARK="1F2937"; C_BLUE="2563EB"; C_TEAL="0D9488"
C_PURPLE="7C3AED"; C_LPURP="EDE9FE"; C_AMBER="D97706"; C_LAMBER="FEF3C7"
C_GREEN="059669"; C_LGREEN="D1FAE5"; C_RED="DC2626"; C_LRED="FEE2E2"
C_ORANGE="EA580C"; C_GRAY1="F9FAFB"; C_GRAY2="F3F4F6"; C_GRAY3="E5E7EB"
C_GRAY4="9CA3AF"; C_WHITE="FFFFFF"; C_BLACK="111827"
C_DRED="EF4444"     # unassigned / no-shift — darker red, a real problem to fix
C_OT_BG="FECACA"    # overtime — lighter red, visible but calmer than unassigned
C_OT_FG="B91C1C"
WEEK_COLORS = [C_BLUE, C_TEAL, C_PURPLE, C_ORANGE]

def fl(c):   return PatternFill("solid", fgColor=c)
def fn(bold=False, color=C_BLACK, size=9, italic=False):
    return Font(name="Arial", bold=bold, color=color, size=size, italic=italic)
def al(h="center", wrap=True):
    return Alignment(horizontal=h, vertical="center", wrap_text=wrap)
def sd(c=C_GRAY3, s="thin"): return Side(border_style=s, color=c)
def br(c=C_GRAY3):
    s=sd(c); return Border(left=s,right=s,top=s,bottom=s)

# ═══════════════════════════════════════════════════════════════
# STEP 1 — READ EMPLOYEE SETUP
# ═══════════════════════════════════════════════════════════════
print("\n🔍  Reading Employee Setup…")
wb_src = load_workbook(SOURCE, data_only=True)

if "Employee Setup" not in wb_src.sheetnames:
    sys.exit("❌  'Employee Setup' tab not found in source workbook.")

es = wb_src["Employee Setup"]

# Col A=name, B=type, C=can also fill, D=notes, E onwards=28 days
DATA_START_ROW = 5
DAY_COL_START  = 5   # column E

employees = []  # list of dicts

for row_idx in range(DATA_START_ROW, es.max_row + 1):
    name = es.cell(row=row_idx, column=1).value
    if not name or str(name).strip() == "":
        continue
    name = str(name).strip()
    if any(c in name for c in ["📋", "▸", "━"]) or len(name) > 60:
        continue

    emp_type     = str(es.cell(row=row_idx, column=2).value or "Full Time").strip()
    can_fill_raw = str(es.cell(row=row_idx, column=3).value or "").strip()
    notes        = str(es.cell(row=row_idx, column=4).value or "").strip()

    # Parse can-also-fill
    can_fill = []
    if can_fill_raw:
        for r in can_fill_raw.split(","):
            r = r.strip()
            if r in ROLE_SET:
                can_fill.append(r)
            else:
                print(f"  ⚠  [{name}] unrecognised role in 'Can Also Fill': '{r}' — skipping")

    is_ft = "Full" in emp_type

    # Days off: read 28 day cells, store as set of day indices (0-27).
    # OFF and PTO are functionally identical (both block assignment) — the
    # type is kept in days_off_type purely as a label for the output.
    days_off      = set()
    days_off_type = {}
    for d in range(DAYS):
        val = es.cell(row=row_idx, column=DAY_COL_START + d).value
        val = str(val).strip().upper() if val else ""
        if val in ("OFF", "PTO"):
            days_off.add(d)
            days_off_type[d] = val

    employees.append({
        "name":          name,
        "type":          emp_type,
        "is_ft":         is_ft,
        "priority":      None,    # derived from Role Coverage after loading
        "capable":       set(can_fill),
        "days_off":      days_off,
        "days_off_type": days_off_type,
        "notes":         notes,
    })

if not employees:
    sys.exit("❌  No employee data found. Please fill in the Employee Setup tab first.")

print(f"   ✓  Loaded {len(employees)} employees")

# ── Also read shift times ──────────────────────────────────────
shift_times = {}   # role -> (shift_type, start, end)
if "Shift Times" in wb_src.sheetnames:
    st_ws = wb_src["Shift Times"]
    for row in st_ws.iter_rows(min_row=4, max_row=120, values_only=True):
        if row[0] and row[2] and row[0] in ROLE_SET:
            shift_times[row[0]] = (str(row[1] or ""), str(row[2] or ""), str(row[3] or ""))

# Build role_shift_type from Shift Times tab; fall back to PT_ROLES for any missing
role_shift_type = {}  # role -> "FT" or "PT"
for role in ROLES:
    if role in shift_times:
        role_shift_type[role] = "PT" if "Part" in shift_times[role][0] else "FT"
    else:
        role_shift_type[role] = "PT" if role in PT_ROLES else "FT"

FT_ROLES_L = [r for r in ROLES if role_shift_type[r] == "FT"]
PT_ROLES_L = [r for r in ROLES if role_shift_type[r] == "PT"]

# ── Parse shift times into minutes + FT/PT compatibility table ──
def parse_time_str(s):
    """'5:00 AM' / '12:30 PM' -> minutes since midnight, or None."""
    m = re.match(r"^\s*(\d{1,2}):(\d{2})\s*(AM|PM)\s*$", str(s).upper().replace(".", ""))
    if not m:
        return None
    h, mi, ap = int(m.group(1)), int(m.group(2)), m.group(3)
    if ap == "PM" and h != 12: h += 12
    if ap == "AM" and h == 12: h = 0
    return h * 60 + mi

DEFAULT_INTERVAL = {"FT": (6*60, 14*60+30), "PT": (16*60+30, 20*60+30)}
role_interval = {}   # role -> (start_min, end_min)
for role in ROLES:
    start = end = None
    if role in shift_times:
        start = parse_time_str(shift_times[role][1])
        end   = parse_time_str(shift_times[role][2])
    if start is None or end is None:
        start, end = DEFAULT_INTERVAL[role_shift_type[role]]
        print(f"  ⚠  [{role}] missing/unparseable shift times — assuming "
              f"{start//60:02d}:{start%60:02d}–{end//60:02d}:{end%60:02d}")
    role_interval[role] = (start, end)

# ft_pt_compatible[(ft_role, pt_role)] = True when the two shifts don't overlap,
# i.e. one person can work both on the same day
ft_pt_compatible = {}
for rf in FT_ROLES_L:
    fs, fe = role_interval[rf]
    for rp in PT_ROLES_L:
        ps, pe = role_interval[rp]
        ft_pt_compatible[(rf, rp)] = not (fs < pe and ps < fe)

n_compat = sum(1 for v in ft_pt_compatible.values() if v)
print(f"   ✓  Shift-time compatibility: {n_compat}/{len(ft_pt_compatible)} FT+PT pairs can stack")

# ── Paid hours per shift ─────────────────────────────────────────
FT_SHIFT_HOURS = 8.5
PT_SHIFT_HOURS = 4.0
WEEKLY_HOURS_CAP = 40.0

def role_hours(role):
    return FT_SHIFT_HOURS if role_shift_type.get(role) == "FT" else PT_SHIFT_HOURS

def role_tenths(role):  # integer tenths-of-hours for the CP-SAT model
    return int(round(role_hours(role) * 10))

# ── Read Role Coverage (ordered designated backups per role) ───
role_backups = {}  # role -> [name1, name2, ...] in priority order
if "Role Coverage" in wb_src.sheetnames:
    rc_ws = wb_src["Role Coverage"]
    for row in rc_ws.iter_rows(min_row=4, max_row=rc_ws.max_row, values_only=True):
        role_name = str(row[0]).strip() if row[0] else ""
        backup_raw = str(row[1]).strip() if row[1] else ""
        if role_name in ROLE_SET and backup_raw:
            names = [n.strip() for n in backup_raw.split(",") if n.strip()]
            if names:
                role_backups[role_name] = names
    print(f"   ✓  Loaded Role Coverage for {len(role_backups)} roles")

# Derive each employee's primary role from position 0 in Role Coverage
emp_primary = {}  # emp_name -> role where they're listed first
for role, names in role_backups.items():
    if names and names[0] not in emp_primary:
        emp_primary[names[0]] = role
for emp in employees:
    emp["priority"] = emp_primary.get(emp["name"])

# ── Read Overtime signups ──────────────────────────────────────
ot_signup = {}   # (day_idx, emp_name) -> declared type "FT" | "PT" | "FT/PT"

if "Overtime" in wb_src.sheetnames:
    ot_ws = wb_src["Overtime"]
    for row_idx in range(5, ot_ws.max_row + 1):
        name = ot_ws.cell(row=row_idx, column=1).value
        if not name or str(name).strip() == "":
            continue
        name = str(name).strip()
        for d in range(DAYS):
            val = ot_ws.cell(row=row_idx, column=2 + d).value
            if val and str(val).strip().upper() in ("FT", "PT", "FT/PT"):
                ot_signup[(d, name)] = str(val).strip().upper()
    if ot_signup:
        n_days = len({d for d, _ in ot_signup})
        print(f"   ✓  Loaded {len(ot_signup)} overtime signup(s) across {n_days} day(s)")

# ═══════════════════════════════════════════════════════════════
# STEP 2 — VALIDATE INPUT DATA
# ═══════════════════════════════════════════════════════════════
print("\n✅  Validating constraints…")
warnings = []

for emp in employees:
    # Check 2 days off per week
    for w in range(WEEKS):
        week_offs = sum(1 for d in emp["days_off"] if w*7 <= d < (w+1)*7)
        if week_offs != 2:
            warnings.append(f"  ⚠  [{emp['name']}] Week {w+1}: {week_offs} days off (expected 2)")

    if not emp["priority"] and not emp["capable"]:
        warnings.append(f"  ⚠  [{emp['name']}] Not listed in Role Coverage and has no Can Also Fill — will never be assigned")

    # A Full Time employee whose every capable role is PT can never work a
    # native day (hard no-downgrade rule forbids a PT-only day for FT staff)
    if emp["is_ft"]:
        reachable = set()
        if emp["priority"]:
            reachable.add(emp["priority"])
        for role, names in role_backups.items():
            if emp["name"] in names:
                reachable.add(role)
        reachable |= emp["capable"]
        if reachable and all(role_shift_type[r] == "PT" for r in reachable):
            warnings.append(f"  ⚠  [{emp['name']}] Full Time but only capable of PT roles — "
                            f"the no-downgrade rule blocks all native-day work")

if warnings:
    print("\n".join(warnings))
    print(f"\n   {len(warnings)} warning(s) — continuing anyway. Fix these in Employee Setup for best results.\n")
else:
    print("   ✓  All constraints look good")

# ═══════════════════════════════════════════════════════════════
# STEP 3 — GENERATE SCHEDULE  (CP-SAT, one joint solve per day)
# schedule[day_idx][role] = employee_name | None
# ═══════════════════════════════════════════════════════════════
print("\n⚙️   Generating schedule (CP-SAT joint optimization, one solve per day)…")

try:
    from ortools.sat.python import cp_model
except ImportError:
    sys.exit("❌  OR-Tools not installed.  Run: pip install ortools")

emp_lookup      = {emp["name"]: emp for emp in employees}
priority_holder = {}  # role -> emp dict (for output coloring)
for role, names in role_backups.items():
    if names and names[0] in emp_lookup:
        priority_holder[role] = emp_lookup[names[0]]

def fill_cost(emp, role):
    """Tier-5 preference cost, or None if the employee can't do the role.
       0 = primary, 1,2,3… = backup position, 100 = general pool."""
    if role in role_backups and emp["name"] in role_backups[role]:
        return role_backups[role].index(emp["name"])
    if role in emp["capable"]:
        return 100
    return None

# Objective tier weights. Each tier's single unit outweighs the maximum
# possible total of all tiers below it (see dominance notes), so the solve
# behaves lexicographically: coverage > native-gets-shift > avoid OT >
# avoid 40h+ > fill preference.
W_FILL      = 1                  # tier 5: max total ≈ 100 × 94 slots ≈ 1e4
W_OVER40    = 10_000             # tier 4 per tenth-hour: max ≈ 125×52×1e4 ≈ 6.5e7
W_OT        = 1_000_000_000      # tier 3 per OT unit:   max ≈ 2×52×1e9 ≈ 1e11
W_SHIFTLESS = 10**12             # tier 2 per idle native: max ≈ 52×1e12 ≈ 5e13
W_UNFILLED  = 10**15             # tier 1 per open role

schedule         = [{role: None for role in ROLES} for _ in range(DAYS)]
emp_day_roles    = {emp["name"]: {d: [] for d in range(DAYS)} for emp in employees}
unassigned_roles = []   # (day_idx, role)
shiftless_days   = []   # (day_idx, emp_name) — native but received no role
ot_marks         = set()  # (day_idx, emp_name, role) — render as overtime
weekly_hours     = {emp["name"]: [0.0] * WEEKS for emp in employees}

for day_idx in range(DAYS):
    w = day_idx // 7
    open_roles = [r for r in ROLES
                  if not (r in WEEKEND_CLOSED_ROLES and is_weekend(day_idx))]

    model = cp_model.CpModel()
    x = {}          # (name, role) -> BoolVar
    obj_terms = []

    for emp in employees:
        name   = emp["name"]
        native = day_idx not in emp["days_off"]
        ot     = ot_signup.get((day_idx, name))       # None | FT | PT | FT/PT

        if not native and not ot:
            continue                                   # fully unavailable

        for role in open_roles:
            cost = fill_cost(emp, role)
            if cost is None:
                continue
            if not native:
                # off-day OT: declared type gates which roles are reachable
                if ot != "FT/PT" and role_shift_type[role] != ot:
                    continue
            x[(name, role)] = model.NewBoolVar(f"x_{name}_{role}")
            obj_terms.append(W_FILL * cost * x[(name, role)])

        my_ft = [x[(name, r)] for r in open_roles
                 if (name, r) in x and role_shift_type[r] == "FT"]
        my_pt = [x[(name, r)] for r in open_roles
                 if (name, r) in x and role_shift_type[r] == "PT"]
        my_all = my_ft + my_pt
        if not my_all:
            continue

        # ≤1 FT role and ≤1 PT role per person per day (never FT+FT / PT+PT)
        if len(my_ft) > 1: model.Add(sum(my_ft) <= 1)
        if len(my_pt) > 1: model.Add(sum(my_pt) <= 1)

        # FT+PT stack only when the two shifts' times don't overlap
        for rf in open_roles:
            if (name, rf) not in x or role_shift_type[rf] != "FT":
                continue
            for rp in open_roles:
                if (name, rp) not in x or role_shift_type[rp] != "PT":
                    continue
                if not ft_pt_compatible[(rf, rp)]:
                    model.Add(x[(name, rf)] + x[(name, rp)] <= 1)

        # How many roles may this person hold today?
        #   native + OT declaring PT or FT/PT → 2 (FT base + PT add-on)
        #   anything else                     → 1
        can_stack = native and ot in ("PT", "FT/PT")
        if not can_stack:
            model.Add(sum(my_all) <= 1)

        # Hard no-downgrade: a Full Time employee never works a PT-only day.
        # (Off-day OT is exempt — declaring PT there is an explicit signup.)
        if native and emp["is_ft"] and my_pt:
            model.Add(sum(my_pt) <= sum(my_ft))

        if native:
            # Tier 2: native employee left with zero roles
            z = model.NewBoolVar(f"idle_{name}")
            model.Add(sum(my_all) + z >= 1)
            obj_terms.append(W_SHIFTLESS * z)

            # Tier 3: the stacked second role is the OT unit on a native day
            if can_stack:
                extra = model.NewBoolVar(f"extra_{name}")
                model.Add(sum(my_all) - 1 <= extra)
                obj_terms.append(W_OT * extra)
        else:
            # Tier 3: every off-day assignment is an OT unit
            obj_terms.append(W_OT * sum(my_all))

        # Tier 4: tenth-hours past the 40h weekly cap
        prior_t = int(round(weekly_hours[name][w] * 10))
        today_t = sum(role_tenths(r) * x[(name, r)] for r in open_roles
                      if (name, r) in x)
        over = model.NewIntVar(0, 2000, f"over_{name}")
        model.Add(over >= prior_t + today_t - int(WEEKLY_HOURS_CAP * 10))
        obj_terms.append(W_OVER40 * over)

    # Tier 1: role coverage — every open role wants exactly one person
    for role in open_roles:
        takers = [x[(e["name"], role)] for e in employees
                  if (e["name"], role) in x]
        if takers:
            model.Add(sum(takers) <= 1)
            unfilled = model.NewBoolVar(f"unfilled_{role}")
            model.Add(sum(takers) + unfilled >= 1)
            obj_terms.append(W_UNFILLED * unfilled)
        else:
            obj_terms.append(W_UNFILLED)   # constant: nobody can take it

    model.Minimize(sum(obj_terms))
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = 30.0
    status = solver.Solve(model)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        sys.exit(f"❌  Day {day_idx+1}: solver returned {solver.StatusName(status)} — "
                 f"this should not happen (all constraints on coverage are soft).")

    # ── Extract the day's solution ───────────────────────────────
    for (name, role), var in x.items():
        if solver.Value(var):
            schedule[day_idx][role] = name
            emp_day_roles[name][day_idx].append(role)
            weekly_hours[name][w] += role_hours(role)

    for emp in employees:
        name   = emp["name"]
        roles_today = emp_day_roles[name][day_idx]
        native = day_idx not in emp["days_off"]
        if not native:
            for r in roles_today:                     # off-day work = OT
                ot_marks.add((day_idx, name, r))
        elif len(roles_today) >= 2:
            for r in roles_today:                     # the PT add-on = OT
                if role_shift_type[r] == "PT":
                    ot_marks.add((day_idx, name, r))
        elif not roles_today:
            shiftless_days.append((day_idx, name))

    for role in ROLES:
        if schedule[day_idx][role] is None:
            if role in WEEKEND_CLOSED_ROLES and is_weekend(day_idx):
                schedule[day_idx][role] = "— Closed"
            else:
                schedule[day_idx][role] = "⚠ UNASSIGNED"
                unassigned_roles.append((day_idx, role))

if unassigned_roles:
    print(f"\n  ⚠  {len(unassigned_roles)} role-day slots could not be filled:")
    for d, r in unassigned_roles[:10]:
        print(f"     Day {d+1} ({DAY_NAMES[d%7]}) — {r}")
    if len(unassigned_roles) > 10:
        print(f"     … and {len(unassigned_roles)-10} more")
else:
    print("   ✓  All roles filled for all 28 days")

if shiftless_days:
    print(f"  ⚠  {len(shiftless_days)} scheduled-employee day(s) received no shift:")
    for d, n in shiftless_days[:10]:
        print(f"     Day {d+1} ({DAY_NAMES[d%7]}) — {n}")
    if len(shiftless_days) > 10:
        print(f"     … and {len(shiftless_days)-10} more")
else:
    print("   ✓  Every scheduled employee received a shift every working day")

if ot_marks:
    print(f"   ✓  {len(ot_marks)} overtime shift(s) assigned")

# ═══════════════════════════════════════════════════════════════
# STEP 4 — WRITE OUTPUT EXCEL
# ═══════════════════════════════════════════════════════════════
out_name = f"schedule_{START_DATE}_to_{END_DATE}.xlsx"
out_path = Path(args.file).parent / out_name
print(f"\n📝  Writing output → {out_name}")

wb_out = Workbook()

# ── Helpers for day header dates ───────────────────────────────
def day_date(day_idx):
    return START_DATE + timedelta(days=day_idx)

def day_header(day_idx):
    d = day_date(day_idx)
    return f"{d.strftime('%a')}\n{d.strftime('%m/%d')}"

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# SHEET A: SCHEDULE BY ROLE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
rv = wb_out.active
rv.title = "Schedule by Role"
rv.sheet_view.showGridLines = False
rv.freeze_panes = "C5"

END_COL = get_column_letter(2 + DAYS)
rv.merge_cells(f"A1:{END_COL}1")
rv["A1"] = f"SCHEDULE BY ROLE  ·  {START_DATE.strftime('%b %d, %Y')} – {END_DATE.strftime('%b %d, %Y')}"
rv["A1"].font = Font(name="Arial", bold=True, size=13, color=C_WHITE)
rv["A1"].fill = fl(C_NAVY); rv["A1"].alignment = al()
rv.row_dimensions[1].height = 30

rv.merge_cells(f"A2:{END_COL}2")
rv["A2"] = (
    "Auto-generated schedule. GOLD = priority holder. PURPLE = fill-in. LIGHT RED = overtime. "
    "DARK RED ⚠ UNASSIGNED = no capable available employee found — fix in Employee Setup. "
    "— Closed = role not scheduled on weekends. An employee may hold an FT + PT shift the same day (OT)."
)
rv["A2"].font = Font(name="Arial", size=8, italic=True, color=C_DARK)
rv["A2"].fill = fl(C_LAMBER); rv["A2"].alignment = al("left")
rv.row_dimensions[2].height = 16

# Fixed col headers
rv.column_dimensions["A"].width = 28
rv.column_dimensions["B"].width = 20
for ci, h in enumerate(["Role", "Priority Holder"], 1):
    for rr in [3,4]:
        c = rv.cell(row=rr, column=ci)
        c.font = fn(bold=True, color=C_WHITE, size=9)
        c.fill = fl(C_DARK); c.alignment = al(); c.border = br(C_DARK)
    rv.cell(row=3, column=ci).value = h

rv.row_dimensions[3].height = 18; rv.row_dimensions[4].height = 30

# Week + day headers
for w in range(WEEKS):
    wk_start = 3 + w*7   # col index
    wk_end   = wk_start + 6
    sl = get_column_letter(wk_start); el = get_column_letter(wk_end)
    rv.merge_cells(f"{sl}3:{el}3")
    c = rv.cell(row=3, column=wk_start, value=f"Week {w+1}")
    c.font = fn(bold=True, color=C_WHITE, size=9)
    c.fill = fl(WEEK_COLORS[w]); c.alignment = al(); c.border = br(WEEK_COLORS[w])
    for ci in range(wk_start+1, wk_end+1):
        rv.cell(row=3, column=ci).fill = fl(WEEK_COLORS[w])
        rv.cell(row=3, column=ci).border = br(WEEK_COLORS[w])
    for d in range(7):
        day_idx = w*7 + d
        col = wk_start + d
        rv.column_dimensions[get_column_letter(col)].width = 14
        dc = rv.cell(row=4, column=col, value=day_header(day_idx))
        dc.font = fn(bold=True, color=C_WHITE, size=8)
        dc.fill = fl(WEEK_COLORS[w]); dc.alignment = al(); dc.border = br(WEEK_COLORS[w])

# Role data rows
rv_row = 5
for gi, (gs, ge, glabel, gbg, gacc) in enumerate(ROLE_GROUPS):
    # Group separator
    rv.merge_cells(f"A{rv_row}:{END_COL}{rv_row}")
    gc = rv.cell(row=rv_row, column=1, value=f"  {glabel}")
    gc.font = fn(bold=True, color=C_WHITE, size=9)
    gc.fill = fl(gacc); gc.alignment = al("left")
    for ci in range(2, 3+DAYS):
        rv.cell(row=rv_row, column=ci).fill = fl(gacc)
    rv.row_dimensions[rv_row].height = 16
    rv_row += 1

    for ri in range(gs, min(ge+1, len(ROLES))):
        role = ROLES[ri]
        bg, acc = role_accent(ri)
        row_bg = C_WHITE if ri % 2 == 0 else C_GRAY2

        # Role name
        c = rv.cell(row=rv_row, column=1, value=role)
        c.font = fn(bold=True, size=9, color=acc)
        c.fill = fl(row_bg); c.alignment = al("left"); c.border = br()

        # Priority holder name
        ph_name = priority_holder[role]["name"] if role in priority_holder else "— None —"
        c = rv.cell(row=rv_row, column=2, value=ph_name)
        c.font = fn(size=9, color="78350F" if role in priority_holder else C_RED)
        c.fill = fl("FEF9C3" if role in priority_holder else C_LRED)
        c.alignment = al(); c.border = br()

        # Day assignment cells
        for day_idx in range(DAYS):
            col = 3 + day_idx
            assigned_emp = schedule[day_idx][role]
            cell = rv.cell(row=rv_row, column=col, value=assigned_emp or "")
            cell.font = fn(size=9)
            if assigned_emp == "⚠ UNASSIGNED":
                cell.fill = fl(C_DRED)
                cell.font = fn(bold=True, color=C_WHITE, size=8)
            elif assigned_emp == "— Closed":
                cell.fill = fl(C_GRAY2)
                cell.font = fn(italic=True, color=C_GRAY4, size=8)
            elif assigned_emp and (day_idx, assigned_emp, role) in ot_marks:
                cell.fill = fl(C_OT_BG)
                cell.font = fn(bold=True, color=C_OT_FG, size=9)
            elif assigned_emp and assigned_emp == ph_name:
                cell.fill = fl("FEF08A")
                cell.font = fn(bold=True, color="78350F", size=9)
            elif assigned_emp:
                cell.fill = fl(C_LPURP)
                cell.font = fn(bold=True, color=C_PURPLE, size=9)
            else:
                cell.fill = fl(row_bg)
            cell.alignment = al(); cell.border = br()

        rv.row_dimensions[rv_row].height = 18
        rv_row += 1

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# SHEET B: SCHEDULE BY EMPLOYEE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
ev = wb_out.create_sheet("Schedule by Employee")
ev.sheet_view.showGridLines = False
ev.freeze_panes = "D5"

END_COL_EV = get_column_letter(3 + DAYS)
ev.merge_cells(f"A1:{END_COL_EV}1")
ev["A1"] = f"SCHEDULE BY EMPLOYEE  ·  {START_DATE.strftime('%b %d, %Y')} – {END_DATE.strftime('%b %d, %Y')}"
ev["A1"].font = Font(name="Arial", bold=True, size=13, color=C_WHITE)
ev["A1"].fill = fl(C_NAVY); ev["A1"].alignment = al()
ev.row_dimensions[1].height = 30

ev.merge_cells(f"A2:{END_COL_EV}2")
ev["A2"] = ("GOLD = priority role. PURPLE = fill-in. LIGHT RED = overtime (off-day shift or FT+PT double). "
            "RED = day off (OFF/PTO). DARK RED ⚠ NO SHIFT = scheduled to work but no role available. — = not scheduled.")
ev["A2"].font = Font(name="Arial", size=8, italic=True, color=C_DARK)
ev["A2"].fill = fl("EFF6FF"); ev["A2"].alignment = al("left")
ev.row_dimensions[2].height = 16

ev.column_dimensions["A"].width = 22
ev.column_dimensions["B"].width = 12
ev.column_dimensions["C"].width = 24
for ci, h in enumerate(["Employee","Type","Priority Role"], 1):
    for rr in [3,4]:
        c = ev.cell(row=rr, column=ci)
        c.font = fn(bold=True, color=C_WHITE, size=9)
        c.fill = fl(C_DARK); c.alignment = al(); c.border = br(C_DARK)
    ev.cell(row=3, column=ci).value = h
ev.row_dimensions[3].height = 18; ev.row_dimensions[4].height = 30

# Week/day headers
for w in range(WEEKS):
    wk_start = 4 + w*7
    wk_end   = wk_start + 6
    sl = get_column_letter(wk_start); el = get_column_letter(wk_end)
    ev.merge_cells(f"{sl}3:{el}3")
    c = ev.cell(row=3, column=wk_start, value=f"Week {w+1}")
    c.font = fn(bold=True, color=C_WHITE, size=9)
    c.fill = fl(WEEK_COLORS[w]); c.alignment = al(); c.border = br(WEEK_COLORS[w])
    for ci in range(wk_start+1, wk_end+1):
        ev.cell(row=3, column=ci).fill = fl(WEEK_COLORS[w])
        ev.cell(row=3, column=ci).border = br(WEEK_COLORS[w])
    for d in range(7):
        day_idx = w*7 + d
        col = wk_start + d
        ev.column_dimensions[get_column_letter(col)].width = 14
        dc = ev.cell(row=4, column=col, value=day_header(day_idx))
        dc.font = fn(bold=True, color=C_WHITE, size=8)
        dc.fill = fl(WEEK_COLORS[w]); dc.alignment = al(); dc.border = br(WEEK_COLORS[w])

# Employee rows
shiftless_set = set(shiftless_days)   # (day_idx, name)

ev_row = 5
for ei, emp in enumerate(employees):
    row_bg = C_WHITE if ei % 2 == 0 else C_GRAY2
    is_ft  = emp["is_ft"]
    name   = emp["name"]

    c = ev.cell(row=ev_row, column=1, value=name)
    c.font = fn(bold=True, size=9); c.fill = fl(row_bg)
    c.alignment = al("left"); c.border = br()

    c = ev.cell(row=ev_row, column=2, value=emp["type"])
    c.font = fn(size=9, color=C_BLUE if is_ft else C_TEAL)
    c.fill = fl(row_bg); c.alignment = al(); c.border = br()

    c = ev.cell(row=ev_row, column=3, value=emp["priority"] or "—")
    c.font = fn(size=9); c.fill = fl(row_bg); c.alignment = al(); c.border = br()

    for day_idx in range(DAYS):
        col   = 4 + day_idx
        roles_today = emp_day_roles[name][day_idx]
        has_ot = any((day_idx, name, r) in ot_marks for r in roles_today)

        if day_idx in emp["days_off"] and not roles_today:
            val = emp["days_off_type"].get(day_idx, "OFF")
            bg  = C_LRED; fg = C_RED; bold = True
        elif (day_idx, name) in shiftless_set:
            val = "⚠ NO SHIFT"
            bg  = C_DRED; fg = C_WHITE; bold = True
        elif not roles_today:
            val = "—"
            bg  = C_GRAY2; fg = C_GRAY4; bold = False
        else:
            val = "\n+ ".join(roles_today)
            if has_ot:
                bg = C_OT_BG; fg = C_OT_FG; bold = True
            elif roles_today == [emp["priority"]]:
                bg = "FEF08A"; fg = "78350F"; bold = True
            else:
                bg = C_LPURP; fg = C_PURPLE; bold = True

        cell = ev.cell(row=ev_row, column=col, value=val)
        cell.font = Font(name="Arial", bold=bold, color=fg, size=8)
        cell.fill = fl(bg); cell.alignment = al(); cell.border = br()

    ev.row_dimensions[ev_row].height = 24
    ev_row += 1

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# SHEET C: SUMMARY & STATS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
ss = wb_out.create_sheet("Summary & Stats")
ss.sheet_view.showGridLines = False
ss.column_dimensions["A"].width = 26
ss.column_dimensions["B"].width = 14
ss.column_dimensions["C"].width = 14
ss.column_dimensions["D"].width = 14
ss.column_dimensions["E"].width = 20
for col in ["F","G","H","I"]:
    ss.column_dimensions[col].width = 11

ss.merge_cells("A1:I1")
ss["A1"] = f"SCHEDULE SUMMARY  ·  {START_DATE} → {END_DATE}"
ss["A1"].font = Font(name="Arial", bold=True, size=13, color=C_WHITE)
ss["A1"].fill = fl(C_NAVY); ss["A1"].alignment = al()
ss.row_dimensions[1].height = 28

# Per-employee stats
STAT_HEADERS = ["Employee","FT Shifts","PT Shifts","Days Off","Fill-in Count",
                "Wk1 Hrs","Wk2 Hrs","Wk3 Hrs","Wk4 Hrs"]
for ci, h in enumerate(STAT_HEADERS, 1):
    c = ss.cell(row=2, column=ci, value=h)
    c.font = fn(bold=True, color=C_WHITE, size=9)
    c.fill = fl(C_BLUE); c.alignment = al(); c.border = br(C_BLUE)
ss.row_dimensions[2].height = 20

for ei, emp in enumerate(employees):
    row = 3 + ei
    row_bg = C_WHITE if ei % 2 == 0 else C_GRAY2
    name = emp["name"]

    roles_worked = [r for d in range(DAYS) for r in emp_day_roles[name][d]]
    ft_count = sum(1 for r in roles_worked if role_shift_type.get(r) == "FT")
    pt_count = sum(1 for r in roles_worked if role_shift_type.get(r) == "PT")
    off_count = len(emp["days_off"])
    fillin    = sum(1 for r in roles_worked if r != emp["priority"])
    wk_hrs    = weekly_hours[name]

    row_vals = [name, ft_count, pt_count, off_count, fillin] + wk_hrs
    for ci, val in enumerate(row_vals, 1):
        is_hrs_col = ci >= 6
        val = round(val, 1) if is_hrs_col else val
        c = ss.cell(row=row, column=ci, value=val)
        c.alignment = al("left" if ci == 1 else "center")
        c.border = br()
        if is_hrs_col and val >= WEEKLY_HOURS_CAP:
            c.font = fn(bold=True, color=C_RED, size=9)
            c.fill = fl(C_LRED)
        else:
            c.font = fn(size=9, bold=(ci == 1))
            c.fill = fl(row_bg)
    ss.row_dimensions[row].height = 17

# Unassigned roles summary
ua_row = 3 + len(employees) + 2
ss.merge_cells(f"A{ua_row}:I{ua_row}")
ss.cell(row=ua_row, column=1,
    value=f"{'✓ All roles filled' if not unassigned_roles else f'⚠  {len(unassigned_roles)} unassigned role-days — review Schedule by Role'}")
c = ss.cell(row=ua_row, column=1)
c.font = fn(bold=True, size=10, color=C_WHITE)
c.fill = fl(C_GREEN if not unassigned_roles else C_RED)
c.alignment = al()
ss.row_dimensions[ua_row].height = 22

if unassigned_roles:
    ss.merge_cells(f"A{ua_row+1}:I{ua_row+1}")
    ss.cell(row=ua_row+1, column=1,
        value="Role | Day  (check Schedule by Role tab and add capable employees in Employee Setup)").font = fn(bold=True, color=C_WHITE, size=9)
    ss.cell(row=ua_row+1, column=1).fill = fl(C_RED)
    ss.cell(row=ua_row+1, column=1).alignment = al("left")
    ss.row_dimensions[ua_row+1].height = 18
    for i, (d, r) in enumerate(unassigned_roles):
        rr = ua_row + 2 + i
        ss.merge_cells(f"A{rr}:I{rr}")
        d_label = f"Day {d+1} (W{d//7+1} {DAY_NAMES[d%7]} {day_date(d).strftime('%m/%d')})"
        ss.cell(row=rr, column=1, value=f"  {r}  —  {d_label}").font = fn(size=9, color=C_RED)
        ss.cell(row=rr, column=1).fill = fl(C_LRED)
        ss.cell(row=rr, column=1).alignment = al("left")
        ss.row_dimensions[rr].height = 16

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# SHEET D: COVERAGE GAPS — scheduled employees who got no shift
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
cg = wb_out.create_sheet("Coverage Gaps")
cg.sheet_view.showGridLines = False
cg.column_dimensions["A"].width = 26
cg.column_dimensions["B"].width = 10
cg.column_dimensions["C"].width = 8
cg.column_dimensions["D"].width = 12
cg.column_dimensions["E"].width = 44

cg.merge_cells("A1:E1")
cg["A1"] = f"COVERAGE GAPS  ·  {START_DATE} → {END_DATE}"
cg["A1"].font = Font(name="Arial", bold=True, size=13, color=C_WHITE)
cg["A1"].fill = fl(C_NAVY); cg["A1"].alignment = al()
cg.row_dimensions[1].height = 28

cg.merge_cells("A2:E2")
cg["A2"] = ("Employees who were scheduled to work (not OFF/PTO) but received no role that day. "
            "The generator avoids this whenever possible — rows here mean no feasible role remained.")
cg["A2"].font = Font(name="Arial", size=8, italic=True, color=C_DARK)
cg["A2"].fill = fl(C_LAMBER); cg["A2"].alignment = al("left")
cg.row_dimensions[2].height = 16

cg.merge_cells("A3:E3")
cg.cell(row=3, column=1,
    value=("✓ No gaps — every scheduled employee received a shift" if not shiftless_days
           else f"⚠  {len(shiftless_days)} employee-day(s) with no shift"))
c = cg.cell(row=3, column=1)
c.font = fn(bold=True, size=10, color=C_WHITE)
c.fill = fl(C_GREEN if not shiftless_days else C_RED)
c.alignment = al()
cg.row_dimensions[3].height = 22

if shiftless_days:
    for ci, h in enumerate(["Employee","Day","Week","Date","Roles They Can Fill"], 1):
        c = cg.cell(row=4, column=ci, value=h)
        c.font = fn(bold=True, color=C_WHITE, size=9)
        c.fill = fl(C_RED); c.alignment = al(); c.border = br(C_RED)
    cg.row_dimensions[4].height = 18

    for i, (d, name) in enumerate(sorted(shiftless_days, key=lambda t: (t[0], t[1]))):
        rr = 5 + i
        emp = emp_lookup[name]
        reachable = set(emp["capable"])
        for role, names in role_backups.items():
            if name in names:
                reachable.add(role)
        vals = [name, f"Day {d+1} ({DAY_NAMES[d%7]})", f"W{d//7+1}",
                day_date(d).strftime("%m/%d"), ", ".join(sorted(reachable)) or "— none —"]
        for ci, v in enumerate(vals, 1):
            c = cg.cell(row=rr, column=ci, value=v)
            c.font = fn(size=9, color=C_RED if ci == 1 else C_BLACK)
            c.fill = fl(C_LRED if ci == 1 else (C_WHITE if i % 2 == 0 else C_GRAY2))
            c.alignment = al("left"); c.border = br()
        cg.row_dimensions[rr].height = 16

wb_out.save(out_path)
print(f"\n✅  Done! Saved: {out_path}")
print(f"   Sheets: Schedule by Role | Schedule by Employee | Summary & Stats | Coverage Gaps")
