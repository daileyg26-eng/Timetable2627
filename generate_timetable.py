#!/usr/bin/env python3
"""
2026-27 Master TimeTable Generator
Single-pass greedy scheduler with budget tracking.
"""
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Constants ─────────────────────────────────────────────────────────────
PERIOD_MINS = {1:60, 2:40, 3:50, 4:50, 5:60, 6:40}
DAYS    = [1,2,3,4,5]
PERIODS = [1,2,3,4,5,6]

HOMEROOMS = [
    'KA','KB','KC','KD',
    'F1A','F1B','F1C',
    '1/2A','1/2B','F2A',
    '2/3A','F2/3A','F2/3B',
    '3A','3/4A','F3/4A',
    '4A','F4/5A',
    '5A','5/6A','F5/6A',
    '6A','6/7A',
    '7/8A','F7/8A','8A',
]
TEACHERS = {
    'KA':'Bunganic h','KB':'Johnson','KC':'Mckinnon','KD':'Doody',
    'F1A':'Juteau','F1B':'Romero','F1C':'Tafler',
    '1/2A':'Peng','1/2B':'Sepp','F2A':'Woehrle',
    '2/3A':'Walker','F2/3A':'Bates','F2/3B':'Beaupre',
    '3A':'Bunganic h','3/4A':'Massicotte','F3/4A':'Wojcik',
    '4A':'Eaton','F4/5A':'Williams',
    '5A':'Eaton','5/6A':"O'Connor",'F5/6A':'Seguin',
    '6A':'Kachuik','6/7A':'Needham',
    '7/8A':'Alatepe','F7/8A':'Kay','8A':'Hawkins',
}
K_CLASSES  = {'KA','KB','KC','KD'}
F1_CLASSES = {'F1A','F1B','F1C'}
LIBRARY_ELIGIBLE = [
    '1/2A','1/2B','F2A','2/3A','F2/3A','F2/3B',
    '3A','3/4A','F3/4A','4A','F4/5A',
    '5A','5/6A','F5/6A','6A','6/7A',
]

SPEC_AVAIL = {
    'P/HF':[2,3,4,5],'P/GH':[1,2,3,4,5],
    'P/MF':[1,2],    'P/JE':[1,2,3,4,5],
    'P/KL':[1,2,3,4,5],'P/JM':[3,4,5],
    'P/JT':[1],
    'P/HW':[1,2,3,4,5],'P/EG':[1,2,3,4,5],'P/KF':[1,2,3,4,5],
}
SPEC_TARGET = {
    'P/HF':1008,'P/GH':1260,'P/MF':504,'P/JE':1260,'P/KL':1260,
    'P/JM':504,'P/JT':126,'P/HW':220,'P/EG':220,'P/KF':220,
}
SPEC_TEACHER = {
    'P/HF':'Foster','P/GH':'Hewitt','P/MF':'Fleet','P/JE':'Eastwood',
    'P/KL':'Loutrianak','P/JM':'Mercuri','P/JT':'Tompkins',
    'P/HW':'Wlodarczyk','P/EG':'Gladstone','P/KF':'Ford',
}
SPEC_FTE = {
    'P/HF':0.8,'P/GH':1.0,'P/MF':0.4,'P/JE':1.0,'P/KL':1.0,
    'P/JM':0.4,'P/JT':0.1,'P/HW':0.17,'P/EG':0.17,'P/KF':0.17,
}
SPEC_ALLOWED = {
    'P/HF': [c for c in HOMEROOMS if c not in K_CLASSES],
    'P/GH': [c for c in HOMEROOMS if c not in K_CLASSES],
    'P/MF': list(HOMEROOMS),
    'P/JE': [c for c in HOMEROOMS if c not in K_CLASSES and c not in F1_CLASSES],
    'P/KL': [c for c in HOMEROOMS if not c.startswith('F')],
    'P/JM': list(HOMEROOMS),
    'P/JT': list(HOMEROOMS),
    'P/HW': ['1/2A','1/2B','F2A'],
    'P/EG': ['2/3A','3/4A','3A'],
    'P/KF': ['5/6A','5A','6/7A','6A','F7/8A'],
}
SPECIALISTS = ['P/HF','P/GH','P/MF','P/JE','P/KL','P/JM','P/JT','P/HW','P/EG','P/KF']

# ── State ─────────────────────────────────────────────────────────────────
sched      = {c:{} for c in HOMEROOMS}      # cls -> {(d,p): spec}
spec_slots = {s:set() for s in SPECIALISTS} # spec -> set of (d,p) booked
hr_days    = {c:set() for c in HOMEROOMS}   # cls -> days already used

def prep_mins(cls):
    return sum(PERIOD_MINS[p] for (d,p),v in sched[cls].items()
               if str(v).startswith('P/'))

def spec_mins(spec):
    return sum(PERIOD_MINS[p] for c in HOMEROOMS
               for (d,p),v in sched[c].items() if v==spec)

def can_assign(spec, cls, day, per):
    if day not in SPEC_AVAIL[spec]:      return False
    if cls not in SPEC_ALLOWED[spec]:    return False
    if (day,per) in spec_slots[spec]:    return False  # spec already busy
    if (day,per) in sched[cls]:          return False  # slot taken
    if day in hr_days[cls]:              return False  # max 1 prep/day
    return True

def assign(spec, cls, day, per):
    sched[cls][(day,per)] = spec
    spec_slots[spec].add((day,per))
    hr_days[cls].add(day)

def find_slot(spec, cls, days_order=None, per_order=None):
    for d in (days_order or DAYS):
        for p in (per_order or [1,5,3,4,2,6]):
            if can_assign(spec, cls, d, p):
                return (d, p)
    return None

def add_up_to(spec, cls, want_mins, ceiling=260, prefer_large=False, max_periods=99):
    """Add periods of spec to cls until want_mins added, never exceeding ceiling total.
    Prefers periods that don't overshoot want_mins; among those prefers large if prefer_large."""
    added = 0
    used  = 0
    while added < want_mins and used < max_periods:
        budget = ceiling - prep_mins(cls)
        if budget <= 0:
            break
        need = want_mins - added
        # Sort: (0, ...) = fits within need; (1, ...) = overshoots by least
        def _key(m):
            if m <= need:
                return (0, -m) if prefer_large else (0, m)
            return (1, m - need)
        period_order = sorted(PERIODS, key=lambda x: _key(PERIOD_MINS[x]))
        best = None
        for p in period_order:
            if PERIOD_MINS[p] > budget:
                continue
            for d in SPEC_AVAIL[spec]:
                if can_assign(spec, cls, d, p):
                    best = (d, p)
                    break
            if best:
                break
        if not best:
            break
        assign(spec, cls, best[0], best[1])
        added += PERIOD_MINS[best[1]]
        used  += 1
    return added

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 1 – Lock HW / EG / KF
# ═══════════════════════════════════════════════════════════════════════════
LOCKED = [
    # P/HW  (60+50+60+50 = 220 min)
    ('P/HW','1/2A',1,1), ('P/HW','1/2B',2,3),
    ('P/HW','F2A', 3,5), ('P/HW','1/2A',4,3),
    # P/EG  (50+60+50+60 = 220 min)
    ('P/EG','2/3A',1,4), ('P/EG','3A',  2,5),
    ('P/EG','3/4A',3,3), ('P/EG','2/3A',4,1),
    # P/KF  (40+40+50+40+40 = 210 min)
    ('P/KF','5/6A',1,2), ('P/KF','6A',  2,6),
    ('P/KF','6/7A',3,4), ('P/KF','5A',  4,6),
    ('P/KF','F7/8A',5,6),
]
for spec,cls,d,p in LOCKED:
    assign(spec,cls,d,p)

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 1.5 – Pre-fill K classes with P/MF (days 1-2) + P/JM (days 3-5)
# Runs before any other phase to guarantee K classes get the best large slots.
# No global cap applied here; K classes have no other specialist options.
# ═══════════════════════════════════════════════════════════════════════════
for cls in K_CLASSES:
    for spec, days_order in [('P/MF', [1,2]), ('P/JM', [3,4,5])]:
        for d in days_order:
            if prep_mins(cls) >= 240:
                break
            slot = find_slot(spec, cls, days_order=[d], per_order=[1,5,3,4,2,6])
            if slot and prep_mins(cls) + PERIOD_MINS[slot[1]] <= 260:
                assign(spec, cls, slot[0], slot[1])

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 2 – French  (P/KL → English-track Gr 4-8, highest grades first)
# Leave 60 min headroom for PE; max 3 periods so at least 2 days stay free.
# ═══════════════════════════════════════════════════════════════════════════
FRENCH_CLASSES = ['8A','7/8A','6/7A','6A','5/6A','5A','4A']

for cls in FRENCH_CLASSES:
    already = prep_mins(cls)           # any Phase-1 locks (P/KF etc.)
    # Leave at least 40 min headroom for PE; cap at 180; never exceed ceiling
    kl_budget = min(180, 260 - already - 40)
    if kl_budget > 0:
        add_up_to('P/KL', cls, kl_budget, ceiling=260, prefer_large=True, max_periods=3)

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 3 – PE  (same specialist both blocks, 100 min; build Gr8→1)
# English Gr4-8 already ~180 min from French → only need ~60 min PE
# All others → full 100 min PE
# ═══════════════════════════════════════════════════════════════════════════
def assign_pe_pair(spec, cls, target=100):
    """Try to add two periods summing to target; fall back to one if needed."""
    # Find pair of periods on different days summing to target
    for p1 in [1,5,2,6,3,4]:
        for p2 in [1,5,2,6,3,4]:
            if PERIOD_MINS[p1]+PERIOD_MINS[p2] != target:
                continue
            for d1 in SPEC_AVAIL[spec]:
                if not can_assign(spec,cls,d1,p1): continue
                for d2 in SPEC_AVAIL[spec]:
                    if d2==d1: continue
                    if not can_assign(spec,cls,d2,p2): continue
                    # Check budget
                    if prep_mins(cls)+PERIOD_MINS[p1]+PERIOD_MINS[p2] > 260:
                        continue
                    assign(spec,cls,d1,p1)
                    assign(spec,cls,d2,p2)
                    return True
    # Fall back: single period closest to target (minimise over/undershoot)
    for p in sorted([1,5,2,6,3,4], key=lambda x: abs(PERIOD_MINS[x]-target)):
        for d in SPEC_AVAIL[spec]:
            if can_assign(spec,cls,d,p):
                if prep_mins(cls)+PERIOD_MINS[p] <= 260:
                    assign(spec,cls,d,p)
                    return True
    return False

# P/GH: higher grades (Gr 4-8 English + French Immersion non-K)
# 8A/7/8A: use 40 min PE to leave a free day for music (they have no P/KF lock)
# Other French-track classes: keep 60 (budget constraint may still limit to 40 anyway)
PE_GH = ['8A','F7/8A','7/8A','6/7A','6A','F5/6A','5/6A','F4/5A','5A','4A','F3/4A','3/4A']
for cls in PE_GH:
    if cls in {'8A','7/8A'}:
        target = 40
    elif cls in FRENCH_CLASSES:
        target = 60
    else:
        target = 100
    assign_pe_pair('P/GH', cls, target)

# P/HF: lower grades (no Day 1); F1C first so it gets better large-period slots
PE_HF = ['F1C','F1B','F1A','3A','F2/3B','F2/3A','2/3A','F2A','1/2B','1/2A']
for cls in PE_HF:
    assign_pe_pair('P/HF', cls, 100)

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 4 – Music  (P/JE; Gr6-8 full ~100 min, Gr3-5 single period)
# Skip classes already at 240+ prep.
# ═══════════════════════════════════════════════════════════════════════════
MUSIC_FULL   = ['8A','F7/8A','7/8A','6/7A','6A','F5/6A','5/6A']
MUSIC_SINGLE = ['F4/5A','5A','4A','F3/4A','3/4A','F2/3A','F2/3B',
                '3A','2/3A','F2A','1/2A','1/2B']

for cls in MUSIC_FULL:
    if cls in SPEC_ALLOWED['P/JE']:
        assign_pe_pair('P/JE', cls, 100)

for cls in MUSIC_SINGLE:
    if cls in SPEC_ALLOWED['P/JE'] and prep_mins(cls) < 260:
        budget = 260 - prep_mins(cls)
        # Only try periods that actually fit within budget
        po = [p for p in [1,5,3,4,2,6] if PERIOD_MINS[p] <= budget]
        if not po:
            continue
        slot = find_slot('P/JE', cls, per_order=po)
        if slot and prep_mins(cls)+PERIOD_MINS[slot[1]] <= 260:
            assign('P/JE', cls, slot[0], slot[1])

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 5 – Library  (P/MF Days 1-2, P/JM Days 3-5)
# Aim: every library-eligible class gets ≥1 visit from each.
# K classes also get covered by P/MF + P/JM.
# ═══════════════════════════════════════════════════════════════════════════
lib_all = list(K_CLASSES) + LIBRARY_ELIGIBLE   # K classes first for priority

for cls in lib_all:
    if prep_mins(cls) >= 250:
        continue
    if spec_mins('P/MF') >= SPEC_TARGET['P/MF'] * 1.1:
        break
    slot = find_slot('P/MF', cls, days_order=[1,2], per_order=[1,5,3,4,2,6])
    if slot and prep_mins(cls)+PERIOD_MINS[slot[1]] <= 260:
        assign('P/MF', cls, slot[0], slot[1])

for cls in lib_all:
    if prep_mins(cls) >= 250:
        continue
    if spec_mins('P/JM') >= SPEC_TARGET['P/JM'] * 1.1:
        break
    slot = find_slot('P/JM', cls, days_order=[3,4,5], per_order=[1,5,3,4,2,6])
    if slot and prep_mins(cls)+PERIOD_MINS[slot[1]] <= 260:
        assign('P/JM', cls, slot[0], slot[1])

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 6 – P/JT  (Day 1 only, ~126 min total)
# ═══════════════════════════════════════════════════════════════════════════
jt_classes = list(K_CLASSES) + ['F1A','F1B','F1C','1/2A']
jt_total = 0
for cls in jt_classes:
    if jt_total >= 126:
        break
    slot = find_slot('P/JT', cls, days_order=[1],
                     per_order=[2,6,3,4,1,5])   # prefer short periods
    if slot:
        new_total = jt_total + PERIOD_MINS[slot[1]]
        if new_total <= 140 and prep_mins(cls)+PERIOD_MINS[slot[1]] <= 260:
            assign('P/JT', cls, slot[0], slot[1])
            jt_total = new_total

# ═══════════════════════════════════════════════════════════════════════════
# PHASE 7 – Fill every homeroom to ≥240 min
# Per-class priority: try specialists in order, never exceed 260.
# ═══════════════════════════════════════════════════════════════════════════
FILL_PRI = {
    'KA':   ['P/MF','P/JM','P/JT'],
    'KB':   ['P/MF','P/JM','P/JT'],
    'KC':   ['P/MF','P/JM','P/JT'],
    'KD':   ['P/MF','P/JM','P/JT'],
    'F1A':  ['P/HF','P/GH','P/MF','P/JM'],
    'F1B':  ['P/HF','P/GH','P/MF','P/JM'],
    'F1C':  ['P/HF','P/GH','P/MF','P/JM'],
    '1/2A': ['P/HF','P/GH','P/JE','P/MF','P/JM'],   # P/HW excluded (locked)
    '1/2B': ['P/HF','P/GH','P/JE','P/MF','P/JM'],
    'F2A':  ['P/HF','P/GH','P/JE','P/MF','P/JM'],
    '2/3A': ['P/HF','P/GH','P/JE','P/MF','P/JM'],   # P/EG excluded (locked)
    'F2/3A':['P/HF','P/GH','P/JE','P/MF','P/JM'],
    'F2/3B':['P/HF','P/GH','P/JE','P/MF','P/JM'],
    '3A':   ['P/HF','P/GH','P/JE','P/MF','P/JM'],   # P/EG excluded (locked)
    '3/4A': ['P/HF','P/GH','P/JE','P/MF','P/JM'],   # P/EG excluded (locked)
    'F3/4A':['P/HF','P/GH','P/JE','P/MF','P/JM'],
    '4A':   ['P/KL','P/HF','P/GH','P/JE','P/MF','P/JM'],
    'F4/5A':['P/HF','P/GH','P/JE','P/MF','P/JM'],
    '5A':   ['P/KF','P/KL','P/HF','P/GH','P/JE','P/MF','P/JM'],
    '5/6A': ['P/KF','P/KL','P/HF','P/GH','P/JE','P/MF','P/JM'],
    'F5/6A':['P/HF','P/GH','P/JE','P/MF','P/JM'],
    '6A':   ['P/KF','P/KL','P/HF','P/GH','P/MF','P/JM'],
    '6/7A': ['P/KF','P/KL','P/HF','P/GH','P/MF','P/JM'],
    '7/8A': ['P/KL','P/HF','P/GH','P/MF','P/JM'],
    'F7/8A':['P/KF','P/HF','P/GH','P/MF','P/JM'],
    '8A':   ['P/KL','P/HF','P/GH','P/MF','P/JM'],
}

def fill_one(cls, ceiling=260):
    """Add one period to cls using FILL_PRI, largest-first (remaining check prevents overshoot)."""
    remaining = ceiling - prep_mins(cls)
    if remaining <= 0:
        return False
    for spec in FILL_PRI.get(cls, SPECIALISTS):
        if cls not in SPEC_ALLOWED[spec]:
            continue
        # skip over-capacity specialists
        if spec_mins(spec) >= SPEC_TARGET[spec] * 1.15:
            continue
        for p in sorted(PERIODS, key=lambda x: PERIOD_MINS[x], reverse=True):
            if PERIOD_MINS[p] > remaining:
                continue
            for d in SPEC_AVAIL[spec]:
                if can_assign(spec, cls, d, p):
                    assign(spec, cls, d, p)
                    return True
    # Slight overshoot allowed as last resort (cap at 130% to prevent runaway)
    for spec in FILL_PRI.get(cls, SPECIALISTS):
        if cls not in SPEC_ALLOWED[spec]:
            continue
        if spec_mins(spec) >= SPEC_TARGET[spec] * 1.3:
            continue
        slot = find_slot(spec, cls)
        if slot and prep_mins(cls)+PERIOD_MINS[slot[1]] <= 280:
            assign(spec, cls, slot[0], slot[1])
            return True
    return False

# Run fill until all classes reach 240 or no more slots available
for _ in range(20):          # max 20 passes
    still_low = [c for c in HOMEROOMS if prep_mins(c) < 240]
    if not still_low:
        break
    for cls in still_low:
        while prep_mins(cls) < 240:
            if not fill_one(cls):
                break

# ═══════════════════════════════════════════════════════════════════════════
# VALIDATION
# ═══════════════════════════════════════════════════════════════════════════
print("\n=== HOMEROOM PREP VALIDATION ===")
for cls in HOMEROOMS:
    pm   = prep_mins(cls)
    days = sorted(hr_days[cls])
    flag = "OK" if 240<=pm<=260 else ("LOW" if pm<240 else "HIGH")
    print(f"  {cls:8s}: {pm:3d} min  days={days}  [{flag}]")

print("\n=== SPECIALIST TEACH MINS ===")
for spec in SPECIALISTS:
    sm  = spec_mins(spec)
    tgt = SPEC_TARGET[spec]
    pct = sm/tgt*100 if tgt else 0
    flag= "OK" if 80<=pct<=120 else "OFF"
    print(f"  {spec}: {sm:4d} min  target={tgt}  ({pct:.0f}%)  [{flag}]")

print("\n=== DOUBLE-BOOKING CHECK ===")
found = 0
for spec in SPECIALISTS:
    for d in DAYS:
        for p in PERIODS:
            hits = [c for c in HOMEROOMS if sched[c].get((d,p))==spec]
            if len(hits)>1:
                print(f"  !! {spec} Day{d}P{p}: {hits}")
                found += 1
print("  None." if found==0 else f"  {found} violations.")

print("\n=== MAX-1-PREP/DAY CHECK ===")
found2 = 0
for cls in HOMEROOMS:
    from collections import Counter
    cnt = Counter(d for (d,p),v in sched[cls].items() if str(v).startswith('P/'))
    for d,n in cnt.items():
        if n>1:
            print(f"  !! {cls} Day{d}: {n} preps")
            found2 += 1
print("  None." if found2==0 else f"  {found2} violations.")

# ═══════════════════════════════════════════════════════════════════════════
# EXCEL OUTPUT
# ═══════════════════════════════════════════════════════════════════════════
SPEC_COLOR = {
    'P/HF':'92D050','P/GH':'92D050',
    'P/JE':'FFD966','P/KL':'9DC3E6',
    'P/MF':'F4B942','P/JM':'F4B942',
    'P/JT':'D9D9D9',
    'P/HW':'FF99CC','P/EG':'C5E0B4','P/KF':'FFE699',
}

wb = Workbook()
ws = wb.active
ws.title = "Master Timetable"

def col(n): return get_column_letter(n)
def mkfill(h): return PatternFill('solid', fgColor=h)
thin = Side(style='thin')
def bdr(): return Border(left=thin,right=thin,top=thin,bottom=thin)
CA = Alignment(horizontal='center',vertical='center',wrap_text=True)
LA = Alignment(horizontal='left',  vertical='center',wrap_text=True)

DAY_START = {1:3,2:10,3:17,4:24,5:31}
SEP_COLS  = {9,16,23,30,37}
COL_AL,COL_AM,COL_AN = 38,39,40

def dp_col(day,per): return DAY_START[day]+per-1

def sc(r,cn,v='',bg=None,fg='000000',bold=False,al=CA,do_border=True):
    cell = ws.cell(row=r,column=cn,value=v)
    if bg: cell.fill = mkfill(bg)
    cell.font      = Font(color=fg,bold=bold,size=9)
    cell.alignment = al
    if do_border: cell.border = bdr()
    return cell

# ── Row 1: Title
ws.merge_cells(f'A1:{col(45)}1')
c = ws.cell(row=1,column=1,value='2026-27 Master TimeTable and Prep Schedule')
c.font=Font(bold=True,size=13,color='FFFFFF')
c.fill=mkfill('1F4E79'); c.alignment=CA

# ── Rows 2-4: Day / Period / Minutes
for day,s in DAY_START.items():
    ws.merge_cells(start_row=2,start_column=s,end_row=2,end_column=s+5)
    c = ws.cell(row=2,column=s,value=f'Day {day}')
    c.fill=mkfill('2E75B6'); c.font=Font(bold=True,color='FFFFFF',size=10)
    c.alignment=CA; c.border=bdr()
    for i,p in enumerate(PERIODS):
        sc(3,s+i,f'P{p}',bg='BDD7EE',bold=True)
        sc(4,s+i,PERIOD_MINS[p],bg='DEEAF1')

sc(3,1,'',bg='D6DCE4'); sc(4,1,'Period Mins',bg='D6DCE4',al=LA,bold=True)
sc(3,2,'',bg='D6DCE4'); sc(4,2,'',bg='D6DCE4')

# ── Row 5: Column headers
sc(5,1,'Class',   bold=True,bg='D6DCE4',al=LA)
sc(5,2,'Teacher', bold=True,bg='D6DCE4',al=LA)
for day,s in DAY_START.items():
    for i,p in enumerate(PERIODS):
        sc(5,s+i,f'P{p}',bold=True,bg='D6DCE4')
sc(5,COL_AL,'Prep',  bold=True,bg='D6DCE4')
sc(5,COL_AM,'Teach', bold=True,bg='D6DCE4')
sc(5,COL_AN,'FTE',   bold=True,bg='D6DCE4')

# ── Gray separator columns
for sep in SEP_COLS:
    for r in range(1,50):
        ws.cell(row=r,column=sep).fill   = mkfill('BFBFBF')
        ws.cell(row=r,column=sep).border = bdr()

# ── Homeroom rows 6-31
for ri,cls in enumerate(HOMEROOMS):
    r = 6+ri
    row_bg = ('E2EFDA' if cls in K_CLASSES else
              'EEF3F8' if cls.startswith('F') else 'FFFFFF')
    sc(r,1,cls,        bg=row_bg,bold=True,al=LA)
    sc(r,2,TEACHERS[cls],bg=row_bg,al=LA)
    for day in DAYS:
        for per in PERIODS:
            cn = dp_col(day,per)
            v  = sched[cls].get((day,per),'')
            if str(v).startswith('P/'):
                sc(r,cn,v, bg=SPEC_COLOR.get(v,'FFFFFF'))
            elif v:
                sc(r,cn,str(v),fg='CC0000',bold=True)
            else:
                sc(r,cn,'')
    # AL: prep formula with conditional colour
    pm = prep_mins(cls)
    al_bg = ('C6EFCE' if 240<=pm<=260 else
             'FFEB9C' if pm>260       else 'FFC7CE')
    c = ws.cell(row=r,column=COL_AL)
    c.value     = f'=SUMPRODUCT(--(LEFT(C{r}:AJ{r},2)="P/"),$C$4:$AJ$4)'
    c.fill      = mkfill(al_bg)
    c.alignment = CA; c.border=bdr(); c.font=Font(bold=True,size=9)

# ── Row 32: separator
for cn in range(1,46):
    ws.cell(row=32,column=cn).fill   = mkfill('BFBFBF')
    ws.cell(row=32,column=cn).border = bdr()

# ── Row 33: Prep Teachers header
ws.cell(row=33,column=1,value='PREP TEACHERS').font=Font(bold=True,size=10)
ws.cell(row=33,column=1).alignment=LA
for day,s in DAY_START.items():
    for i,p in enumerate(PERIODS):
        sc(33,s+i,f'P{p}',bg='BDD7EE',bold=True)
sc(33,COL_AL,'Teach',bold=True,bg='BDD7EE')
sc(33,COL_AM,'Prep', bold=True,bg='BDD7EE')
sc(33,COL_AN,'FTE',  bold=True,bg='BDD7EE')

# ── Specialist rows 34-43
for si,spec in enumerate(SPECIALISTS):
    r  = 34+si
    bg = SPEC_COLOR.get(spec,'FFFFFF')
    sc(r,1,spec,                  bg=bg,bold=True,al=LA)
    sc(r,2,SPEC_TEACHER[spec],    bg=bg,al=LA)
    # blank all period cells
    for day in DAYS:
        for per in PERIODS:
            sc(r,dp_col(day,per),'',bg='F7F7F7')
    # fill with covered class codes
    for cls in HOMEROOMS:
        for day in DAYS:
            for per in PERIODS:
                if sched[cls].get((day,per))==spec:
                    cn = dp_col(day,per)
                    ex = ws.cell(row=r,column=cn).value
                    ws.cell(row=r,column=cn).value = cls if not ex else f"{ex}/{cls}"
                    ws.cell(row=r,column=cn).fill  = mkfill(bg)
                    ws.cell(row=r,column=cn).border= bdr()
                    ws.cell(row=r,column=cn).font  = Font(size=9)
                    ws.cell(row=r,column=cn).alignment = CA
    # summary
    sm = spec_mins(spec)
    tgt= SPEC_TARGET[spec]
    s_bg = 'C6EFCE' if abs(sm-tgt)<=tgt*0.15 else 'FFC7CE'
    sc(r,COL_AL,sm,  bg=s_bg)
    sc(r,COL_AM,1500-sm)
    sc(r,COL_AN,SPEC_FTE[spec])

# ── Column widths & row heights
ws.column_dimensions[col(1)].width = 8
ws.column_dimensions[col(2)].width = 14
for cn in range(3,42):
    ws.column_dimensions[col(cn)].width = 1.5 if cn in SEP_COLS else 5.5
ws.column_dimensions[col(COL_AL)].width = 6
ws.column_dimensions[col(COL_AM)].width = 6
ws.column_dimensions[col(COL_AN)].width = 5
for r in range(1,50):
    ws.row_dimensions[r].height = 15
ws.row_dimensions[1].height = 20
ws.freeze_panes = 'C6'

out = '/home/user/Timetable2627/timetable_2026_27.xlsx'
wb.save(out)
print(f'\nSaved: {out}')
