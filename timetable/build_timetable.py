#!/usr/bin/env python3
"""
Build the searchable timetable site from the consolidated Excel file.

Usage:
    python build_timetable.py CONSOLIDATE_TIME_TABLE_SHEET_FOC_FALL_2026.xlsx

Reads : the Excel workbook (one sheet per faculty member + a 'Faculty Index' sheet)
        data/groups.json  (optional, saved faculty groups: {"Group name": ["Faculty name", ...]})
Writes: data/sessions.csv, data/faculty.csv, data/rooms.csv  (clean, normalised data)
        index.html                                          (the app, with data embedded)
Needs : pip install openpyxl
"""
import csv, json, re, sys, collections, datetime
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).parent
SRC = sys.argv[1] if len(sys.argv) > 1 else str(HERE / "timetable.xlsx")
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
mins = lambda t: t.hour * 60 + t.minute
hhmm = lambda m: f"{m // 60:02d}:{m % 60:02d}"

wb = load_workbook(SRC, data_only=True)

# ---- 1. faculty list from the index sheet -------------------------------------------
faculty = []
for r in wb["Faculty Index"].iter_rows(min_row=5, values_only=True):
    if r[1]:
        faculty.append({"name": str(r[1]).strip(), "dept": r[0]})

# ---- 2. one row per class period from each faculty sheet ------------------------------
rows = []
for f in faculty:
    ws = wb[f["name"]]
    for r in ws.iter_rows(min_row=6, values_only=True):
        if r[0] in DAYS and r[1] and r[2]:
            rows.append(dict(name=f["name"], d=DAYS.index(r[0]), s=mins(r[1]), e=mins(r[2]),
                             code=r[3], title=r[4], section=r[5], room=r[6]))

# faculty with no classes are left out (they would otherwise always show as "free")
with_classes = {r["name"] for r in rows}
excluded = [f["name"] for f in faculty if f["name"] not in with_classes]
faculty = [f for f in faculty if f["name"] in with_classes]
for i, f in enumerate(faculty, 1):
    f["id"] = f"F{i:02d}"
fid = {f["name"]: f["id"] for f in faculty}
for r in rows:
    r["f"] = fid[r["name"]]

def short_section(sec):
    p = str(sec).split("-")
    return f"{p[2]} {p[3]}-{p[4]}" if len(p) >= 5 else str(sec)

# ---- 3. merge consecutive periods of the same class into one block --------------------
rows.sort(key=lambda r: (r["f"], r["d"], r["code"], r["section"], r["room"], r["s"]))
merged = []
for r in rows:
    k = lambda x: (x["f"], x["d"], x["code"], x["section"], x["room"])
    if merged and k(merged[-1]) == k(r) and 0 <= r["s"] - merged[-1]["e"] <= 10:
        merged[-1]["e"] = r["e"]
    else:
        merged.append(dict(r))

# ---- 4. join classes taught together (same teacher, time and room, different sections) -
grp = collections.defaultdict(list)
for m in merged:
    grp[(m["f"], m["d"], m["s"], m["e"], m["room"])].append(m)
blocks = []
for (f, d, s, e, room), ms in sorted(grp.items()):
    uniq = lambda xs: list(dict.fromkeys(xs))
    blocks.append(dict(f=f, d=d, s=s, e=e, room=room,
                       code=" / ".join(uniq(m["code"] for m in ms)),
                       title=" / ".join(uniq(m["title"] for m in ms)),
                       secs=uniq(short_section(m["section"]) for m in ms)))

# ---- 5. sanity checks (printed, not fatal) --------------------------------------------
issues = []
by = collections.defaultdict(list)
for b in blocks:
    by[(b["f"], b["d"])].append(b)
for (f, d), bl in by.items():
    bl.sort(key=lambda b: b["s"])
    for a, b in zip(bl, bl[1:]):
        if b["s"] < a["e"]:
            issues.append(f"{f} {DAYS[d]}: {a['code']} {hhmm(a['s'])}-{hhmm(a['e'])} overlaps {b['code']} {hhmm(b['s'])}-{hhmm(b['e'])}")
rooms_at = collections.defaultdict(set)
for b in blocks:
    for t in range(b["s"], b["e"], 10):
        rooms_at[(b["room"], b["d"], t)].add(b["f"])
room_clash = {(k[0], k[1]) for k, v in rooms_at.items() if len(v) > 1}
for rm, d in sorted(room_clash):
    issues.append(f"Room {rm} used by several teachers at once on {DAYS[d]}")

periods = sorted({(r["s"], r["e"]) for r in rows})
rooms = sorted({b["room"] for b in blocks}, key=lambda x: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", x)])

# ---- 6. groups ------------------------------------------------------------------------
groups = {}
gp = HERE / "data" / "groups.json"
if gp.exists():
    for gname, names in json.loads(gp.read_text(encoding="utf-8")).items():
        ids = [fid[n] for n in names if n in fid]
        missing = [n for n in names if n not in fid]
        if missing:
            issues.append(f"Group '{gname}': names not found: {missing}")
        groups[gname] = ids

# ---- 7. write outputs -----------------------------------------------------------------
(HERE / "data").mkdir(exist_ok=True)
with open(HERE / "data/sessions.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.writer(fh)
    w.writerow(["faculty_id", "faculty", "day", "start", "end", "course_code", "course_title",
                "section_id", "program", "batch_section", "room"])
    for r in sorted(rows, key=lambda r: (r["f"], r["d"], r["s"])):
        p = str(r["section"]).split("-")
        w.writerow([r["f"], r["name"], DAYS[r["d"]], hhmm(r["s"]), hhmm(r["e"]), r["code"], r["title"],
                    r["section"], p[2] if len(p) > 2 else "", "-".join(p[3:]) if len(p) > 3 else "", r["room"]])
with open(HERE / "data/faculty.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.writer(fh); w.writerow(["faculty_id", "name", "department"])
    for f in faculty: w.writerow([f["id"], f["name"], f["dept"]])
with open(HERE / "data/rooms.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.writer(fh); w.writerow(["room"])
    for r in rooms: w.writerow([r])

data = dict(
    semester="Fall 2026", built=datetime.date.today().isoformat(),
    periods=[{"s": s, "e": e} for s, e in periods],
    faculty=[{"id": f["id"], "name": f["name"], "dept": f["dept"]} for f in faculty],
    rooms=rooms, blocks=blocks, groups=groups,
)
payload = json.dumps(data, separators=(",", ":"), ensure_ascii=False)
tpl = (HERE / "template.html").read_text(encoding="utf-8")
(HERE / "index.html").write_text(tpl.replace("/*__DATA__*/null", payload), encoding="utf-8")

print(f"{len(faculty)} faculty, {len(rows)} class periods -> {len(blocks)} blocks, {len(rooms)} rooms, {len(periods)} periods/day")
if excluded: print("Left out (no classes listed):", ", ".join(excluded))
print("Checks:", "all clear" if not issues else "")
for i in issues: print("  -", i)
