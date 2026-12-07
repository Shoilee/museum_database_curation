#!/usr/bin/env python3
"""
Compare two runs of the museum AI research (for example Claude vs Ollama).

Input: the two result workbooks (museums_AI_research_*.xlsx). Each run's stats CSV
(museums_AI_research_*_stats.csv, next to the workbook) is used for the web-call
numbers when it exists.

Comparisons (as on the whiteboard, "Consistency"):
  1. Use of AI      - counts of Confirmed use / No documented use / Not verifiable per run,
                      agreement per museum and Cohen's kappa.
  2. Type of AI     - museums per AI type per run, and Jaccard overlap of the
                      types each run found for the same museum.
  3. Activities     - the same for areas of application.
  4. Web calls      - average searches, page fetches and total web calls per museum.

Only museums that were researched in BOTH runs are compared in the agreement and
overlap metrics. The output is one Excel workbook with a summary, a per-museum
table and one chart per comparison.

Usage:
  python3 compare_runs.py museums_AI_research_claude.xlsx museums_AI_research_ollama.xlsx \
      --label-a Claude --label-b Ollama --out comparison_claude_vs_ollama.xlsx
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import Counter
from pathlib import Path
from statistics import mean

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

try:
    import museum_shared as shared
    TYPE_CATEGORIES = shared.AI_TYPES
    AREA_CATEGORIES = shared.AREAS
except ImportError:
    sys.exit("Put museum_shared.py in the same folder as this script.")

USE_LABELS = ["Confirmed use", "No documented use", "Not verifiable"]
NOT_RESEARCHED = "Not verifiable (not yet researched)"
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFF")
WRAP = Alignment(wrap_text=True, vertical="top")


# --------------------------------------------------------------------------
# Reading a run
# --------------------------------------------------------------------------
def norm(name: str) -> str:
    """Museum name as a matching key: case and punctuation do not matter."""
    return re.sub(r"[^a-z0-9]+", " ", str(name).lower()).strip()


def split_types(cell) -> list[str]:
    # Cell format: "Machine Learning, Computer Vision\n(technology detail)"
    if not cell:
        return []
    first_line = str(cell).split("\n")[0]
    return [t.strip() for t in first_line.split(",") if t.strip()]


def split_areas(cell) -> list[str]:
    # Cell format: "[Digitisation, Research] activities text"
    m = re.match(r"\s*\[(.*?)\]", str(cell or ""))
    return [a.strip() for a in m.group(1).split(",") if a.strip()] if m else []


def read_run(xlsx: Path, stats_csv: Path | None) -> dict:
    ws = load_workbook(xlsx, data_only=True)["AI in Museums"]
    museums: dict[str, dict] = {}
    current = None
    for row in ws.iter_rows(min_row=2, values_only=True):
        name, uses = row[1], row[3]
        if name:                      # first row of a museum; merged cells below are empty
            current = str(name).strip()
            museums[norm(current)] = {"name": current, "uses": str(uses).strip(),
                                      "types": set(), "areas": set()}
        if current is None:
            continue
        m = museums[norm(current)]
        if m["uses"] == "Confirmed use":        # project rows: collect types and areas per museum
            m["types"].update(split_types(row[4]))
            m["areas"].update(split_areas(row[5]))

    stats: dict[str, dict] = {}
    if stats_csv and stats_csv.exists():
        with stats_csv.open(encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                stats[norm(r["museum"])] = {k: float(r[k]) for k in
                                            ("seconds", "searches", "fetches")}
    for key, m in museums.items():
        m["researched"] = m["uses"] != NOT_RESEARCHED
        m["stats"] = stats.get(key)   # None when the run has no stats file
    return museums


# --------------------------------------------------------------------------
# Metrics
# --------------------------------------------------------------------------
def jaccard(a: set, b: set):
    union = a | b
    return len(a & b) / len(union) if union else None


def kappa(pairs: list[tuple[str, str]], labels: list[str]):
    n = len(pairs)
    if n == 0:
        return None
    observed = sum(a == b for a, b in pairs) / n
    ca = Counter(a for a, _ in pairs)
    cb = Counter(b for _, b in pairs)
    expected = sum((ca[l] / n) * (cb[l] / n) for l in labels)
    return 1.0 if expected == 1 else (observed - expected) / (1 - expected)


def avg(values):
    vals = [v for v in values if v is not None]
    return round(mean(vals), 3) if vals else None


def compare_rows(A: dict, B: dict) -> list[dict]:
    rows = []
    for key in sorted(set(A) & set(B)):
        a, b = A[key], B[key]
        if not (a["researched"] and b["researched"]):
            continue
        sa, sb = a["stats"], b["stats"]
        rows.append({
            "museum": a["name"],
            "uses_a": a["uses"], "uses_b": b["uses"],
            "same": a["uses"] == b["uses"],
            "types_a": sorted(a["types"]), "types_b": sorted(b["types"]),
            "type_j": jaccard(a["types"], b["types"]) if (a["uses"] == "Confirmed use" or b["uses"] == "Confirmed use") else None,
            "areas_a": sorted(a["areas"]), "areas_b": sorted(b["areas"]),
            "area_j": jaccard(a["areas"], b["areas"]) if (a["uses"] == "Confirmed use" or b["uses"] == "Confirmed use") else None,
            "searches_a": sa["searches"] if sa else None, "searches_b": sb["searches"] if sb else None,
            "fetches_a": sa["fetches"] if sa else None, "fetches_b": sb["fetches"] if sb else None,
            "seconds_a": sa["seconds"] if sa else None, "seconds_b": sb["seconds"] if sb else None,
        })
    return rows


def web_calls(s):
    return s["searches"] + s["fetches"] if s else None


# --------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------
def write_table(ws, header, rows, start_row=1):
    for c, h in enumerate(header, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill, cell.font, cell.alignment = HEAD_FILL, HEAD_FONT, WRAP
    for r, values in enumerate(rows, start_row + 1):
        for c, v in enumerate(values, 1):
            ws.cell(row=r, column=c, value=v).alignment = WRAP
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    for c in range(1, len(header) + 1):
        ws.column_dimensions[ws.cell(row=start_row, column=c).column_letter].width = 22
    return start_row + len(rows)


def add_bar_chart(ws, title, last_row, label_a, label_b, anchor, y_title):
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = title
    chart.y_axis.title = y_title
    data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=last_row)
    cats = Reference(ws, min_col=1, min_row=2, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width, chart.height = 22, 12
    ws.add_chart(chart, anchor)


def build_output(A, B, out: Path, label_a: str, label_b: str):
    rows = compare_rows(A, B)
    res_a = [m for m in A.values() if m["researched"]]
    res_b = [m for m in B.values() if m["researched"]]
    n = len(rows)

    pairs = [(r["uses_a"], r["uses_b"]) for r in rows]
    po = sum(a == b for a, b in pairs) / n if n else None
    yes_agree = sum((a == "Confirmed use") == (b == "Confirmed use") for a, b in pairs) / n if n else None
    k = kappa(pairs, USE_LABELS)

    searches_a = avg(r["searches_a"] for r in rows)
    searches_b = avg(r["searches_b"] for r in rows)
    fetches_a = avg(r["fetches_a"] for r in rows)
    fetches_b = avg(r["fetches_b"] for r in rows)
    calls_a = avg(r["searches_a"] + r["fetches_a"] if r["searches_a"] is not None else None for r in rows)
    calls_b = avg(r["searches_b"] + r["fetches_b"] if r["searches_b"] is not None else None for r in rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    summary = [
        ("Museums researched", len(res_a), len(res_b), f"both runs: {n}"),
        ("Use of AI: same answer (per museum)", po, None, "share of museums in both runs with the same Uses AI? value"),
        ("Use of AI: Yes vs not-Yes agreement", yes_agree, None, "share of museums where both runs agree on Yes or not"),
        ("Use of AI: Cohen's kappa", k, None, "1 = perfect agreement, 0 = chance level"),
        ("Type of AI: mean Jaccard overlap", avg(r["type_j"] for r in rows), None,
         "museums where at least one run says Yes; 1 = same types"),
        ("Activities: mean Jaccard overlap", avg(r["area_j"] for r in rows), None,
         "museums where at least one run says Yes; 1 = same areas"),
        ("Avg searches per museum", searches_a, searches_b, "matched museums with stats"),
        ("Avg page fetches per museum", fetches_a, fetches_b, "matched museums with stats"),
        ("Avg web calls per museum (searches + fetches)", calls_a, calls_b, "matched museums with stats"),
        ("Avg seconds per museum", avg(r["seconds_a"] for r in rows), avg(r["seconds_b"] for r in rows),
         "matched museums with stats"),
    ]
    write_table(ws, ["Metric", label_a, label_b, "Note"], summary)
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["D"].width = 60

    # Per-museum table
    wm = wb.create_sheet("Per museum")
    header = ["Museum", f"Uses AI ({label_a})", f"Uses AI ({label_b})", "Same answer",
              f"AI types ({label_a})", f"AI types ({label_b})", "Types Jaccard",
              f"Areas ({label_a})", f"Areas ({label_b})", "Areas Jaccard",
              f"Searches ({label_a})", f"Searches ({label_b})",
              f"Web calls ({label_a})", f"Web calls ({label_b})"]
    body = []
    for r in rows:
        body.append([r["museum"], r["uses_a"], r["uses_b"], "yes" if r["same"] else "no",
                     ", ".join(r["types_a"]), ", ".join(r["types_b"]), r["type_j"],
                     ", ".join(r["areas_a"]), ", ".join(r["areas_b"]), r["area_j"],
                     r["searches_a"], r["searches_b"],
                     (r["searches_a"] + r["fetches_a"]) if r["searches_a"] is not None else None,
                     (r["searches_b"] + r["fetches_b"]) if r["searches_b"] is not None else None])
    write_table(wm, header, body)
    wm.column_dimensions["A"].width = 30

    # Use of AI counts (all researched museums of each run)
    wu = wb.create_sheet("Use of AI")
    cnt_a = Counter(m["uses"] for m in res_a)
    cnt_b = Counter(m["uses"] for m in res_b)
    body = [[l, cnt_a.get(l, 0), cnt_b.get(l, 0)] for l in USE_LABELS]
    last = write_table(wu, ["Uses AI?", label_a, label_b], body)
    add_bar_chart(wu, "Use of AI (number of museums)", last, label_a, label_b, "E2",
                  "Museums")

    # AI types and areas: number of museums per category (researched museums with Yes)
    def category_sheet(title, categories, key):
        sheet = wb.create_sheet(title)
        yes_a = [m for m in res_a if m["uses"] == "Confirmed use"]
        yes_b = [m for m in res_b if m["uses"] == "Confirmed use"]
        names = list(categories) + sorted(
            {x for m in yes_a + yes_b for x in m[key]} - set(categories))
        body = [[c, sum(c in m[key] for m in yes_a), sum(c in m[key] for m in yes_b)]
                for c in names]
        last = write_table(sheet, ["Category", label_a, label_b], body)
        add_bar_chart(sheet, f"{title} (number of museums)", last, label_a, label_b,
                      "E2", "Museums")

    category_sheet("AI types", TYPE_CATEGORIES, "types")
    category_sheet("Activities", AREA_CATEGORIES, "areas")

    # Web calls
    wc = wb.create_sheet("Web calls")
    body = [[label_a, len([r for r in rows if r["searches_a"] is not None]),
             searches_a, fetches_a, calls_a],
            [label_b, len([r for r in rows if r["searches_b"] is not None]),
             searches_b, fetches_b, calls_b]]
    last = write_table(wc, ["Run", "Museums with stats", "Avg searches", "Avg fetches",
                            "Avg web calls"], body)
    add_bar_chart(wc, "Average web calls per museum", last, label_a, label_b, "G2",
                  "Calls per museum")
    wb.save(out)

    return {"n": n, "po": po, "yes_agree": yes_agree, "kappa": k,
            "type_j": avg(r["type_j"] for r in rows), "area_j": avg(r["area_j"] for r in rows),
            "calls_a": calls_a, "calls_b": calls_b}


def print_summary(res, label_a, label_b, out):
    def f(x, pct=False):
        if x is None:
            return "n/a"
        return f"{x * 100:.0f}%" if pct else f"{x:.2f}"
    print(f"Museums researched in both runs: {res['n']}")
    print(f"Use of AI, same answer:      {f(res['po'], True)}")
    print(f"Use of AI, Yes vs not-Yes:   {f(res['yes_agree'], True)}")
    print(f"Use of AI, Cohen's kappa:    {f(res['kappa'])}")
    print(f"AI types, mean Jaccard:      {f(res['type_j'])}")
    print(f"Activities, mean Jaccard:    {f(res['area_j'])}")
    print(f"Avg web calls per museum:    {label_a} {f(res['calls_a'])}, {label_b} {f(res['calls_b'])}")
    print(f"\nSaved {out}")


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("run_a", type=Path, help="first run, .xlsx")
    ap.add_argument("run_b", type=Path, help="second run, .xlsx")
    ap.add_argument("--label-a", default=None, help="name for the first run (default: file name)")
    ap.add_argument("--label-b", default=None, help="name for the second run (default: file name)")
    ap.add_argument("--stats-a", type=Path, default=None,
                    help="stats CSV of the first run (default: <run>_stats.csv next to it)")
    ap.add_argument("--stats-b", type=Path, default=None,
                    help="stats CSV of the second run (default: <run>_stats.csv next to it)")
    ap.add_argument("--out", type=Path, default=Path("comparison.xlsx"))
    args = ap.parse_args()

    label_a = args.label_a or args.run_a.stem
    label_b = args.label_b or args.run_b.stem
    stats_a = args.stats_a or args.run_a.with_name(args.run_a.stem + "_stats.csv")
    stats_b = args.stats_b or args.run_b.with_name(args.run_b.stem + "_stats.csv")
    if not stats_b.exists():
        print(f"Note: no stats file for {label_b} ({stats_b.name}); web-call numbers for it are n/a.")

    A = read_run(args.run_a, stats_a)
    B = read_run(args.run_b, stats_b)
    res = build_output(A, B, args.out, label_a, label_b)
    print_summary(res, label_a, label_b, args.out)


if __name__ == "__main__":
    main()
