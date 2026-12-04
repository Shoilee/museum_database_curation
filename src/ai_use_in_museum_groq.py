#!/usr/bin/env python3
"""
museum_ai_research.py
---------------------
Researches, museum by museum, whether each museum uses AI, and writes
the results to one Excel file.

How it works (per museum)
  1. RESEARCH: Groq runs the whole search loop on its servers. The script
     uses openai/gpt-oss-120b with Groq's built-in `browser_search` tool,
     which replaced groq/compound (Compound was shut down on 21 Sep 2026).
     The model searches the web, reads pages and returns research notes
     with URLs.
  2. STRUCTURING: a second call (no tools, JSON mode) turns those notes
     into a fixed JSON structure. Browser search can't be combined with
     JSON output, so this has to be a separate step.
  3. CHECKS: every source URL is compared against the URLs that appeared
     in the research step. Use --check-links to also test that each link
     loads.
  Each museum's result is saved to a cache folder, so you can stop and
  restart at any time and finished museums are not researched again.

Excel output
  Sheet "AI in Museums": one numbered entry per museum, with one row per AI
      project. The number, museum name, country/address and "Uses AI?"
      cells are merged across a museum's rows, so each museum is counted
      once while every project keeps its own row and sources.
  Sheet "Summary": counts of AI types, areas, statuses and direct use vs
      collaboration, plus a short comparative summary written by the model.
  Sheet "Sources": one clickable link per row, with checks. (An Excel cell
      can hold only one clickable link, so the main table lists every URL
      as text and links the first one.)

Requirements
  pip install requests openpyxl
  export GROQ_API_KEY="gsk_..."        (Windows: set GROQ_API_KEY=gsk_...)

Usage
  python museum_ai_research.py museums.xlsx
  python museum_ai_research.py museums.csv  --out results.xlsx
  python museum_ai_research.py museums.txt  --start 1 --limit 10   # in groups
  python museum_ai_research.py museums.xlsx --check-links
  python museum_ai_research.py museums.xlsx --rebuild-only         # Excel from cache

Input list
  .txt  -> one museum per line (you can add the city/country after a comma)
  .csv / .xlsx -> the column named "Museum" (or the first column); an optional
          "City" / "Country" column is passed to the model to tell
          museums with similar names apart.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import re
import sys
import time
from collections import Counter
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------
API_URL = "https://api.groq.com/openai/v1/chat/completions"
RESEARCH_MODEL = "openai/gpt-oss-120b"   # supports built-in browser_search
STRUCTURE_MODEL = "openai/gpt-oss-120b"
PAUSE_BETWEEN_MUSEUMS = 3                # seconds, to stay under rate limits
MAX_RETRIES = 6

AI_TYPES = [
    "Machine Learning", "Computer Vision", "Natural Language Processing",
    "Generative AI", "Large Language Models", "Speech Recognition / Synthesis",
    "Recommender Systems", "Knowledge Graphs / Semantic AI", "Robotics",
    "Predictive Analytics", "Other", "Not specified in sources",
]
AREAS = [
    "Collection management", "Conservation", "Research", "Digitisation",
    "Visitor experience", "Accessibility", "Education", "Communication",
    "Internal management", "Other",
]
STATUSES = ["Operational", "Experimental / pilot", "Ongoing", "Completed",
            "Not specified"]
USE_MODES = ["Direct use", "External collaboration",
             "Direct use and external collaboration"]
SOURCE_TYPES = [
    "Official museum website", "Museum report / strategy document",
    "University / research centre", "Scientific publication",
    "Technology partner documentation", "Cultural organisation report",
    "News / other",
]

# --------------------------------------------------------------------------
# Prompts
# --------------------------------------------------------------------------
RESEARCH_PROMPT = """You are a careful research assistant investigating the use of Artificial Intelligence (AI) in museums.

MUSEUM: {museum}
{context}

TASK
Search the web to verify whether this museum uses AI technologies, which specific technologies, and for what activities or purposes.
- Include direct use of AI by the museum.
- Include collaborations with universities, research centres and companies ONLY when they have a practical, demonstrable impact on the museum's activities.
- Include experimental and pilot projects ONLY if they were tested in a real museum setting.
- For each project identify: project/application name; AI technologies (e.g. machine learning, computer vision, NLP, generative AI, LLMs); area of application (collection management, conservation, research, digitisation, visitor experience, accessibility, education, communication, internal management); purpose; whether it is direct use or an external collaboration (name the partners); status (operational, experimental/pilot, ongoing, completed); start/end dates if stated.

SOURCES (fundamental requirement)
Use only reliable, verifiable sources, in this order of priority:
1. Official museum website and official project pages
2. Institutional/annual reports, museum strategy documents
3. University and research-centre reports and publications
4. Scientific publications and academic articles
5. Official documentation from companies/technology partners directly involved
6. Reports from recognised cultural organisations
Avoid personal blogs, generic websites, undocumented promotional content and sources without verifiable references.
Search in the museum's own language as well as English.

RULES
- Do NOT invent information and do NOT infer AI use without evidence.
- If a source does not specify the technology used, say so explicitly.
- Give the exact, full URL of the specific page that supports each project (not just a homepage).
- If you find no evidence, say clearly that no documented use was found.
- Also report the museum's country and full postal address (from its official website).

OUTPUT
Write structured research notes: first the museum's country and address, then one section per AI project with all the fields above and the full URLs of its sources (with a note on what type of source each is). End with a line "CONCLUSION: Yes / No documented use / Not verifiable".
"""

STRUCTURE_PROMPT = """Convert the research notes below into JSON. Use ONLY information present in the notes. Do not add projects, technologies or URLs that are not in the notes. Copy URLs exactly.

Museum: {museum}

RESEARCH NOTES
<<<
{notes}
>>>

Return a single JSON object with exactly this structure:
{{
  "museum": "official museum name",
  "country_address": "Country – full postal address (or 'Not found')",
  "uses_ai": one of {uses_ai},
  "projects": [
    {{
      "project_name": "name of the project/application",
      "ai_types": list chosen from {ai_types},
      "ai_type_detail": "specific technology as described in sources, or 'Technology not specified in sources'",
      "areas": list chosen from {areas},
      "activities_purposes": "what the AI is used for, 1–3 sentences",
      "use_mode": one of {use_modes},
      "partners": "names of external partners, or ''",
      "status": one of {statuses},
      "status_detail": "dates or extra status info, or ''",
      "sources": [{{"url": "full URL", "title": "page or document title", "source_type": one of {source_types}}}]
    }}
  ]
}}
Rules: if uses_ai is not "Yes", "projects" must be []. Every project must have at least one source URL taken from the notes; drop any project that has none.
"""

SUMMARY_PROMPT = """Below are aggregated results of a study on the use of AI in {n} museums.
Write a brief comparative summary in English (about 200–300 words, plain paragraphs, no bullet points) of the main AI technologies and areas of application identified, the balance between direct use and external collaborations, and the maturity of projects (operational vs experimental). Use only the data provided; do not add examples that are not in the data.

DATA
{data}
"""

# --------------------------------------------------------------------------
# Groq API
# --------------------------------------------------------------------------
def explain_http_error(status: int, body: str, wait: float, from_header: bool,
                       attempt: int) -> str:
    """Build a readable message explaining a retryable Groq error and the wait."""
    if status == 429:
        reason = ("Groq is rate-limiting this API key (too many requests or tokens "
                  "in a time window).")
    else:
        reason = ("Groq's server had a temporary problem. This is usually not caused "
                  "by your key or your museum list.")
    source = ("Groq's Retry-After header" if from_header
              else "the script's default back-off (Groq sent no Retry-After header)")
    detail = " ".join(body.split())[:300] or "(no message in response)"
    lines = [
        f"    HTTP {status}: {reason}",
        f"      Waiting {wait:.0f}s (~{wait / 60:.1f} min), based on {source}.",
        f"      Attempt {attempt}/{MAX_RETRIES}. The script resumes automatically; "
        "finished museums are already cached.",
        f"      Groq said: {detail}",
    ]
    if wait >= 300:
        lines.append("      This is a long wait. It often means a per-day quota was hit, "
                     "and waiting may not clear it. Check your limits in the Groq console, "
                     "or split the run with --start and --limit.")
    return "\n".join(lines)


def groq_call(payload: dict, api_key: str) -> dict:
    headers = {"Authorization": f"Bearer {api_key}",
               "Content-Type": "application/json"}
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = requests.post(API_URL, headers=headers, json=payload, timeout=300)
        except requests.RequestException as e:
            wait = min(60, 5 * attempt)
            print(f"    network error ({e}); retrying in {wait}s")
            time.sleep(wait)
            continue
        if r.status_code == 200:
            return r.json()
        if r.status_code in (429, 500, 502, 503, 504):
            header_wait = r.headers.get("retry-after")
            from_header = bool(header_wait) and header_wait.replace(".", "").isdigit()
            wait = float(header_wait) if from_header else min(90, 10 * attempt)
            print(explain_http_error(r.status_code, r.text, wait, from_header, attempt))
            time.sleep(wait)
            continue
        raise RuntimeError(f"Groq API error {r.status_code}: {r.text[:500]}")
    raise RuntimeError("Groq API: too many retries")


def research_museum(museum: str, context: str, api_key: str, effort: str) -> tuple[str, str]:
    """Step 1 – Groq runs the search loop server-side. Returns (notes, raw_tool_text)."""
    payload = {
        "model": RESEARCH_MODEL,
        "messages": [{"role": "user",
                      "content": RESEARCH_PROMPT.format(museum=museum, context=context)}],
        "tools": [{"type": "browser_search"}],
        "tool_choice": "required",
        "reasoning_effort": effort,
        "temperature": 0.3,
        "max_completion_tokens": 8192,
    }
    data = groq_call(payload, api_key)
    msg = data["choices"][0]["message"]
    notes = msg.get("content") or ""
    # Keep whatever the API reports about executed searches (field names may vary).
    tool_text = json.dumps({k: v for k, v in msg.items() if k not in ("content", "role")},
                           ensure_ascii=False)
    return notes, tool_text


def structure_notes(museum: str, notes: str, api_key: str) -> dict:
    """Step 2 – convert free-text notes into validated JSON (no tools)."""
    prompt = STRUCTURE_PROMPT.format(
        museum=museum, notes=notes,
        uses_ai=json.dumps(["Yes", "No documented use", "Not verifiable"]),
        ai_types=json.dumps(AI_TYPES), areas=json.dumps(AREAS),
        use_modes=json.dumps(USE_MODES), statuses=json.dumps(STATUSES),
        source_types=json.dumps(SOURCE_TYPES),
    )
    payload = {
        "model": STRUCTURE_MODEL,
        "messages": [{"role": "user", "content": prompt}],
        "response_format": {"type": "json_object"},
        "reasoning_effort": "low",
        "temperature": 0,
        "max_completion_tokens": 8192,
    }
    for _ in range(3):
        data = groq_call(payload, api_key)
        text = data["choices"][0]["message"].get("content") or ""
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            m = re.search(r"\{.*\}", text, re.S)
            if m:
                try:
                    return json.loads(m.group(0))
                except json.JSONDecodeError:
                    pass
    raise RuntimeError("Could not parse JSON from structuring step")

# --------------------------------------------------------------------------
# Validation
# --------------------------------------------------------------------------
URL_RE = re.compile(r"https?://[^\s\]\)\"'<>【】,]+")


def norm_url(u: str) -> str:
    u = u.strip().rstrip(".;:")
    u = re.sub(r"^https?://(www\.)?", "", u.lower())
    return u.rstrip("/")


def pick(value, allowed, default):
    if isinstance(value, str):
        for a in allowed:
            if value.strip().lower() == a.lower():
                return a
    return default


def clean_result(res: dict, museum: str, research_text: str) -> dict:
    seen = {norm_url(u) for u in URL_RE.findall(research_text)}
    out = {
        "museum": res.get("museum") or museum,
        "input_name": museum,
        "country_address": res.get("country_address") or "Not found",
        "uses_ai": pick(res.get("uses_ai"), ["Yes", "No documented use", "Not verifiable"],
                        "Not verifiable"),
        "projects": [],
    }
    for p in res.get("projects") or []:
        sources = []
        for s in p.get("sources") or []:
            url = (s.get("url") or "").strip() if isinstance(s, dict) else str(s).strip()
            if not url.startswith("http"):
                continue
            sources.append({
                "url": url,
                "title": (s.get("title") if isinstance(s, dict) else "") or "",
                "source_type": pick(s.get("source_type") if isinstance(s, dict) else "",
                                    SOURCE_TYPES, "News / other"),
                "in_research_output": norm_url(url) in seen,
                "link_status": "",
            })
        if not sources:            # no evidence -> not reported
            continue
        out["projects"].append({
            "project_name": p.get("project_name") or "Unnamed project",
            "ai_types": [pick(t, AI_TYPES, "Other") for t in (p.get("ai_types") or [])]
                        or ["Not specified in sources"],
            "ai_type_detail": p.get("ai_type_detail") or "Technology not specified in sources",
            "areas": [pick(a, AREAS, "Other") for a in (p.get("areas") or [])] or ["Other"],
            "activities_purposes": p.get("activities_purposes") or "",
            "use_mode": pick(p.get("use_mode"), USE_MODES, "Direct use"),
            "partners": p.get("partners") or "",
            "status": pick(p.get("status"), STATUSES, "Not specified"),
            "status_detail": p.get("status_detail") or "",
            "sources": sources,
        })
    if out["uses_ai"] == "Yes" and not out["projects"]:
        out["uses_ai"] = "Not verifiable"
    if out["uses_ai"] != "Yes":
        out["projects"] = []
    return out


def check_links(result: dict) -> None:
    hdr = {"User-Agent": "Mozilla/5.0 (museum-ai-research link check)"}
    for p in result["projects"]:
        for s in p["sources"]:
            try:
                r = requests.head(s["url"], headers=hdr, allow_redirects=True, timeout=20)
                if r.status_code >= 400:
                    r = requests.get(s["url"], headers=hdr, allow_redirects=True,
                                     timeout=20, stream=True)
                s["link_status"] = "OK" if r.status_code < 400 else f"HTTP {r.status_code}"
            except requests.RequestException:
                s["link_status"] = "Unreachable"

# --------------------------------------------------------------------------
# Input
# --------------------------------------------------------------------------
def read_museums(path: Path) -> list[tuple[str, str]]:
    """Returns [(museum_name, extra_context)]."""
    rows: list[list[str]] = []
    header: list[str] = []
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        ws = load_workbook(path, read_only=True, data_only=True).active
        data = [[("" if c is None else str(c)).strip() for c in r]
                for r in ws.iter_rows(values_only=True)]
        header, rows = data[0], data[1:]
    elif path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            data = [[c.strip() for c in r] for r in csv.reader(f)]
        header, rows = data[0], data[1:]
    else:
        lines = [l.strip() for l in path.read_text(encoding="utf-8").splitlines()]
        return [(l, "") for l in lines if l and not l.startswith("#")]

    lower = [h.lower() for h in header]
    name_col = next((i for i, h in enumerate(lower) if "museum" in h or h == "name"), 0)
    ctx_cols = [i for i, h in enumerate(lower)
                if i != name_col and h in ("city", "country", "location", "address", "website")]
    museums = []
    for r in rows:
        if name_col < len(r) and r[name_col]:
            ctx = "; ".join(f"{header[i]}: {r[i]}" for i in ctx_cols if i < len(r) and r[i])
            museums.append((r[name_col], ctx))
    return museums

# --------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFF")
BAND_FILL = PatternFill("solid", fgColor="EEF3FA")
WRAP = Alignment(wrap_text=True, vertical="top")
COLUMNS = ["No.", "Museum", "Country and Address", "Uses AI?", "Specific Type of AI",
           "Activities and Purposes", "Project / Application",
           "Direct Use or External Collaboration", "Project Status",
           "Sources and Direct Links"]
WIDTHS = [6, 28, 32, 14, 30, 45, 30, 28, 20, 60]


def style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.freeze_panes = "A2"


def build_excel(results: list[dict], out: Path, summary_text: str) -> None:
    wb = Workbook()

    # ---- Sheet 1: main table ------------------------------------------------
    ws = wb.active
    ws.title = "AI in Museums"
    ws.append(COLUMNS)
    style_header(ws, len(COLUMNS))
    for i, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 2
    for n, res in enumerate(results, 1):
        projects = res["projects"] or [None]
        first = row
        for p in projects:
            if p is None:
                note = res["uses_ai"]
                vals = [n, res["museum"], res["country_address"], res["uses_ai"],
                        note, note, note, "—", "—", "No sources documenting AI use found"]
            else:
                types = f"{', '.join(p['ai_types'])}\n({p['ai_type_detail']})"
                mode = p["use_mode"] + (f" – partners: {p['partners']}" if p["partners"] else "")
                status = p["status"] + (f" ({p['status_detail']})" if p["status_detail"] else "")
                acts = f"[{', '.join(p['areas'])}] {p['activities_purposes']}"
                srcs = "\n".join(
                    f"{s['title'] or 'Source'} [{s['source_type']}]: {s['url']}"
                    for s in p["sources"])
                vals = [n, res["museum"], res["country_address"], res["uses_ai"],
                        types, acts, p["project_name"], mode, status, srcs]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(row=row, column=c, value=v)
                cell.alignment, cell.border = WRAP, BORDER
                if n % 2 == 0:
                    cell.fill = BAND_FILL
            if p is not None and p["sources"]:
                link_cell = ws.cell(row=row, column=10)
                link_cell.hyperlink = p["sources"][0]["url"]
                link_cell.font = Font(color="0563C1", underline="single")
            row += 1
        if row - 1 > first:   # one museum = one numbered entry
            for c in (1, 2, 3, 4):
                ws.merge_cells(start_row=first, start_column=c, end_row=row - 1, end_column=c)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(row - 1, 1)}"

    # ---- Sheet 2: summary ---------------------------------------------------
    sm = wb.create_sheet("Summary")
    sm.column_dimensions["A"].width = 42
    sm.column_dimensions["B"].width = 18
    sm.column_dimensions["C"].width = 18
    sm["A1"] = "Comparative summary"
    sm["A1"].font = Font(bold=True, size=14)
    sm["A3"] = summary_text or "(summary not generated)"
    sm["A3"].alignment = WRAP
    sm.merge_cells("A3:F3")
    sm.row_dimensions[3].height = max(120, 15 * (len(summary_text) // 110 + 2))
    sm["A4"] = "Summary text generated by the model from the counts below; check it against the table."
    sm["A4"].font = Font(italic=True, color="7F7F7F")

    r = 6
    for title, counter, unit in summary_counts(results):
        sm.cell(row=r, column=1, value=title).font = Font(bold=True, size=12)
        r += 1
        for c, h in enumerate(["Category", unit], 1):
            cell = sm.cell(row=r, column=c, value=h)
            cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BORDER
        r += 1
        for k, v in counter.most_common():
            sm.cell(row=r, column=1, value=k).border = BORDER
            sm.cell(row=r, column=2, value=v).border = BORDER
            r += 1
        r += 1

    # ---- Sheet 3: sources ---------------------------------------------------
    ss = wb.create_sheet("Sources")
    heads = ["No.", "Museum", "Project / Application", "Source title", "Source type",
             "URL", "URL appeared in search output?", "Link check"]
    ss.append(heads)
    style_header(ss, len(heads))
    for i, w in enumerate([6, 28, 30, 40, 26, 60, 18, 14], 1):
        ss.column_dimensions[get_column_letter(i)].width = w
    for n, res in enumerate(results, 1):
        for p in res["projects"]:
            for s in p["sources"]:
                ss.append([n, res["museum"], p["project_name"], s["title"], s["source_type"],
                           s["url"], "Yes" if s["in_research_output"] else "NO – check",
                           s["link_status"] or "not checked"])
                c = ss.cell(row=ss.max_row, column=6)
                c.hyperlink = s["url"]
                c.font = Font(color="0563C1", underline="single")
                for col in range(1, len(heads) + 1):
                    ss.cell(row=ss.max_row, column=col).alignment = WRAP

    wb.save(out)


def summary_counts(results):
    uses = Counter(r["uses_ai"] for r in results)
    types, areas, status, mode = Counter(), Counter(), Counter(), Counter()
    for r in results:
        types.update({t for p in r["projects"] for t in p["ai_types"]})   # per museum
        areas.update({a for p in r["projects"] for a in p["areas"]})      # per museum
        for p in r["projects"]:
            status[p["status"]] += 1
            mode[p["use_mode"]] += 1
    return [
        ("Museums by AI use", uses, "Museums"),
        ("AI types (number of museums using each)", types, "Museums"),
        ("Areas of application (number of museums)", areas, "Museums"),
        ("Project status (number of projects)", status, "Projects"),
        ("Direct use vs external collaboration (projects)", mode, "Projects"),
    ]


def make_summary(results, api_key) -> str:
    data = {title: dict(c.most_common()) for title, c, _ in summary_counts(results)}
    data["Projects"] = [
        {"museum": r["museum"], "project": p["project_name"], "ai_types": p["ai_types"],
         "areas": p["areas"], "status": p["status"], "use_mode": p["use_mode"]}
        for r in results for p in r["projects"]]
    payload = {
        "model": STRUCTURE_MODEL,
        "messages": [{"role": "user", "content": SUMMARY_PROMPT.format(
            n=len(results), data=json.dumps(data, ensure_ascii=False)[:60000])}],
        "reasoning_effort": "low", "temperature": 0.3, "max_completion_tokens": 2048,
    }
    try:
        return (groq_call(payload, api_key)["choices"][0]["message"].get("content") or "").strip()
    except Exception as e:
        print(f"Summary generation failed: {e}")
        return ""

# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def cache_path(cache_dir: Path, museum: str) -> Path:
    slug = re.sub(r"[^a-z0-9]+", "-", museum.lower()).strip("-")[:60]
    h = hashlib.md5(museum.encode()).hexdigest()[:6]
    return cache_dir / f"{slug}-{h}.json"


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input_museum_list", type=Path, help=".txt, .csv or .xlsx list of museums")
    ap.add_argument("--out", type=Path, default=Path("museums_AI_research.xlsx"))
    ap.add_argument("--cache", type=Path, default=Path("museum_ai_cache"))
    ap.add_argument("--start", type=int, default=2, help="first museum to research (1-based)")
    ap.add_argument("--limit", type=int, default=1, help="how many museums in this run (0 = all)")
    ap.add_argument("--effort", choices=["low", "medium", "high"], default="medium",
                    help="reasoning effort for research (higher = more searching, more tokens)")
    ap.add_argument("--check-links", action="store_true", help="test that every source URL loads")
    ap.add_argument("--redo", action="store_true", help="ignore cache and research again")
    ap.add_argument("--rebuild-only", action="store_true",
                    help="no new research: build the Excel from cached results")
    ap.add_argument("--no-summary", action="store_true", help="skip the model-written summary")
    args = ap.parse_args()

    api_key = os.environ.get("GROQ_API_KEY", "")
    if not api_key and not args.rebuild_only:
        sys.exit("Set the GROQ_API_KEY environment variable first.")

    museums = read_museums(args.input_museum_list)
    if not museums:
        sys.exit("No museums found in the input file.")
    args.cache.mkdir(exist_ok=True)
    print(f"{len(museums)} museums in list.")

    end = len(museums) if args.limit <= 0 else min(len(museums), args.start - 1 + args.limit)
    if not args.rebuild_only:
        for i in range(args.start - 1, end):
            museum, ctx = museums[i]
            cp = cache_path(args.cache, museum)
            if cp.exists() and not args.redo:
                print(f"[{i + 1}/{len(museums)}] {museum}: cached, skipping")
                continue
            print(f"[{i + 1}/{len(museums)}] {museum}: researching…")
            try:
                notes, tool_text = research_museum(
                    museum, f"Additional context: {ctx}" if ctx else "", api_key, args.effort)
                structured = structure_notes(museum, notes, api_key)
                result = clean_result(structured, museum, notes + "\n" + tool_text)
                if args.check_links:
                    check_links(result)
                result["_research_notes"] = notes
                cp.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
                print(f"    -> {result['uses_ai']}, {len(result['projects'])} project(s)")
            except Exception as e:
                print(f"    !! failed: {e} (rerun later to retry this museum)")
            time.sleep(PAUSE_BETWEEN_MUSEUMS)

    # Assemble every museum in list order; missing ones are marked, never dropped.
    results = []
    for museum, _ in museums:
        cp = cache_path(args.cache, museum)
        if cp.exists():
            results.append(json.loads(cp.read_text(encoding="utf-8")))
        else:
            results.append({"museum": museum, "input_name": museum,
                            "country_address": "Not researched yet",
                            "uses_ai": "Not verifiable (not yet researched)", "projects": []})
    pending = sum(1 for r in results if r["uses_ai"].startswith("Not verifiable (not yet"))

    summary = ""
    if not args.no_summary and api_key and pending == 0:
        print("Writing comparative summary…")
        summary = make_summary(results, api_key)
    elif pending:
        summary = (f"{pending} museum(s) not yet researched. Run the script again "
                   "(it resumes from the cache) to complete the list and generate the summary.")

    build_excel(results, args.out, summary)
    print(f"\nSaved {args.out}  ({len(results)} museums, {pending} still pending)")
    unverified = sum(1 for r in results for p in r["projects"] for s in p["sources"]
                     if not s["in_research_output"])
    if unverified:
        print(f"Note: {unverified} source URL(s) did not appear in the search output; "
              "they are flagged 'NO – check' in the Sources sheet.")


if __name__ == "__main__":
    main()