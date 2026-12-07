"""
museum_shared.py
----------------
Shared parts of the museum AI research script: category lists, prompts,
output validation, input reading and Excel output.
"""
from __future__ import annotations

import csv
import hashlib
import re
from collections import Counter
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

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
- The museum name and address come from the input list (MUSEUM and the additional context above). Use them exactly as given, do not replace them with other names or addresses. Only if no address is given there, find the country and full postal address on the museum's official website.

OUTPUT
Write structured research notes: first the country and address (from the input list, or from the official website if none is given), then one section per AI project with all the fields above and the full URLs of its sources (with a note on what type of source each is). End with a line "CONCLUSION: Confirmed use / No documented use / Not verifiable".
"""

STRUCTURE_PROMPT = """Convert the research notes below into JSON. Use ONLY information present in the notes. Do not add projects, technologies or URLs that are not in the notes. Copy URLs exactly.

Museum: {museum}

RESEARCH NOTES
<<<
{notes}
>>>

Return a single JSON object with exactly this structure:
{{
  "museum": "{museum}",
  "country_address": "the address given in the input list if there is one, otherwise Country – full postal address from the notes (or 'Not found')",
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
Rules: if uses_ai is not "Confirmed use", "projects" must be []. Every project must have at least one source URL taken from the notes; drop any project that has none.
"""

SUMMARY_PROMPT = """Below are aggregated results of a study on the use of AI in {n} museums.
Write a brief comparative summary in English (about 200–300 words, plain paragraphs, no bullet points) of the main AI technologies and areas of application identified, the balance between direct use and external collaborations, and the maturity of projects (operational vs experimental). Use only the data provided; do not add examples that are not in the data.

DATA
{data}
"""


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


def parse_context(ctx: str) -> dict:
    """'City: X; Country: Y; Address: Z' -> {'city': 'X', 'country': 'Y', 'address': 'Z'}."""
    out = {}
    for part in (ctx or "").split("; "):
        if ": " in part:
            key, value = part.split(": ", 1)
            out[key.strip().lower()] = value.strip()
    return out


def input_address(ctx: str) -> str:
    """'Country – address' from the input list, or '' when the list has no address."""
    d = parse_context(ctx)
    address = d.get("address", "")
    if not address:
        return ""
    country = d.get("country", "")
    return f"{country} – {address}" if country else address


def clean_result(res: dict, museum: str, research_text: str, address: str = "") -> dict:
    """The museum name is always the one from the input list. The address is the input
    address when the list has one; otherwise the address found by the model."""
    seen = {norm_url(u) for u in URL_RE.findall(research_text)}
    out = {
        "museum": museum,
        "input_name": museum,
        "country_address": address or res.get("country_address") or "Not found",
        "uses_ai": pick(res.get("uses_ai"), ["Confirmed use", "No documented use", "Not verifiable"],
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
    if out["uses_ai"] == "Confirmed use" and not out["projects"]:
        out["uses_ai"] = "Not verifiable"
    if out["uses_ai"] != "Confirmed use":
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



def cache_path(cache_dir: Path, museum: str) -> Path:
    slug = re.sub(r"[^a-z0-9]+", "-", museum.lower()).strip("-")[:60]
    h = hashlib.md5(museum.encode()).hexdigest()[:6]
    return cache_dir / f"{slug}-{h}.json"


# --------------------------------------------------------------------------
# Time and token statistics (used by the scripts that call an LLM)
# --------------------------------------------------------------------------
def usage_counts(usage) -> tuple[int, int, int]:
    """(input_tokens, output_tokens, model_requests) from a pydantic-ai usage object."""
    inp = getattr(usage, "input_tokens", None)
    if inp is None:                       # older pydantic-ai versions
        inp = getattr(usage, "request_tokens", 0)
    out = getattr(usage, "output_tokens", None)
    if out is None:
        out = getattr(usage, "response_tokens", 0)
    return int(inp or 0), int(out or 0), int(getattr(usage, "requests", 0) or 0)


def write_stats_csv(results, out_path: Path) -> Path | None:
    """One row per researched museum: time and token use (from the cache files)."""
    rows = [(r["museum"], r["_stats"]) for r in results if "_stats" in r]
    if not rows:
        return None
    csv_path = out_path.with_name(out_path.stem + "_stats.csv")
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["museum", "seconds", "input_tokens", "output_tokens", "total_tokens",
                    "model_requests", "searches", "fetches"])
        for name, s in rows:
            w.writerow([name, s["seconds"], s["input_tokens"], s["output_tokens"],
                        s["total_tokens"], s["model_requests"], s["searches"], s["fetches"]])
    return csv_path


