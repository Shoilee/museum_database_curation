#!/usr/bin/env python3

from __future__ import annotations

import argparse
import io
import json
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

import requests
from pydantic import BaseModel, Field

try:
    from pydantic_ai import Agent, RunContext
    from pydantic_ai.exceptions import UsageLimitExceeded
    from pydantic_ai.models.ollama import OllamaModel
    from pydantic_ai.output import NativeOutput
    from pydantic_ai.providers.ollama import OllamaProvider
    from pydantic_ai.usage import UsageLimits
except ImportError:
    sys.exit('Install Pydantic AI first:  pip install "pydantic-ai-slim[openai]"')

# Shared parts: categories, prompts, checks and Excel layout.
try:
    import museum_shared as shared
except ImportError:
    sys.exit("Put museum_shared.py in the same folder as this script.")

# --------------------------------------------------------------------------
# Output schema (validated by Pydantic)
# --------------------------------------------------------------------------
AIType = Literal[tuple(shared.AI_TYPES)]
Area = Literal[tuple(shared.AREAS)]
Status = Literal[tuple(shared.STATUSES)]
UseMode = Literal[tuple(shared.USE_MODES)]
SourceType = Literal[tuple(shared.SOURCE_TYPES)]


class Source(BaseModel):
    url: str = Field(description="Full URL copied exactly from the notes")
    title: str = Field(default="", description="Page or document title")
    source_type: SourceType


class Project(BaseModel):
    project_name: str
    ai_types: list[AIType]
    ai_type_detail: str = Field(
        description="Specific technology as described in sources, "
                    "or 'Technology not specified in sources'")
    areas: list[Area]
    activities_purposes: str = Field(description="What the AI is used for, 1-3 sentences")
    use_mode: UseMode
    partners: str = Field(default="", description="External partners, or empty")
    status: Status
    status_detail: str = Field(default="", description="Dates or extra status info")
    sources: list[Source]


class MuseumResult(BaseModel):
    museum: str = Field(description="Official museum name")
    country_address: str = Field(description="Country – full postal address, or 'Not found'")
    uses_ai: Literal["Confirmed use", "No documented use", "Not verifiable"]
    projects: list[Project] = Field(
        default_factory=list,
        description="Empty unless uses_ai is 'Yes'. Each project needs at least one source.")

# --------------------------------------------------------------------------
# Tools (run on local machine)
# --------------------------------------------------------------------------
UA = {"User-Agent": "Mozilla/5.0 (museum-ai-research; academic use)"}
PAGE_CHARS = 6000          # how much of each page the model sees (keeps context small)


@dataclass
class ResearchState:
    search_backend: str
    searxng_url: str
    max_searches: int
    max_fetches: int
    searches: int = 0
    fetches: int = 0
    seen_urls: set[str] = field(default_factory=set)   # URLs that tools returned/opened
    log: list[str] = field(default_factory=list)


def _search(state: ResearchState, query: str, n: int = 8) -> list[dict]:
    if state.search_backend == "ollama":
        key = os.environ.get("OLLAMA_API_KEY", "")
        r = requests.post("https://ollama.com/api/web_search",
                          headers={"Authorization": f"Bearer {key}"},
                          json={"query": query, "max_results": n}, timeout=60)
        r.raise_for_status()
        return [{"title": x.get("title", ""), "url": x.get("url", ""),
                 "snippet": (x.get("content") or "")[:400]}
                for x in r.json().get("results", [])]
    if state.search_backend == "searxng":
        r = requests.get(state.searxng_url.rstrip("/") + "/search",
                         params={"q": query, "format": "json"}, headers=UA, timeout=60)
        r.raise_for_status()
        return [{"title": x.get("title", ""), "url": x.get("url", ""),
                 "snippet": (x.get("content") or "")[:400]}
                for x in r.json().get("results", [])[:n]]
    # default: DuckDuckGo
    try:
        from ddgs import DDGS
    except ImportError:
        from duckduckgo_search import DDGS          # older package name
    hits = DDGS().text(query, max_results=n) or []
    return [{"title": h.get("title", ""), "url": h.get("href", ""),
             "snippet": (h.get("body") or "")[:400]} for h in hits]


def _page_text(url: str) -> tuple[str, str]:
    """Returns (title, text) of a web page or PDF."""
    r = requests.get(url, headers=UA, timeout=40, allow_redirects=True)
    r.raise_for_status()
    ctype = r.headers.get("content-type", "").lower()
    if "pdf" in ctype or url.lower().endswith(".pdf"):
        try:
            from pypdf import PdfReader
            reader = PdfReader(io.BytesIO(r.content))
            text = "\n".join((p.extract_text() or "") for p in reader.pages[:15])
            title = (reader.metadata.title if reader.metadata else "") or "PDF document"
            return title, text
        except Exception:
            return "PDF document", "(PDF text could not be extracted)"
    html = r.text
    try:
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "html.parser")
        for tag in soup(["script", "style", "nav", "footer", "header", "form", "noscript", "svg"]):
            tag.decompose()
        title = soup.title.get_text(strip=True) if soup.title else ""
        text = soup.get_text("\n", strip=True)
    except ImportError:
        m = re.search(r"<title[^>]*>(.*?)</title>", html, re.S | re.I)
        title = m.group(1).strip() if m else ""
        text = re.sub(r"<script.*?</script>|<style.*?</style>", " ", html, flags=re.S | re.I)
        text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"\n{2,}", "\n", re.sub(r"[ \t]+", " ", text))
    return title, text


# --------------------------------------------------------------------------
# RESEARCH AGENT: uses the tools to gather information and write research notes
# --------------------------------------------------------------------------

SYSTEM_PROMPT = """You are a careful research assistant. You have two tools:
- web_search(query): returns search results (title, url, snippet).
- fetch_page(url): returns the text of a web page or PDF.
Work step by step: search, open the most authoritative pages (official museum pages first), and search again with different terms (also in the museum's own language) when needed.
Only report facts you have actually read in tool results, and only cite URLs that the tools returned. Never make up URLs.
When you have enough evidence, or when the tools tell you the budget is used up, stop calling tools and write your research notes."""


def _settings(temperature):
    # Some Claude models (e.g. claude-haiku-5-5, claude-sonnet-5-5) reject a temperature
    # setting, so callers pass None to leave it out.
    return {} if temperature is None else {"temperature": temperature}


def build_research_agent(model, temperature=0.2) -> Agent:
    agent = Agent(model, deps_type=ResearchState, instructions=SYSTEM_PROMPT,
                  model_settings=_settings(temperature))

    @agent.tool
    def web_search(ctx: RunContext[ResearchState], query: str) -> str:
        """Search the web. Returns a list of results with title, url and snippet."""
        st = ctx.deps
        if st.searches >= st.max_searches:
            return "Search budget used up. Write your research notes now."
        st.searches += 1
        st.log.append(f"search: {query}")
        try:
            hits = _search(st, query)
        except Exception as e:
            return f"Search failed ({e}). Try a different query."
        for h in hits:
            if h["url"]:
                st.seen_urls.add(h["url"])
        if not hits:
            return "No results. Try different wording."
        return "\n\n".join(f"[{i}] {h['title']}\nURL: {h['url']}\n{h['snippet']}"
                           for i, h in enumerate(hits, 1))

    @agent.tool
    def fetch_page(ctx: RunContext[ResearchState], url: str) -> str:
        """Open a web page or PDF and return its title and main text."""
        st = ctx.deps
        if st.fetches >= st.max_fetches:
            return "Page budget used up. Write your research notes now."
        st.fetches += 1
        st.log.append(f"fetch: {url}")
        try:
            title, text = _page_text(url)
        except Exception as e:
            return f"Could not open {url} ({e})."
        st.seen_urls.add(url)
        snippet = text[:PAGE_CHARS]
        more = "\n[... page truncated ...]" if len(text) > PAGE_CHARS else ""
        return f"TITLE: {title}\nURL: {url}\n\n{snippet}{more}"

    return agent

# --------------------------------------------------------------------------
# STRUCTURE AGENT: converts research notes into the requested JSON schema
# --------------------------------------------------------------------------

def build_structure_agent(model, temperature=0) -> Agent:
    return Agent(
        model,
        output_type=NativeOutput(MuseumResult),
        instructions=("Convert research notes into the requested JSON. Use ONLY information "
                      "present in the notes. Do not add projects, technologies or URLs that "
                      "are not in the notes; copy URLs exactly. Keep the museum name exactly "
                      "as given after 'Museum:'. If uses_ai is not 'Yes', "
                      "projects must be empty. Drop any project without a source URL."),
        model_settings=_settings(temperature),
        retries=2,
    )


def build_summary_agent(model, temperature=0.3) -> Agent:
    return Agent(model, model_settings=_settings(temperature))

# --------------------------------------------------------------------------
# Per-museum pipeline
# --------------------------------------------------------------------------
def research_one(museum, ctx, research_agent, structure_agent, args) -> dict:
    t0 = time.perf_counter()
    tokens = {"input_tokens": 0, "output_tokens": 0, "model_requests": 0}

    def add_usage(run):
        usage = run.usage
        if not hasattr(usage, "input_tokens") and callable(usage):   # older pydantic-ai
            usage = usage()
        inp, out, reqs = shared.usage_counts(usage)
        tokens["input_tokens"] += inp
        tokens["output_tokens"] += out
        tokens["model_requests"] += reqs

    state = ResearchState(args.search, args.searxng_url, args.max_searches, args.max_fetches)
    prompt = shared.RESEARCH_PROMPT.format(
        museum=museum, context=f"Additional context: {ctx}" if ctx else "")
    try:
        run = research_agent.run_sync(prompt, deps=state,
                                      usage_limits=UsageLimits(request_limit=args.max_steps))
        add_usage(run)
        notes = run.output
    except UsageLimitExceeded:
        # Too many steps: ask for notes without further tool use.
        run = research_agent.run_sync(
            prompt + "\n\nYou have no tool budget left. Write your research notes now "
                     "from what you know from this session; if you have no evidence, "
                     "say so.",
            deps=ResearchState(args.search, args.searxng_url, 0, 0))
        add_usage(run)
        notes = run.output
    print(f"    {state.searches} searches, {state.fetches} pages opened")

    structured_run = structure_agent.run_sync(
        f"Museum: {museum}\n\nRESEARCH NOTES\n<<<\n{notes}\n>>>")
    add_usage(structured_run)
    structured = structured_run.output

    # Verify against URLs the tools really returned, not the model's own text.
    result = shared.clean_result(structured.model_dump(), museum, "\n".join(state.seen_urls),
                                 shared.input_address(ctx))
    if args.check_links:
        shared.check_links(result)
    result["_research_notes"] = notes
    result["_tool_log"] = state.log
    result["_stats"] = {
        "seconds": round(time.perf_counter() - t0, 1),
        **tokens,
        "total_tokens": tokens["input_tokens"] + tokens["output_tokens"],
        "searches": state.searches,
        "fetches": state.fetches,
    }
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("museum_list", type=Path, help=".txt, .csv or .xlsx list of museums")
    ap.add_argument("--out", type=Path, default=Path("museums_AI_research_ollama.xlsx"))
    ap.add_argument("--cache", type=Path, default=Path("museum_ai_cache_ollama"))
    ap.add_argument("--model", default="qwen3:8b", help="Ollama model name (default qwen3:8b)")
    ap.add_argument("--ollama-url", default=os.environ.get("OLLAMA_BASE_URL",
                                                           "http://localhost:11434/v1"))
    ap.add_argument("--search", choices=["ddg", "ollama", "searxng"], default="ddg")
    ap.add_argument("--searxng-url", default="http://localhost:8888")
    ap.add_argument("--max-searches", type=int, default=8, help="web searches per museum")
    ap.add_argument("--max-fetches", type=int, default=8, help="pages opened per museum")
    ap.add_argument("--max-steps", type=int, default=30, help="model calls per museum (safety cap)")
    ap.add_argument("--start", type=int, default=1, help="first museum to research (1-based)")
    ap.add_argument("--limit", type=int, default=0, help="how many museums in this run (0 = all)")
    ap.add_argument("--check-links", action="store_true", help="test that every source URL loads")
    ap.add_argument("--redo", action="store_true", help="ignore cache and research again")
    ap.add_argument("--rebuild-only", action="store_true",
                    help="no new research: build the Excel from cached results")
    ap.add_argument("--no-summary", action="store_true")
    args = ap.parse_args()

    if args.search == "ollama" and not os.environ.get("OLLAMA_API_KEY"):
        sys.exit("--search ollama needs the OLLAMA_API_KEY environment variable.")

    museums = shared.read_museums(args.museum_list)
    if not museums:
        sys.exit("No museums found in the input file.")
    args.cache.mkdir(exist_ok=True)
    print(f"{len(museums)} museums in list. Model: {args.model}, search: {args.search}")

    model = OllamaModel(args.model, provider=OllamaProvider(base_url=args.ollama_url))
    research_agent = build_research_agent(model)
    structure_agent = build_structure_agent(model)

    end = len(museums) if args.limit <= 0 else min(len(museums), args.start - 1 + args.limit)
    if not args.rebuild_only:
        for i in range(args.start - 1, end):
            museum, ctx = museums[i]
            cp = shared.cache_path(args.cache, museum)
            if cp.exists() and not args.redo:
                print(f"[{i + 1}/{len(museums)}] {museum}: cached, skipping")
                continue
            print(f"[{i + 1}/{len(museums)}] {museum}: researching…")
            try:
                result = research_one(museum, ctx, research_agent, structure_agent, args)
                cp.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
                s = result["_stats"]
                print(f"    -> {result['uses_ai']}, {len(result['projects'])} project(s) "
                      f"in {s['seconds']:.0f}s, {s['total_tokens']:,} tokens "
                      f"({s['input_tokens']:,} in / {s['output_tokens']:,} out)")
            except Exception as e:
                print(f"    !! failed: {type(e).__name__}: {e} (rerun later to retry)")

    results = []
    for museum, _ in museums:
        cp = shared.cache_path(args.cache, museum)
        if cp.exists():
            results.append(json.loads(cp.read_text(encoding="utf-8")))
        else:
            results.append({"museum": museum, "input_name": museum,
                            "country_address": "Not researched yet",
                            "uses_ai": "Not verifiable (not yet researched)", "projects": []})
    pending = sum(1 for r in results if r["uses_ai"].startswith("Not verifiable (not yet"))

    summary = ""
    if pending:
        summary = (f"{pending} museum(s) not yet researched. Run the script again "
                   "(it resumes from the cache) to complete the list and generate the summary.")
    elif not args.no_summary:
        print("Writing comparative summary…")
        data = {t: dict(c.most_common()) for t, c, _ in shared.summary_counts(results)}
        data["Projects"] = [
            {"museum": r["museum"], "project": p["project_name"], "ai_types": p["ai_types"],
             "areas": p["areas"], "status": p["status"], "use_mode": p["use_mode"]}
            for r in results for p in r["projects"]]
        try:
            summary = build_summary_agent(model).run_sync(shared.SUMMARY_PROMPT.format(
                n=len(results), data=json.dumps(data, ensure_ascii=False)[:20000])).output
            summary = re.sub(r"<think>.*?</think>", "", summary, flags=re.S).strip()
        except Exception as e:
            print(f"Summary generation failed: {e}")

    shared.build_excel(results, args.out, summary)
    print(f"\nSaved {args.out}  ({len(results)} museums, {pending} still pending)")
    stats_csv = shared.write_stats_csv(results, args.out)
    if stats_csv:
        print(f"Saved per-museum time and token stats: {stats_csv}")
    unverified = sum(1 for r in results for p in r["projects"] for s in p["sources"]
                     if not s["in_research_output"])
    if unverified:
        print(f"Note: {unverified} source URL(s) were never returned by the search/fetch tools; "
              "they are flagged 'NO – check' in the Sources sheet.")


if __name__ == "__main__":
    main()
