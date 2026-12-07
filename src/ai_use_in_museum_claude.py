#!/usr/bin/env python3
"""Same experiment as ai_use_in_museum_ollama.py, but the model is a Claude model
called through the Anthropic API (needs the ANTHROPIC_API_KEY environment variable).

The research agent, structure agent, tools, per-museum pipeline and stats are the
same code as the Ollama script; only the model changes.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

try:
    from pydantic_ai.models.anthropic import AnthropicModel
    from pydantic_ai.providers.anthropic import AnthropicProvider
except ImportError:
    sys.exit('Install the Anthropic extra first:  pip install "pydantic-ai-slim[anthropic]"')

try:
    import museum_shared as shared
    import ai_use_in_museum_ollama as pipeline     # agents, tools and per-museum pipeline
except ImportError:
    sys.exit("Put museum_shared.py and ai_use_in_museum_ollama.py in the same folder as this script.")


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("museum_list", type=Path, help=".txt, .csv or .xlsx list of museums")
    ap.add_argument("--out", type=Path, default=Path("museums_AI_research_claude.xlsx"))
    ap.add_argument("--cache", type=Path, default=Path("museum_ai_cache_claude"))
    ap.add_argument("--model", default="claude-haiku-5-5",
                    help="Claude model ID (default claude-haiku-5-5)")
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

    if not os.environ.get("ANTHROPIC_API_KEY"):
        sys.exit("Set the ANTHROPIC_API_KEY environment variable first.")
    if args.search == "ollama" and not os.environ.get("OLLAMA_API_KEY"):
        sys.exit("--search ollama needs the OLLAMA_API_KEY environment variable.")

    museums = shared.read_museums(args.museum_list)
    if not museums:
        sys.exit("No museums found in the input file.")
    args.cache.mkdir(exist_ok=True)
    print(f"{len(museums)} museums in list. Model: {args.model}, search: {args.search}")

    model = AnthropicModel(args.model, provider=AnthropicProvider())
    research_agent = pipeline.build_research_agent(model, temperature=None)
    structure_agent = pipeline.build_structure_agent(model, temperature=None)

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
                result = pipeline.research_one(museum, ctx, research_agent, structure_agent, args)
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
            summary = pipeline.build_summary_agent(model, temperature=None).run_sync(shared.SUMMARY_PROMPT.format(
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
