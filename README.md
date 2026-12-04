# Museum AI Use Research

Python scripts that research, museum by museum, whether each museum uses artificial intelligence. Each script searches the web with a language model, structures the findings, checks the cited sources, and writes everything to one Excel workbook.

Two implementations are included:

| Script | Model runs on | Search | Needs |
| --- | --- | --- | --- |
| `src/ai_use_in_museum_groq.py` | Groq cloud (`openai/gpt-oss-120b`) | Groq's built-in `browser_search` tool | Groq API key |
| `src/ai_use_in_museum_ollama.py` | Your machine, via Ollama (default `qwen3:8b`) | DuckDuckGo, Ollama web search, or a SearXNG instance | Ollama running locally |

## What it produces

Both scripts write an `.xlsx` file with three sheets:

- **AI in Museums**: one numbered entry per museum, with one row per AI project. Museum name, country/address and "Uses AI?" are merged across a museum's rows, so each museum is counted once. Each project keeps its own AI types, areas, purpose, use mode, status and sources.
- **Summary**: counts of museums by AI use, AI types, areas of application, project status, and direct use vs. external collaboration, plus a short comparative summary written by the model. Check the summary against the table.
- **Sources**: one row per source URL, with the source title, source type, whether the URL appeared in the search output, and an optional link check.

## How it works

For each museum:

1. **Research.** A model runs a web search loop and returns research notes with URLs.
   - *Groq version:* the model uses Groq's built-in `browser_search` tool on Groq's servers.
   - *Ollama version:* a local model has two tools, `web_search` and `fetch_page`. The script runs the tools on your machine and records every URL they actually returned or opened.
2. **Structuring.** A second call converts the notes into a fixed JSON structure.
   - *Groq version:* a call with no tools and JSON mode. Browser search cannot be combined with JSON output, so this has to be a separate step.
   - *Ollama version:* a structuring agent. Ollama enforces a Pydantic schema (`MuseumResult`) during generation, and Pydantic validates the result.
3. **Checks.** Each source URL is compared with the URLs that appeared in the research output. With `--check-links`, each URL is also requested to confirm that it loads. In the Ollama version, a URL counts as verified only if a tool actually returned or opened it, so links the model invented are flagged.

Results are cached per museum in a folder, so you can stop and restart at any time. Museums that are already cached are not researched again.

The prompts are strict: the model is told to use only reliable sources (official museum sites, reports, academic publications, and so on), not to infer AI use without evidence, and to give the full URL of the page supporting each claim.

## Requirements

- Python 3.9 or later
- Common packages:

  ```bash
  pip install requests openpyxl
  ```

### Groq version

1. A Groq API key.
2. Set the key:

   ```bash
   # macOS / Linux
   export GROQ_API_KEY="gsk_..."

   # Windows (Command Prompt)
   set GROQ_API_KEY=gsk_...
   ```

### Ollama version

1. Install and start Ollama: https://ollama.com. Fetched web pages are long, so give the model a larger context window:

   ```bash
   OLLAMA_CONTEXT_LENGTH=32768 ollama serve
   ```

   Windows PowerShell: `$env:OLLAMA_CONTEXT_LENGTH=32768; ollama serve`

2. Pull a model that is good at tool calling:

   ```bash
   ollama pull qwen3:8b       # ~5 GB, laptop with 16 GB RAM
   ollama pull qwen3:14b      # better, needs ~10 GB VRAM/RAM
   ollama pull gpt-oss:20b    # same model family as the Groq version, ~14 GB
   ```

3. Install the extra packages:

   ```bash
   pip install "pydantic-ai-slim[openai]" requests openpyxl beautifulsoup4 ddgs pypdf
   ```

4. Choose a search back-end with `--search`:
   - `ddg` (default): DuckDuckGo through the `ddgs` package. Free, no key. It can be rate-limited if you search a lot.
   - `ollama`: Ollama's web search API. Needs `OLLAMA_API_KEY` (free account on ollama.com). Searches go through Ollama's cloud.
   - `searxng`: your own SearXNG instance, e.g. `--searxng-url http://localhost:8888`. JSON output must be enabled in its settings.

## Input list

Both scripts accept three input formats:

| Format | Layout |
| --- | --- |
| `.txt` | One museum per line. Add a city or country after a comma if helpful. Lines starting with `#` are ignored. |
| `.csv` / `.xlsx` | A column named `Museum` (or the first column). Optional `City`, `Country`, `Location`, `Address` and `Website` columns are passed to the model to tell museums with similar names apart. |

## Usage

Run the scripts from the `src/` folder, or give the full path to the script.

### Groq version

```bash
# Research the museums in an Excel list
python ai_use_in_museum_groq.py museums.xlsx

# CSV input with a custom output file
python ai_use_in_museum_groq.py museums.csv --out results.xlsx

# Work in batches: museums 1-10 now, more later
python ai_use_in_museum_groq.py museums.txt --start 1 --limit 10

# Also test that every source link loads
python ai_use_in_museum_groq.py museums.xlsx --check-links

# Rebuild the Excel file from cached results, without new research
python ai_use_in_museum_groq.py museums.xlsx --rebuild-only
```

| Option | Default | Description |
| --- | --- | --- |
| `--out PATH` | `museums_AI_research.xlsx` | Output workbook. |
| `--cache PATH` | `museum_ai_cache` | Folder for per-museum cached results. |
| `--start N` | `2` | First museum to research (1-based). |
| `--limit N` | `1` | Number of museums to research in this run. `0` means all. |
| `--effort` | `medium` | Reasoning effort for the research step: `low`, `medium` or `high`. Higher means more searching and more tokens. |
| `--check-links` | off | Request each source URL and record its status. |
| `--redo` | off | Ignore the cache and research again. |
| `--rebuild-only` | off | Make no API calls; build the Excel file from the cache. |
| `--no-summary` | off | Skip the model-written summary. |

### Ollama version

```bash
# Research every museum in an Excel list
python ai_use_in_museum_ollama.py museums.xlsx

# Larger model, first 5 museums
python ai_use_in_museum_ollama.py museums.xlsx --model qwen3:14b --start 1 --limit 5

# CSV input, using Ollama's web search, with link checks
python ai_use_in_museum_ollama.py museums.csv --search ollama --check-links

# Rebuild the Excel file from cached results, without new research
python ai_use_in_museum_ollama.py museums.xlsx --rebuild-only
```

| Option | Default | Description |
| --- | --- | --- |
| `--out PATH` | `museums_AI_research_ollama.xlsx` | Output workbook. |
| `--cache PATH` | `museum_ai_cache_ollama` | Folder for per-museum cached results. |
| `--model NAME` | `qwen3:8b` | Ollama model name. |
| `--ollama-url URL` | `OLLAMA_BASE_URL` or local Ollama | Ollama server address. |
| `--search` | `ddg` | Search back-end: `ddg`, `ollama` or `searxng`. |
| `--searxng-url URL` | `http://localhost:8888` | SearXNG address, used with `--search searxng`. |
| `--max-searches N` | `8` | Web searches per museum. |
| `--max-fetches N` | `8` | Pages opened per museum. |
| `--max-steps N` | `30` | Model calls per museum (safety cap). |
| `--start N` | `1` | First museum to research (1-based). |
| `--limit N` | `0` (all) | Number of museums to research in this run. |
| `--check-links` | off | Request each source URL and record its status. |
| `--redo` | off | Ignore the cache and research again. |
| `--rebuild-only` | off | Make no API calls; build the Excel file from the cache. |
| `--no-summary` | off | Skip the model-written summary. |

## Notes on the output

- A museum with no verifiable evidence of AI use is still listed, marked as "No documented use" or "Not verifiable", with the note "No sources documenting AI use found".
- A museum that fails to research is marked "Not verifiable (not yet researched)". Rerun the script to retry it.
- Projects with no source URL are dropped, because they cannot be verified.
- Source URLs that did not appear in the search output are flagged **NO – check** in the Sources sheet. Review these by hand.
- Excel cells can hold only one clickable link, so the main table lists every URL as text and links only the first one. The Sources sheet has one clickable link per row.

## Project structure

```
museum_database_curation/
├── .vscode/
│   ├── extensions.json
│   └── settings.json                    # VS Code Python environment settings
├── sample/
│   └── Museum_Consolidated_Database_TheNetherlands.xlsx
├── src/
│   ├── ai_use_in_museum_groq.py         # Research script, Groq version
│   ├── ai_use_in_museum_ollama.py       # Research script, local Ollama version
│   └── nebula_test.ipynb
├── .gitignore
└── README.md
```

Cache folders and output workbooks are created when you run the scripts. They are not part of the repository.

## Limitations

- Results depend on what the model finds on the web. The Sources sheet and the link check help you verify them, but a person should still review the findings before they are used.
- The model-written summary is generated from the counts in the workbook. Check it against the table.
- The scripts make one or more model or search calls per museum and pause between museums to stay within rate limits, so large lists take a while.
- The Groq version depends on a cloud service and on Groq's rate limits. The Ollama version runs locally, but it is slower on machines without a good GPU, and small local models may make more mistakes in their notes.
