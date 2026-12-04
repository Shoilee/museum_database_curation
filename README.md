# Museum AI Use Research

A Python script that researches, museum by museum, whether each museum uses artificial intelligence. It runs a local language model through [Ollama](https://ollama.com), searches the web, structures the findings, checks the cited sources, and writes everything to one Excel workbook.

## What it produces

The output is an `.xlsx` file with three sheets:

- **AI in Museums**: one numbered entry per museum, with one row per AI project. Museum name, country/address and "Uses AI?" are merged across a museum's rows, so each museum is counted once. Each project keeps its own AI types, areas, purpose, use mode, status and sources.
- **Summary**: counts of museums by AI use, AI types, areas of application, project status, and direct use vs. external collaboration, plus a short comparative summary written by the model. Check the summary against the table.
- **Sources**: one row per source URL, with the source title, source type, whether the URL appeared in the search output, and an optional link check.

## How it works

For each museum:

1. **Research.** A local model gets two tools, `web_search` and `fetch_page`. Pydantic AI runs the loop: the model calls tools, the script runs them on your machine and sends the results back, until the model writes its research notes. The script records every URL the tools actually returned or opened.
2. **Structuring.** A second agent turns the notes into a Pydantic model (`MuseumResult`). Ollama enforces the JSON schema during generation, and Pydantic validates the result.
3. **Checks.** A source URL counts as verified only if a tool actually returned or opened it, so links the model made up are flagged. `--check-links` also tests that each link loads.

Each museum's result is saved to a cache folder, so you can stop and restart at any time. Museums that are already cached are not researched again.

The prompts are strict: the model is told to use only reliable sources (official museum sites, reports, academic publications, and so on), not to infer AI use without evidence, and to give the full URL of the page supporting each claim.

## Requirements

1. **Ollama** installed and running: https://ollama.com

   Fetched web pages are long, so give the model a larger context window:

   ```bash
   OLLAMA_CONTEXT_LENGTH=32768 ollama serve
   ```

   Windows PowerShell: `$env:OLLAMA_CONTEXT_LENGTH=32768; ollama serve`

2. **A model that is good at tool calling**, for example:

   ```bash
   ollama pull qwen3:8b       # ~5 GB, laptop with 16 GB RAM
   ollama pull qwen3:14b      # better, needs ~10 GB VRAM/RAM
   ollama pull gpt-oss:20b    # ~14 GB
   ```

3. **Python packages** (Python 3.9 or later):

   ```bash
   pip install "pydantic-ai-slim[openai]" requests openpyxl beautifulsoup4 ddgs pypdf
   ```

### Web search back-ends (`--search`)

- `ddg` (default): DuckDuckGo through the `ddgs` package. Free, no key. It can be rate-limited if you search a lot.
- `ollama`: Ollama's web search API. Needs `OLLAMA_API_KEY` (free account on ollama.com). Searches go through Ollama's cloud.
- `searxng`: your own SearXNG instance, e.g. `--searxng-url http://localhost:8888` (JSON output must be enabled in its settings).

## Input list

The script accepts three input formats:

| Format | Layout |
| --- | --- |
| `.txt` | One museum per line. Add a city or country after a comma if helpful. Lines starting with `#` are ignored. |
| `.csv` / `.xlsx` | A column named `Museum` (or the first column). Optional `City`, `Country`, `Location`, `Address` and `Website` columns are passed to the model to tell museums with similar names apart. |

## Usage

Run the script from the `src/` folder, or give it the full path to the script.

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

### Options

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
│   ├── ai_use_in_museum_ollama.py       # Research script (Ollama)
│   ├── museum_shared.py                 # Categories, prompts, validation, input and Excel output
│   └── nebula_test.ipynb
├── .gitignore
└── README.md
```

Cache folders and output workbooks are created when you run the script. They are not part of the repository.

## Limitations

- Results depend on what the model finds on the web. The Sources sheet and the link check help you verify them, but a person should still review the findings before they are used.
- The model-written summary is generated from the counts in the workbook. Check it against the table.
- Small local models may make more mistakes in their notes than larger ones. Running on a machine without a good GPU is slow.
- Each museum makes several model and search calls, so large lists take a while.
