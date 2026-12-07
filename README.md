# Museum AI Use Research

Python scripts that research, museum by museum, whether each museum uses artificial intelligence. Each script runs a language model with two web tools (search and page reading), structures the findings, checks the cited sources, and writes the results to one Excel workbook plus a statistics file.

Two scripts run the same research procedure with different models:

- `ai_use_in_museum_ollama.py`: a local model through [Ollama](https://ollama.com).
- `ai_use_in_museum_claude.py`: a Claude model through the Anthropic API.

Both scripts share their prompts, validation and Excel layout in `src/museum_shared.py`, so the two runs produce records in the same format.

## What it produces

For a run named `<out>.xlsx` the scripts write two files:

- **`<out>.xlsx`**, with three sheets:
  - **AI in Museums**: one numbered entry per museum, with one row per AI project. Museum name, country/address and "Uses AI?" are merged across a museum's rows, so each museum is counted once. Each project keeps its own AI types, areas, purpose, use mode, status and sources.
  - **Summary**: counts of museums by AI use, AI types, areas of application, project status, and direct use vs. external collaboration, plus a short comparative summary written by the model. Check the summary against the table.
  - **Sources**: one row per source URL, with the source title, source type, whether the URL appeared in the search output, and an optional link check.
- **`<out>_stats.csv`**: one row per museum with the research time in seconds, input, output and total tokens, model requests, searches and pages opened.

The "Uses AI?" column has three values: **Confirmed use**, **No documented use**, or **Not verifiable**.

## How it works

For each museum:

1. **Research.** The model gets two tools, `web_search` and `fetch_page`. Pydantic AI runs the loop: the model calls tools, the script runs them on your machine and sends the results back, until the model writes its research notes. The script records every URL the tools actually returned or opened.
2. **Structuring.** A second agent turns the notes into a structured record (`MuseumResult`), which Pydantic validates against the allowed values.
3. **Checks.** A source URL counts as verified only if a tool actually returned or opened it. Projects without a source are dropped. `--check-links` also tests that each link loads.
4. **Statistics.** Time, tokens, model requests, searches and pages opened are recorded for each museum.

Each museum's result is saved to a cache folder, so you can stop and restart at any time. Cached museums are not researched again unless you pass `--redo`.

The prompts ask the model to use only reliable sources (official museum sites, reports, academic publications, and so on), not to infer AI use without evidence, and to give the full URL of the page supporting each claim.

## Requirements

Install the Python packages for the script you want to run (Python 3.9 or later). Both scripts need the common packages:

```bash
pip install requests openpyxl beautifulsoup4 ddgs pypdf "pydantic-ai-slim[openai]"
```

For the Claude script, install the Anthropic extra instead of (or in addition to) the OpenAI extra:

```bash
pip install "pydantic-ai-slim[anthropic]"
```

### Ollama script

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

### Claude script

Set your Anthropic API key in the environment before running the script:

```bash
export ANTHROPIC_API_KEY=your-key
```

The default model is `claude-haiku-5-5`. Use `--model claude-sonnet-5-5` for a larger model. The API is billed per token; the statistics file shows the tokens used for each museum.

### Web search back-ends (`--search`)

Both scripts accept the same search options:

- `ddg` (default): DuckDuckGo through the `ddgs` package. Free, no key. It can be rate-limited if you search a lot.
- `ollama`: Ollama's web search API. Needs `OLLAMA_API_KEY` (free account on ollama.com). Searches go through Ollama's cloud.
- `searxng`: your own SearXNG instance, e.g. `--searxng-url http://localhost:8888` (JSON output must be enabled in its settings).

## Input list

The scripts accept three input formats:

| Format | Layout |
| --- | --- |
| `.txt` | One museum per line. Lines starting with `#` are ignored. |
| `.csv` / `.xlsx` | A column named `Museum` or `Name` (or the first column). Optional `City`, `Country`, `Location`, `Address` and `Website` columns are passed to the model to tell museums with similar names apart. |

If the list has an `Address` column, the record's country and address are built from that column (`Country – Address`, using the `Country` column when it exists). Without an address, the model finds the address on the museum's website.

## Usage

Run the scripts from the `src/` folder, or give the full path to the script. The input list can be anywhere.

### Ollama script

```bash
# Research every museum in an Excel list
python ai_use_in_museum_ollama.py museums.xlsx

# Larger model, first 5 museums
python ai_use_in_museum_ollama.py museums.xlsx --model qwen3:14b --start 1 --limit 5

# CSV input, using Ollama's web search, with link checks
python ai_use_in_museum_ollama.py museums.csv --search ollama --check-links

# Rebuild the Excel file and statistics from cached results, without new research
python ai_use_in_museum_ollama.py museums.xlsx --rebuild-only
```

### Claude script

```bash
# Research every museum in an Excel list with the default model (claude-haiku-5-5)
python ai_use_in_museum_claude.py museums.xlsx

# First 2 museums with a larger model
python ai_use_in_museum_claude.py museums.xlsx --model claude-sonnet-5-5 --limit 2

# Rebuild the Excel file and statistics from cached results, without new research
python ai_use_in_museum_claude.py museums.xlsx --rebuild-only
```

### Options

The options are the same for both scripts, except where noted.

| Option | Default | Description |
| --- | --- | --- |
| `--out PATH` | `museums_AI_research_ollama.xlsx` (Ollama) / `museums_AI_research_claude.xlsx` (Claude) | Output workbook. The statistics file is written next to it. |
| `--cache PATH` | `museum_ai_cache_ollama` / `museum_ai_cache_claude` | Folder for per-museum cached results. |
| `--model NAME` | `qwen3:8b` (Ollama) / `claude-haiku-5-5` (Claude) | Model name. |
| `--ollama-url URL` | `OLLAMA_BASE_URL` or local Ollama | Ollama only: Ollama server address. |
| `--search` | `ddg` | Search back-end: `ddg`, `ollama` or `searxng`. |
| `--searxng-url URL` | `http://localhost:8888` | SearXNG address, used with `--search searxng`. |
| `--max-searches N` | `8` | Web searches per museum. |
| `--max-fetches N` | `8` | Pages opened per museum. |
| `--max-steps N` | `30` | Model calls per museum (safety cap). |
| `--start N` | `1` | First museum to research (1-based). |
| `--limit N` | `0` (all) | Number of museums to research in this run. |
| `--check-links` | off | Request each source URL and record its status. |
| `--redo` | off | Ignore the cache and research again. |
| `--rebuild-only` | off | Make no new model calls; build the Excel file and statistics from the cache. |
| `--no-summary` | off | Skip the model-written summary. |

## Notes on the output

- A museum with no verifiable evidence of AI use is still listed, marked "No documented use" or "Not verifiable", with the note "No sources documenting AI use found".
- A museum that fails to research is marked "Not verifiable (not yet researched)". Rerun the script to retry it.
- Projects with no source URL are dropped, because they cannot be verified.
- Source URLs that did not appear in the search output are flagged **NO – check** in the Sources sheet. Review these by hand.
- Excel cells can hold only one clickable link, so the main table lists every URL as text and links only the first one. The Sources sheet has one clickable link per row.
- The statistics file covers every museum with a cached result. Results cached before the statistics were added have no statistics and are left out of the file.
- Changing the museum name or address logic does not change existing cache files. Use `--redo` to regenerate them.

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
│   ├── ai_use_in_museum_claude.py       # Research script (Claude API)
│   ├── museum_shared.py                 # Categories, prompts, validation, input and Excel output
│   └── nebula_test.ipynb
├── .gitignore
└── README.md
```

Cache folders and output workbooks are created when you run the scripts. They are not part of the repository.

## Limitations

- Results depend on what the model finds on the web. The Sources sheet and the link check help you verify them, but a person should still review the findings before they are used.
- The model-written summary is generated from the counts in the workbook. Check it against the table.
- Small local models may make more mistakes in their notes than larger ones. Running on a machine without a good GPU is slow.
- Each museum makes several model and search calls, so large lists take a while and, with the Claude script, cost tokens.
