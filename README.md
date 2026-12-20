# NEXORA AI - AI-Powered Workflow Automation Agent

A Python + Flask project that automates spreadsheet work.

- **Phase 1:** upload a messy Excel/CSV file, click one button, get a cleaned, formatted report workbook.
- **Phase 2:** type what you want in plain English ("remove duplicates, fill missing values with the
  median and show total amount by category"). An AI agent turns it into a JSON plan, every step is
  checked against an allowlist of approved tools, and only approved steps run.

**Stack:** Python, Flask, Pandas, OpenPyXL, Claude API (Anthropic SDK), HTML/CSS/JavaScript.
No paid automation platform needed. Works without an API key too (mock mode).

## Build phases

| Phase | What | Status |
|---|---|---|
| 1 | Excel cleaning, report generation, dashboard upload page | Done |
| 2 | AI agent: plain-English instruction -> JSON plan -> validation -> execution | Done |
| 3 | Workflow tracking (SQLite): run history, duration, errors | Next |
| 4 | Dashboard upgrade: history table, charts, error details | Planned |
| 5 | Polish, screenshots, interview notes | Planned |

## Setup (Windows)

### New install
1. Unzip into a new folder and open it in VS Code. Open a terminal (Terminal > New Terminal).
2. `python -m venv venv`
3. `venv\Scripts\activate`  (you should see `(venv)`)
4. `pip install -r requirements.txt`
5. `python app.py`
6. Open http://127.0.0.1:5000

### Upgrading from Phase 1
Use a new folder, or copy the new files over the old ones, then in the terminal (with `(venv)` on):
`pip install -r requirements.txt` (this adds `anthropic` and `python-dotenv`), then `python app.py`.

## Using the AI agent

1. Choose a file (the sample works: use "Download a sample messy file").
2. Type an instruction, or click one of the example chips.
3. Click **Run AI agent**.

The page shows: the AI plan (with an Approved/Rejected verdict per step), the execution of each step
(status and time), the result tables, the cleaning log, a data preview and the Excel download.

Example instructions:
- `Clean the data and show total amount by category`
- `Remove duplicates by order id`
- `Fill missing amount with zero`
- `Drop rows with missing values`
- `Sales summary by month`
- `Show total amount by region and category, top 3`

## Mock mode vs Claude mode

| | Mock mode | Claude mode |
|---|---|---|
| When | no `ANTHROPIC_API_KEY` found | key found |
| Planner | simple keyword rules in `planner.py` | Claude API |
| Cost / internet | none | tiny cost per run, needs internet |
| Understands | a fixed set of English phrases | free-form wording |

The badge in the sidebar shows which mode is active. If Claude fails (bad key, no internet, rate limit,
unusable answer) the run does **not** crash: it falls back to the mock planner and shows a warning saying why.

### Adding your API key (never put it inside the code)

**Option A - this terminal session only** (PowerShell):

    $env:ANTHROPIC_API_KEY = "paste-your-key-here"
    python app.py

**Option B - a `.env` file** (stays on your computer):
1. Copy `.env.example` to a new file named `.env` (same folder).
2. Open `.env` and paste your key after `ANTHROPIC_API_KEY=`
3. Run `python app.py`.

**Never upload `.env` to GitHub, send it to anyone, or paste your key into chat or screenshots.**
`.gitignore` already skips it, but that only protects `git`; it does not stop you pasting a file by hand
into the GitHub website. If a key is ever exposed, delete it in your Anthropic account and create a new one.

Optional settings: `NEXORA_MODEL` (default `claude-haiku-5-5`), `NEXORA_FORCE_MOCK=1` (mock mode even if a key exists).

## How the agent works

```
instruction + file
      |
 1. LOAD      read the file, tidy headers, fix data types           (always)
 2. PLAN      Claude (or mock) returns a JSON plan
 3. VALIDATE  every step checked against the allowlist              <- security gate
 4. EXECUTE   approved steps run one by one on the Phase 1 engine   (timed, rolled back on error)
 5. EXPORT    Excel workbook: Report, Sales Summary, Cleaned Data, Cleaning Log, Agent Run
```

Example plan (what the AI returns):

```json
{"summary": "Remove duplicates, then total amount by category.",
 "operations": [
   {"tool": "remove_duplicates", "args": {}, "reason": "You asked to remove duplicates"},
   {"tool": "sales_summary", "args": {"group_by": "category", "measure": "amount"}}
 ],
 "unsupported": ""}
```

### The allowlist (`nexora/tools.py`)

| Tool | What it does | Arguments (all optional) |
|---|---|---|
| `clean_all` | the full Phase 1 clean-up | none |
| `standardise_text` | consistent capitalisation | `columns` |
| `remove_duplicates` | delete repeated rows | `columns` |
| `fill_missing` | handle blanks | `strategy` (auto, median, mean, zero, unknown, drop_rows), `columns` |
| `sales_summary` | totals by a column, or by month for a date column | `group_by`, `measure`, `top_n` |

The AI can use nothing else. To add a feature you add one tool function, one registry entry and one
argument check (a test fails if you forget the check).

### Run status

| Status | Meaning |
|---|---|
| Success | every planned step was approved and ran |
| Partly done | some steps were rejected or failed; the rest ran and the file was exported |
| Failed | steps were approved but none succeeded; no file |
| Nothing to run | no supported step found (explanation shown); no file |

## Security design

- **API key** only from an environment variable / `.env`; never in code, logs, API responses or the browser.
- **Privacy:** Claude receives your instruction plus column *names and types* only. **No cell values are sent**
  (a test checks the outgoing request).
- **AI output is untrusted.** The validator rejects unknown tools, unexpected arguments, non-existent
  columns, wrong column types and bad values. Columns are matched against the real file, so text like
  `region; DROP TABLE x` matches nothing. Nothing is ever run as code or SQL.
- **Spreadsheet contents are untrusted too.** A cell such as `=HYPERLINK(...)` is written to the output as plain
  text, not a live formula. The dashboard shows everything with `textContent`, so a file or an AI answer cannot inject HTML.
- **Failures are contained.** A step that errors is rolled back; unexpected errors are logged on the server and
  the browser only sees a friendly message.
- Excel quirks handled: grouping ignores upper/lower case (like Excel's `SUMIFS`), and `*`, `?`, `~` and a leading
  `>`/`<`/`=` in category names are escaped so they match literally.
- File type and size limits, safe download folder, uploads deleted straight after processing (as in Phase 1).

## Project structure

```
nexora-flask/
  app.py                      Flask server: pages, /api/clean (Phase 1), /api/agent/run + /api/agent/status
  config.py                   Settings + API-key helpers (reads the environment)
  requirements.txt            flask, pandas, openpyxl, anthropic, python-dotenv
  .env.example                template for your local .env
  nexora/
    excel_cleaner.py          cleaning engine, split into reusable steps (Phase 1 + agent share it)
    report_generator.py       Excel workbook writer (formulas, charts, extra agent sheets)
    tasks.py                  Phase 1 one-click task
    tools.py                  the allowlist: 5 tools + WorkState
    validator.py              checks every AI step (the security gate)
    planner.py                ClaudePlanner, MockPlanner, fallback logic
    agent.py                  load -> plan -> validate -> execute -> export
  templates/index.html        dashboard
  static/style.css, app.js    styling + front-end logic
  sample_data/                make_sample.py creates messy_sales.xlsx
  tests/                      99 automated tests
```

## Tests

    python -m unittest discover -s tests -v

No test calls the real Claude API or needs a key, even if you have one set. The Claude code path is tested with
the real Anthropic SDK pointed at a fake server. (If the `anthropic` package is missing, those tests are skipped.)

## Interview talking points

- **Why a plan + validator instead of letting the AI run code?** LLM output is untrusted input. The AI only
  chooses from five vetted tools; Python decides what actually runs.
- **Why force structured output?** The API call forces a `submit_plan` tool with a JSON schema (tool names are an
  enum), so the answer is JSON, not prose. The validator still checks it, because a schema is not a guarantee.
- **What if the API is down or there is no key?** Graceful degradation: mock planner, with a visible warning.
- **How do you keep data private?** Only column names and types are sent to the model.
- **A bug testing caught:** the Excel summary double-counted `Delhi` and `delhi` (Excel ignores case) and treated
  `A*B` as a wildcard. Pandas looked right but the workbook was wrong, so a test now recalculates the workbook in
  LibreOffice and compares it to Pandas (when LibreOffice is installed).
- **Design pattern:** one tool registry feeds the prompt, the validator and the executor.

## Known limits

- Mock mode understands a fixed set of English phrases; Claude mode is much more flexible.
- The AI never sees your data, so it cannot answer questions about cell contents (e.g. "who is my best customer?").
- Only the first sheet of an .xlsx is read. Excel shows formula results when the file is opened (click "Enable Editing"
  if it opens in Protected View).
- Run history is not saved yet (Phase 3).
