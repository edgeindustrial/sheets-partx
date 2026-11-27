# Part Extractor for Google Sheets

A Google Apps Script that extracts the **manufacturer** and **part/model number(s)** from e-commerce listing titles (eBay, Terapeak exports, auction listings, etc.) using the OpenAI Chat Completions API. It is built for large sheets of industrial-equipment listings: thousands of rows can be processed in a few runs, with progress saved automatically.

## Features

- **Menu-driven batch processing** for the whole sheet: extract both fields, manufacturer only, or part number(s) only.
- **Bulk requests:** up to 100 titles are sent in a single API call, which cuts the number of calls (and the overhead of repeated prompts) by up to 100x.
- **Parallel requests:** several bulk requests are sent at the same time with `UrlFetchApp.fetchAll`.
- **Auto-resume:** Apps Script stops executions at 6 minutes. The script pauses before that limit, saves its state, and schedules a time-driven trigger to continue until all rows are done.
- **Safe to re-run:** only empty output cells are processed, so you can stop and restart at any time without losing or duplicating work.
- **Caching and de-duplication:** identical titles are sent once, and results are cached for 6 hours.
- **Retry with backoff** on rate limits (HTTP 429), server errors (5xx), network errors and malformed responses.
- **Custom cell function** `=EXTRACTPARTINFO()` for ad-hoc use on single cells or small ranges.
- **API key stored in Script Properties**, never in the sheet or the source code.

## Example

| title | extracted_part_info |
|---|---|
| `Allen-Bradley 2198-D032-ERS3 Kinetix 5700 Servo Drive Tested` | `Allen-Bradley \| 2198-D032-ERS3` |
| `Siemens 6ES7 214-1BD23-0XB0 PLC S7-200 CPU 224` | `Siemens \| 6ES7 214-1BD23-0XB0` |
| `Industrial control module, no brand, untested` | `n/a \| n/a` |

*Illustrative examples. Actual output depends on the model and the title.*

The extraction rules (set in the system prompt) are:

- **Manufacturer:** canonical brand name, or `n/a` if missing or uncertain.
- **Part numbers:** primary catalog/model/part numbers only. Multiple numbers are allowed (for example a drive plus an option module).
- **Excluded:** series names, series designations, electrical/mechanical ratings, condition words, and short internal seller bin codes.

## Requirements

- A Google account and a Google Sheet.
- An [OpenAI API key](https://platform.openai.com/api-keys) with access to the model set in `OPENAI_MODEL` (default `gpt-4o-mini`).
- The Apps Script **V8 runtime** (the default for new projects; the script uses `?.` and `flatMap`).

## Installation

1. Open your Google Sheet and go to **Extensions > Apps Script**.
2. Delete any placeholder code and paste the contents of [`PartExtractor.gs`](PartExtractor.gs).
3. Open **Project Settings** (gear icon) and make sure **Enable Chrome V8** is on (or `"runtimeVersion": "V8"` in `appsscript.json`).
4. Save the project and reload the spreadsheet. A **Part Extractor** menu appears after a few seconds.
5. Run **Part Extractor > Set OpenAI API Key** and paste your key (`sk-...`). Accept the authorization prompts the first time.

### Permissions requested

| Scope | Why |
|---|---|
| View and manage spreadsheets (the bound sheet) | Read titles and write results |
| Connect to an external service | Call the OpenAI API |
| Display and run third-party web content in prompts and sidebars | Menu, prompts and alerts |
| Allow this application to run when you are not present | Time-driven trigger for auto-resume |

## Usage

### 1. Prepare the sheet

- Put your data on one sheet with a header row.
- One column must be headed exactly **`title`** (case-insensitive).
- Select the sheet you want to process (the script works on the active sheet).

### 2. Run a batch

Use the **Part Extractor** menu:

| Menu item | Output column header | Output format |
|---|---|---|
| Extract Both (Manufacturer & Part #) | `extracted_part_info` | `Manufacturer \| PartNo1, PartNo2` |
| Extract Manufacturer Only | `manufacturer` | `Manufacturer` |
| Extract Part Number(s) Only | `part_number` | `PartNo1, PartNo2` |

If the output column does not exist, it is created at the end of the header row. Rows whose output cell already has a value are skipped.

### 3. Let it run

A single run stops after about 2.5 minutes. If rows remain, the script saves its state and creates a trigger that resumes about one minute later, and repeats until all rows are processed. You can close the sheet while it runs. A dialog (manual run) or toast (triggered run) reports updated and failed counts each time.

- **Stop Auto-Resume** cancels the scheduled continuation. Rows already processed stay saved.
- **Retrying failures:** rows that failed are left empty. Run the same menu item again to retry just those rows.

As a rough guide, 3,500 rows take about 3 to 4 runs with the default settings.

### 4. Cell formula (optional)

```text
=EXTRACTPARTINFO(A2)                 // manufacturer | part numbers
=EXTRACTPARTINFO(A2, TRUE, FALSE)    // manufacturer only
=EXTRACTPARTINFO(A2, FALSE, TRUE)    // part number(s) only
=EXTRACTPARTINFO(A2:A50)             // a range, sent in bulk
```

Parameters: `title` (cell or range), `manufacturer` (default `TRUE`), `part_number` (default `TRUE`). Boolean arguments accept `TRUE`/`FALSE`, `"true"`/`"false"`, `1`/`0`, and empty (default).

Notes:

- Custom functions cannot show authorization prompts. Run any menu item once first (for example *Set OpenAI API Key*) so the script is authorized.
- Custom functions time out after **30 seconds**, so keep ranges small. Use the menu for large sheets.
- Failed cells show `ERROR: ...` with the reason.

## Configuration

Constants at the top of `PartExtractor.gs`:

| Constant | Default | Description |
|---|---|---|
| `OPENAI_MODEL` | `gpt-4o-mini` | OpenAI model used for extraction |
| `TITLES_PER_REQUEST` | `100` | Titles packed into one API call |
| `REQUESTS_PER_ROUND` | `2` | API calls sent in parallel. Set to `1` if you see 429 errors or timeouts |
| `MAX_RETRIES` | `3` | Attempts per request before giving up |
| `MAX_RUNTIME_MS` | `150000` | Time after which a run stops starting new rounds. Keep headroom below the 6-minute limit, because one round can take up to about 60 seconds per attempt |
| `RESUME_DELAY_MS` | `60000` | Delay before the auto-resume trigger fires |
| `CACHE_TTL_SECONDS` | `21600` | Cache lifetime (6 hours is the Apps Script maximum) |

To change extraction behaviour (what counts as a part number, which brands to normalize, and so on), edit the prompt in `getSystemPrompt_()`.

## How it works

1. The script reads the sheet and collects rows with a title and an empty output cell.
2. Rows are processed in rounds of `TITLES_PER_REQUEST x REQUESTS_PER_ROUND`.
3. For each round: cached titles are resolved locally, identical titles are de-duplicated, and the rest are packed into groups of up to 100.
4. Each group is sent as one request. The user message is a JSON array `[{"id": 0, "title": "..."}, ...]`, and the model must return `{"results": [{"id": 0, "manufacturer": "...", "part_numbers": [...]}, ...]}` (JSON mode is enabled).
5. Results are matched back to titles by `id`, normalized (`n/a` handling, de-duplication of part numbers), cached, and written to the sheet. Progress is saved after every round.
6. If time runs out with rows remaining, the state (sheet name and options) is stored in Script Properties and a one-off time-driven trigger is created.

## Error handling

| Situation | Behaviour |
|---|---|
| HTTP 429, 5xx, network error | Retried up to `MAX_RETRIES` times with exponential backoff and jitter |
| Malformed or truncated JSON response | The **whole group** of up to 100 titles fails, and is retried. If it keeps failing, those cells stay empty |
| Valid response missing some ids | Only the missing titles fail |
| Missing API key, HTTP 401 or 403 | The run stops immediately (no point continuing) and reports the error |
| Other HTTP 4xx | The group is marked failed and the run continues |
| Run that makes no progress | Does not reschedule, so a persistent error can't loop forever |

## Known limitations

- **Group-level failures:** one malformed response affects all titles in that request. Lowering `TITLES_PER_REQUEST` reduces the blast radius at the cost of more API calls. Finer-grained recovery (for example splitting a failed group in half) is a possible future improvement.
- **Model accuracy:** extraction is done by an LLM, so spot-check results, especially for obscure brands or unusual part-number formats.
- **One job at a time:** starting a new batch from the menu cancels any pending auto-resume.
- **Active sheet only:** the manual run uses the sheet that is active when you start it.
- **Apps Script quotas apply** (URL Fetch calls, trigger runtime, and so on). See the [Apps Script quotas](https://developers.google.com/apps-script/guides/services/quotas) page for your account type. OpenAI rate limits and usage costs depend on your plan.

## Privacy and security

- Listing titles are sent to OpenAI. Do not use this script on data you are not allowed to share with a third-party API.
- The API key is stored in **Script Properties**. It is not visible in the sheet, but anyone with edit access to the script project can read it. Use a dedicated key with a spending limit, and rotate it if you share the project.
- Do not commit API keys to this repository.

## Troubleshooting

| Symptom | Likely cause and fix |
|---|---|
| `You do not have permission to call UrlFetchApp.fetch` in a cell | Script not authorized yet. Run any menu item once and accept the prompts |
| `Missing OPENAI_API_KEY` | Run **Set OpenAI API Key** |
| `OpenAI API error (401)` | Invalid or revoked key |
| `OpenAI API error (429)` | Rate limit. Set `REQUESTS_PER_ROUND = 1` and/or lower `TITLES_PER_REQUEST` |
| Many `Malformed response` failures | Output is being cut off or the model returned invalid JSON. Lower `TITLES_PER_REQUEST` (for example to 50) |
| `Exceeded maximum execution time` | Lower `MAX_RUNTIME_MS` or `REQUESTS_PER_ROUND` so a slow round can't pass the 6-minute limit |
| Syntax error on the whole script | V8 runtime is not enabled |
| `Could not find a column named "title"` | Header row must contain a column named `title` |
| Menu doesn't appear | Reload the sheet. `onOpen` runs when the sheet loads |
| Wrong or inconsistent extractions | Adjust the rules in `getSystemPrompt_()` and test on a small sample first |

Execution logs are available in the Apps Script editor under **Executions**.

## Repository structure

```text
.
├── PartExtractor.gs   # The Apps Script source
└── README.md          # This file
```

Optionally, use [`clasp`](https://github.com/google/clasp) to sync the script between this repository and your Apps Script project.

## License

Add a license of your choice (for example MIT) before publishing.
