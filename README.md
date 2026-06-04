# CrowdDoing Volunteer Pipeline

Parse volunteer application `.xlsx` files, enrich LinkedIn profiles via Apify, and export an enriched CSV.

## Quick start

```bash
pip install pandas openpyxl requests
```

## Usage

### 1. Parse only (test column mapping, no API calls)

```bash
python run_local.py --file "volunteer_responses.xlsx" --parse-only
```

Use this first to verify your spreadsheet columns are read correctly.

### 2. Full pipeline (parse + LinkedIn enrichment)

```bash
export APIFY_TOKEN="apify_api_xxxxxxxxxxxxxxxxxxxx"
python run_local.py --file "volunteer_responses.xlsx"
```

The `--apify-token` flag overrides the env var:

```bash
python run_local.py --file "volunteer_responses.xlsx" --apify-token "apify_api_xxx"
```

## Output

| File | Description |
|---|---|
| `enriched_volunteers_<timestamp>.csv` | All form fields + LinkedIn data (list fields serialised as JSON) |
| `pipeline_run_<timestamp>.log` | Full run log with timing and Apify status |

Output files are written to the same directory as the input `.xlsx`.

## Column map

Raw form headers are mapped to clean field names in `COLUMN_MAP` (see `run_local.py`). If your form has different headers, update the map and test with `--parse-only`.

## Notes

- Fields in `LIST_FIELDS` are semicolon-delimited in the form and become JSON arrays in the CSV.
- Apify actor: `harvestapi~linkedin-profile-scraper` (~$4/1K profiles, batched 50 at a time).
- If enriched data does not appear, the pipeline logs the field names of the first Apify result so the URL matching keys can be adjusted.
