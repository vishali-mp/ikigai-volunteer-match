# AGENTS.md — CrowdDoing Volunteer Pipeline

## Key fact

`run_local.py` is **self-contained** — it does not import any other local modules. All Apify logic, column mapping, and enrichment are inlined. The other `.py` files (`volunteer_pipeline.py`, `apify_linkedin_enricher.py`) are legacy — only `sharepoint_ingestion.py` and `mcp_enrich_tool.py` still reference them.

## Entrypoints

| File | Command | Deps |
|---|---|---|
| `run_local.py` | `python run_local.py --file "volunteer_responses.xlsx"` | `pandas openpyxl requests` |
| `sharepoint_ingestion.py` | `python sharepoint_ingestion.py` | `pandas openpyxl requests msal` |
| `mcp_enrich_tool.py` | `python mcp_enrich_tool.py` | `fastmcp requests` |
| `diagnose_columns.py` | `python diagnose_columns.py --file responses.xlsx` | `pandas openpyxl` |

No `requirements.txt` exists.

## Required env vars

`APIFY_TOKEN` is needed for enrichment. SharePoint env vars (`AZURE_TENANT_ID`, `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET`, `SHAREPOINT_HOST`, `SHAREPOINT_SITE_NAME`, `SHAREPOINT_FILE_PATH`) are only needed by `sharepoint_ingestion.py`. See `env.template`.

## Gotchas

- **Apify URL matching bug**: The actor returns `linkedinUrl` with no trailing slash, but the pipeline normalises URLs with a trailing slash. `_extract_profile_url()` must call `val.rstrip("/") + "/"` or the lookup fails and `0/N succeeded`.
- **Skills can be dicts**: Actor may return `skills` as `[{"name": "Python"}]` not `["Python"]`. Extraction must handle both.
- **`--parse-only`**: skips Apify, useful for testing column mapping without API costs.
- **Excel column quirks**: duplicate form headers get `.1` suffix. Some columns contain `\xa0` non-breaking spaces. Use `diagnose_columns.py` to inspect raw column names.
- **`.gitignore` is empty** — add `.env`, CSV outputs, `*.log`, `__pycache__/` manually.
- No type checker, linter, or formatter. List fields become JSON strings in CSV.
