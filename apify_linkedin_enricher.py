"""
apify_linkedin_enricher.py
──────────────────────────
Apify-based LinkedIn profile enrichment for the CrowdDoing volunteer pipeline.

Actor used: supreme_coder/linkedin-profile-scraper  ($3 / 1,000 profiles)
Docs:       https://apify.com/supreme_coder/linkedin-profile-scraper

Usage:
    from apify_linkedin_enricher import enrich_volunteers

    profiles = enrich_volunteers(
        urls=[
            "https://www.linkedin.com/in/jane-doe/",
            "https://www.linkedin.com/in/john-smith/",
        ],
        apify_token="YOUR_APIFY_API_TOKEN",
    )
    # profiles → list of dicts with name, headline, skills, experience, etc.
"""

import time
import logging
import requests

logger = logging.getLogger(__name__)

# ── Constants ────────────────────────────────────────────────────────────────

# ACTOR_ID        = "supreme_coder~linkedin-profile-scraper"   # cheapest: $3/1K
ACTOR_ID = "harvestapi~linkedin-profile-scraper" # CHEAP + WORKS $4/1K
APIFY_BASE_URL  = "https://api.apify.com/v2"
POLL_INTERVAL_S = 5       # seconds between status checks
MAX_WAIT_S      = 300     # 5-minute hard timeout per batch


# ── Step 1: Trigger the Actor run ────────────────────────────────────────────

def run_apify_actor(urls: list[str], apify_token: str) -> str:
    """
    Sends a batch of LinkedIn URLs to the Apify actor and returns the run ID.

    Args:
        urls:         List of public LinkedIn profile URLs.
        apify_token:  Your Apify API token (from console.apify.com → Integrations).

    Returns:
        run_id (str): Used to poll status and fetch results.

    Raises:
        RuntimeError: If the API call fails.
    """
    endpoint = f"{APIFY_BASE_URL}/acts/{ACTOR_ID}/runs"
    payload  = {
        "profileScraperMode": "Profile details no email ($4 per 1k)",
        # "findContacts": False,
        # "scrapeCompany": False,
        "queries": urls
        # "urls": [{"url": u} for u in urls],
    }
    params = {"token": apify_token}

    logger.info(f"[Apify] Starting actor run for {len(urls)} URLs...")
    logger.info(f"Payload: {payload}")

    resp = requests.post(endpoint, json=payload, params=params, timeout=30)

    if resp.status_code != 201:
        raise RuntimeError(
            f"[Apify] Failed to start actor run. "
            f"Status: {resp.status_code} | Body: {resp.text}"
        )

    run_id = resp.json()["data"]["id"]
    logger.info(f"[Apify] Run started. run_id={run_id}")
    return run_id


# ── Step 2: Poll until the run finishes ──────────────────────────────────────

def wait_for_run(run_id: str, apify_token: str) -> str:
    """
    Polls the Apify run status until SUCCEEDED or FAILED.

    Args:
        run_id:       The run ID returned by run_apify_actor().
        apify_token:  Your Apify API token.

    Returns:
        dataset_id (str): Used to fetch the result dataset.

    Raises:
        RuntimeError: If the run fails or times out.
    """
    endpoint = f"{APIFY_BASE_URL}/actor-runs/{run_id}"
    params   = {"token": apify_token}
    elapsed  = 0

    while elapsed < MAX_WAIT_S:
        resp = requests.get(endpoint, params=params, timeout=15)
        resp.raise_for_status()

        data   = resp.json()["data"]
        status = data["status"]

        logger.info(f"[Apify] Run {run_id} status: {status} ({elapsed}s elapsed)")

        if status == "SUCCEEDED":
            dataset_id = data["defaultDatasetId"]
            logger.info(f"[Apify] Run succeeded. dataset_id={dataset_id}")
            return dataset_id

        if status in ("FAILED", "ABORTED", "TIMED-OUT"):
            raise RuntimeError(f"[Apify] Run {run_id} ended with status: {status}")

        time.sleep(POLL_INTERVAL_S)
        elapsed += POLL_INTERVAL_S

    raise RuntimeError(f"[Apify] Run {run_id} timed out after {MAX_WAIT_S}s.")


# ── Step 3: Fetch results from the dataset ───────────────────────────────────

def fetch_dataset(dataset_id: str, apify_token: str) -> list[dict]:
    """
    Downloads all items from an Apify dataset as a list of dicts.

    Args:
        dataset_id:   The dataset ID from a completed run.
        apify_token:  Your Apify API token.

    Returns:
        List of profile dicts (raw JSON from actor).
    """
    endpoint = f"{APIFY_BASE_URL}/datasets/{dataset_id}/items"
    params   = {"token": apify_token, "format": "json", "clean": "true"}

    resp = requests.get(endpoint, params=params, timeout=30)
    resp.raise_for_status()

    items = resp.json()
    logger.info(f"[Apify] Fetched {len(items)} profiles from dataset {dataset_id}.")
    return items


# ── Step 4: Normalise raw actor output into a clean volunteer dict ───────────

def normalise_profile(raw: dict) -> dict:
    """
    Maps Apify actor output fields → a clean, consistent volunteer profile dict.
    Handles missing fields gracefully (defaults to None or []).

    Adjust field names here if you switch to a different actor.
    """
    return {
        # Identity
        "full_name":    raw.get("name") or raw.get("fullName"),
        "headline":     raw.get("headline"),
        "location":     raw.get("location") or raw.get("geoLocation"),
        "linkedin_url": raw.get("profileUrl") or raw.get("url"),
        "email":        raw.get("email"),

        # Professional summary
        "current_company": _current_company(raw),
        "skills":          raw.get("skills", []),         # list of strings
        "experience":      raw.get("experience", []),     # list of dicts
        "education":       raw.get("education", []),      # list of dicts
        "certifications":  raw.get("certifications", []),

        # Engagement signals
        "connections":  raw.get("connectionsCount"),
        "followers":    raw.get("followersCount"),

        # Raw blob preserved for downstream use
        "_raw": raw,
    }


def _current_company(raw: dict) -> str | None:
    """Extracts the most recent employer from the experience array."""
    exp = raw.get("experience") or []
    if exp and isinstance(exp, list):
        latest = exp[0]                      # actors return most-recent first
        return latest.get("companyName") or latest.get("company")
    return raw.get("currentCompany")         # some actors have a top-level field


# ── Public entrypoint (used by your MCP tool) ────────────────────────────────

def enrich_volunteers(
    urls:         list[str],
    apify_token:  str,
    batch_size:   int = 50,
) -> list[dict]:
    """
    Main function: takes a list of LinkedIn URLs, runs the Apify actor in
    batches, and returns a list of normalised volunteer profile dicts.

    Args:
        urls:         LinkedIn profile URLs extracted from volunteer forms.
        apify_token:  Your Apify API token.
        batch_size:   Max URLs per actor run (default 50 keeps runs fast).

    Returns:
        List of normalised profile dicts, one per successfully scraped URL.

    Example:
        profiles = enrich_volunteers(
            urls=["https://www.linkedin.com/in/jane-doe/"],
            apify_token="apify_api_xxxx",
        )
    """
    if not urls:
        logger.warning("[Apify] enrich_volunteers called with empty URL list.")
        return []

    # Clean URLs: strip whitespace, ensure https://, ensure trailing slash
    cleaned_urls = []
    for url in urls:
        url = url.strip()
        if not url.startswith("https://"):
            url = "https://" + url.lstrip("http://")
        if not url.endswith("/"):
            url += "/"
        cleaned_urls.append(url)

    logger.info(f"[Apify] Enriching {len(cleaned_urls)} volunteers in batches of {batch_size}.")

    all_profiles: list[dict] = []

    # Process in batches to keep individual runs short and costs predictable
    for i in range(0, len(cleaned_urls), batch_size):
        batch = cleaned_urls[i : i + batch_size]
        logger.info(f"[Apify] Batch {i // batch_size + 1}: {len(batch)} URLs")

        try:
            run_id     = run_apify_actor(batch, apify_token)
            dataset_id = wait_for_run(run_id, apify_token)
            raw_items  = fetch_dataset(dataset_id, apify_token)
            normalised = [normalise_profile(r) for r in raw_items]
            all_profiles.extend(normalised)

        except RuntimeError as exc:
            # Log and continue — don't let one failed batch kill the whole job
            logger.error(f"[Apify] Batch starting at index {i} failed: {exc}")

    logger.info(f"[Apify] Enrichment complete. {len(all_profiles)} profiles returned.")
    return all_profiles


# ── Quick CLI test ────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import json
    import os

    logging.basicConfig(level=logging.INFO)

    TOKEN = os.environ.get("APIFY_TOKEN", "YOUR_APIFY_API_TOKEN")

    test_urls = [
        "https://www.linkedin.com/in/satyanadella/",
        "https://www.linkedin.com/in/jeffweiner08/",
    ]

    results = enrich_volunteers(urls=test_urls, apify_token=TOKEN)
    print(json.dumps(results, indent=2, default=str))
