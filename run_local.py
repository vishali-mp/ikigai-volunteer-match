"""
run_local.py
------------
CrowdDoing Volunteer Pipeline - Local Mode

Parses a volunteer application .xlsx, enriches LinkedIn profiles via Apify
(harvestapi~linkedin-profile-scraper), and writes an enriched CSV.

Usage:
    python run_local.py --file "volunteer_responses.xlsx"
    python run_local.py --file "volunteer_responses.xlsx" --parse-only
"""

import os
import sys
import json
import re
import time
import logging
import argparse
from datetime import datetime
from pathlib import Path
from dataclasses import dataclass, field, asdict
from typing import Optional

import pandas as pd
import requests

TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(f"pipeline_run_{TIMESTAMP}.log"),
    ],
)
logger = logging.getLogger(__name__)

# ── Column map: raw form header → clean field name ──────────────────────────

COLUMN_MAP = {
    "Id":                "id",
    "Id2":               "submitted_at",
    "Id3":               "completed_at",
    "Id4":               "respondent_type",
    "Id5":               "id5",
    "Id6":               "full_name",
    "Your email":        "email",
    "Your LinkedIn:":    "linkedin_url_raw",
    "Availability start date":                              "availability_start",
    "How long do you expect to volunteer with CrowdDoing?": "volunteer_duration",
    "How did you hear about CrowdDoing":                    "referral_source",
    "What motivates you to volunteer with CrowdDoing":      "motivation",
    "Do you require CrowdDoing volunteering documentation for external processes?":
        "needs_documentation",
    "Check all skills you are interested in offering":      "self_reported_skills",
    "Select the option that best describes your reason for volunteering with CrowdDoing?":
        "volunteering_reason",
    "Which advertised role are you applying for?":          "role_applied",
    "Please provide the job posting link":                  "job_posting_link",
    "Explain why you are a good fit for this role?":        "fit_explanation",
    "Would you like to explore other CrowdDoing volunteer options?":
        "explore_other_options",
    "Select initiative(s) or team(s) you would like to join": "initiatives_selected",
    "Would you like to explore other CrowdDoing volunteer options?.1":
        "explore_other_options_2",
    "Select your option:":                                  "explore_option",
    "Select all options that you are interested in, if not listed add in\xa0'Other' option":
        "other_interests",
    "Did you find the Form instructions and questions clear and easy to understand?.Instructions":
        "feedback_instructions",
    "Did you find the Form instructions and questions clear and easy to understand?.Questions":
        "feedback_questions",
    "What would make this form or the onboarding process clearer or more helpful for new volunteers? Share any comment and suggestion you have":
        "feedback_suggestions",
}

LIST_FIELDS = {"self_reported_skills", "initiatives_selected", "other_interests"}

# ── Apify config ────────────────────────────────────────────────────────────

ACTOR_ID       = "harvestapi~linkedin-profile-scraper"
APIFY_BASE_URL = "https://api.apify.com/v2"
POLL_INTERVAL  = 5
MAX_WAIT       = 300
BATCH_SIZE     = 50


# ═══════════════════════════════════════════════════════════════════════════════
# Data class
# ═══════════════════════════════════════════════════════════════════════════════

@dataclass
class VolunteerRecord:
    id:                      Optional[str]   = None
    submitted_at:            Optional[str]   = None
    completed_at:            Optional[str]   = None
    respondent_type:         Optional[str]   = None
    id5:                     Optional[str]   = None
    full_name:               Optional[str]   = None
    email:                   Optional[str]   = None
    linkedin_url_raw:        Optional[str]   = None
    linkedin_url:            Optional[str]   = None
    availability_start:      Optional[str]   = None
    volunteer_duration:      Optional[str]   = None
    referral_source:         Optional[str]   = None
    motivation:              Optional[str]   = None
    needs_documentation:     Optional[str]   = None
    self_reported_skills:    list            = field(default_factory=list)
    volunteering_reason:     Optional[str]   = None
    role_applied:            Optional[str]   = None
    job_posting_link:        Optional[str]   = None
    fit_explanation:         Optional[str]   = None
    explore_other_options:   Optional[str]   = None
    explore_other_options_2: Optional[str]   = None
    initiatives_selected:    list            = field(default_factory=list)
    explore_option:          Optional[str]   = None
    other_interests:         list            = field(default_factory=list)
    feedback_instructions:   Optional[str]   = None
    feedback_questions:      Optional[str]   = None
    feedback_suggestions:    Optional[str]   = None

    li_headline:           Optional[str]   = None
    li_location:           Optional[str]   = None
    li_current_company:    Optional[str]   = None
    li_skills:             list            = field(default_factory=list)
    li_experience:         list            = field(default_factory=list)
    li_education:          list            = field(default_factory=list)
    li_certifications:     list            = field(default_factory=list)
    li_connections:        Optional[int]   = None
    li_followers:          Optional[int]   = None
    li_email:              Optional[str]   = None
    li_scrape_status:      str             = "pending"


# ═══════════════════════════════════════════════════════════════════════════════
# Helpers
# ═══════════════════════════════════════════════════════════════════════════════

def clean_linkedin_url(raw: str) -> str | None:
    if not raw or str(raw).strip().lower() in ("", "nan", "none"):
        return None
    raw = str(raw).strip()
    md = re.search(r'\(([^)]+)\)', raw)
    if md:
        raw = md.group(1)
    raw = raw.strip("[]() ")
    if not raw.startswith("http"):
        raw = "https://" + raw
    raw = re.sub(r'https?://(www\.)?linkedin', 'https://www.linkedin', raw)
    if not raw.endswith("/"):
        raw += "/"
    if "linkedin.com/in/" not in raw:
        logger.warning("Skipping unrecognised LinkedIn URL: %s", raw)
        return None
    return raw


def mask_email_display(email: str | None) -> str:
    if not email or "@" not in email:
        return email or "-"
    local, domain = email.rsplit("@", 1)
    if not local:
        return f"****@{domain}"
    return f"{local[0]}****@{domain}"


def _split_semicolon(value: str) -> list:
    if not value or str(value).strip().lower() in ("", "nan"):
        return []
    return [item.strip() for item in str(value).split(";") if item.strip()]


# ═══════════════════════════════════════════════════════════════════════════════
# Step 1 — Load xlsx
# ═══════════════════════════════════════════════════════════════════════════════

def load_xlsx(file_path: str) -> pd.DataFrame:
    path = Path(file_path).resolve()
    if not path.exists():
        logger.error("File not found: %s", path)
        sys.exit(1)
    if path.suffix.lower() != ".xlsx":
        logger.error("Expected .xlsx, got: %s", path.suffix)
        sys.exit(1)
    logger.info("Loading: %s", path)
    df = pd.read_excel(path, dtype=str)
    logger.info("Loaded %d rows x %d columns.", len(df), len(df.columns))
    found = set(df.columns)
    expected = set(COLUMN_MAP.keys())
    missing = expected - found
    extra = found - expected
    if missing:
        logger.warning("Columns in map but NOT in file (%d): %s", len(missing), sorted(missing))
    if extra:
        logger.info("Extra columns in file (will be ignored): %s", sorted(extra))
    return df


# ═══════════════════════════════════════════════════════════════════════════════
# Step 2 — Parse records
# ═══════════════════════════════════════════════════════════════════════════════

def parse_row(row: pd.Series) -> VolunteerRecord:
    rec = VolunteerRecord()
    for clean_field in COLUMN_MAP.values():
        val = row.get(clean_field)
        if val is None:
            pass
        elif not isinstance(val, str) and pd.isna(val):
            val = None
        elif not str(val).strip():
            val = None
        else:
            val = str(val).strip()
        if clean_field in LIST_FIELDS:
            setattr(rec, clean_field, _split_semicolon(val or ""))
        else:
            setattr(rec, clean_field, val)
    rec.linkedin_url = clean_linkedin_url(rec.linkedin_url_raw or "")
    return rec


def parse_all(df: pd.DataFrame) -> list[VolunteerRecord]:
    df = df.rename(columns=COLUMN_MAP)
    records = [parse_row(row) for _, row in df.iterrows()]
    has_url = sum(1 for r in records if r.linkedin_url)
    no_url = len(records) - has_url
    logger.info("Parsed %d records — %d with LinkedIn URL, %d without.", len(records), has_url, no_url)
    return records


# ═══════════════════════════════════════════════════════════════════════════════
# Step 3 — Apify enrichment
# ═══════════════════════════════════════════════════════════════════════════════

def _apify_start_actor(urls: list[str], token: str) -> str:
    endpoint = f"{APIFY_BASE_URL}/acts/{ACTOR_ID}/runs"
    payload = {
        "profileScraperMode": "Profile details no email ($4 per 1k)",
        "queries": urls,
    }
    params = {"token": token}
    logger.info("[Apify] Starting actor run for %d URLs...", len(urls))
    resp = requests.post(endpoint, json=payload, params=params, timeout=30)
    if resp.status_code != 201:
        raise RuntimeError(
            f"[Apify] Failed to start actor run. "
            f"Status: {resp.status_code} | Body: {resp.text}"
        )
    run_id = resp.json()["data"]["id"]
    logger.info("[Apify] Run started. run_id=%s", run_id)
    return run_id


def _apify_wait_for_run(run_id: str, token: str) -> str:
    endpoint = f"{APIFY_BASE_URL}/actor-runs/{run_id}"
    params = {"token": token}
    elapsed = 0
    while elapsed < MAX_WAIT:
        resp = requests.get(endpoint, params=params, timeout=15)
        resp.raise_for_status()
        data = resp.json()["data"]
        status = data["status"]
        logger.info("[Apify] Run %s status: %s (%ds)", run_id, status, elapsed)
        if status == "SUCCEEDED":
            dataset_id = data["defaultDatasetId"]
            logger.info("[Apify] Run succeeded. dataset_id=%s", dataset_id)
            return dataset_id
        if status in ("FAILED", "ABORTED", "TIMED-OUT"):
            raise RuntimeError(f"[Apify] Run {run_id} ended with status: {status}")
        time.sleep(POLL_INTERVAL)
        elapsed += POLL_INTERVAL
    raise RuntimeError(f"[Apify] Run {run_id} timed out after {MAX_WAIT}s.")


def _apify_fetch_dataset(dataset_id: str, token: str) -> list[dict]:
    endpoint = f"{APIFY_BASE_URL}/datasets/{dataset_id}/items"
    params = {"token": token, "format": "json", "clean": "true"}
    resp = requests.get(endpoint, params=params, timeout=30)
    resp.raise_for_status()
    items = resp.json()
    logger.info("[Apify] Fetched %d profiles from dataset %s.", len(items), dataset_id)
    return items


def _extract_profile_url(raw: dict) -> str | None:
    """Extract and normalise a LinkedIn URL from an Apify profile dict."""
    for key in ("linkedInUrl", "url", "profileUrl", "linkedin_url"):
        val = raw.get(key)
        if val and isinstance(val, str) and "linkedin.com/in/" in val:
            val = val.rstrip("/") + "/"
            return val
    pid = raw.get("publicIdentifier")
    if pid and isinstance(pid, str) and pid.strip():
        return f"https://www.linkedin.com/in/{pid.strip()}/"
    orig = raw.get("originalQuery", "")
    if orig and "linkedin.com/in/" in orig:
        parts = orig.rstrip("/").split("/")
        if parts:
            return f"https://www.linkedin.com/in/{parts[-1]}/"
    return None


def _normalise_profile(raw: dict) -> dict:
    linkedin_url = _extract_profile_url(raw)

    skills = raw.get("skills") or []
    if skills and isinstance(skills, list) and isinstance(skills[0], dict):
        skills = [s.get("name") or s.get("skill") or str(s) for s in skills]

    current_pos = raw.get("currentPosition") or []
    current_company = None
    if current_pos and isinstance(current_pos, list):
        current_company = (
            current_pos[0].get("companyName")
            or current_pos[0].get("company")
        )
    if not current_company:
        exp = raw.get("experience") or []
        if exp and isinstance(exp, list):
            current_company = (
                exp[0].get("companyName")
                or exp[0].get("company")
            )

    email = None
    emails = raw.get("emails")
    if isinstance(emails, list) and emails:
        email = emails[0]
    if not email:
        email = raw.get("email")

    return {
        "full_name":       raw.get("name") or raw.get("fullName"),
        "headline":        raw.get("headline"),
        "location":        raw.get("location") or raw.get("geoLocation"),
        "linkedin_url":    linkedin_url,
        "email":           email,
        "current_company": current_company or raw.get("currentCompany"),
        "skills":          skills,
        "experience":      raw.get("experience", []),
        "education":       raw.get("education", []),
        "certifications":  raw.get("certifications", []),
        "connections":     raw.get("connectionsCount") or raw.get("connections"),
        "followers":       raw.get("followerCount") or raw.get("followersCount") or raw.get("followers"),
    }


def _merge_profile(rec: VolunteerRecord, profile: dict):
    rec.li_headline = profile.get("headline")
    rec.li_location = profile.get("location")
    rec.li_current_company = profile.get("current_company")

    skills = profile.get("skills") or []
    if skills and isinstance(skills, list) and isinstance(skills[0], dict):
        rec.li_skills = [s.get("name") or s.get("skill") or str(s) for s in skills]
    else:
        rec.li_skills = skills

    rec.li_experience = profile.get("experience") or []
    rec.li_education = profile.get("education") or []
    rec.li_certifications = profile.get("certifications") or []

    conns = profile.get("connections")
    if conns is not None:
        try:
            rec.li_connections = int(conns)
        except (ValueError, TypeError):
            pass

    followers = profile.get("followers")
    if followers is not None:
        try:
            rec.li_followers = int(followers)
        except (ValueError, TypeError):
            pass

    rec.li_email = profile.get("email")
    rec.li_scrape_status = "success"


def enrich(records: list[VolunteerRecord], apify_token: str) -> list[VolunteerRecord]:
    url_map: dict[str, list[int]] = {}
    for idx, rec in enumerate(records):
        if rec.linkedin_url:
            url_map.setdefault(rec.linkedin_url, []).append(idx)

    if not url_map:
        logger.warning("No valid LinkedIn URLs — enrichment skipped.")
        return records

    unique_urls = list(url_map.keys())
    logger.info("Sending %d unique URLs to Apify...", len(unique_urls))

    all_profiles: list[dict] = []

    for batch_start in range(0, len(unique_urls), BATCH_SIZE):
        batch = unique_urls[batch_start : batch_start + BATCH_SIZE]
        batch_num = (batch_start // BATCH_SIZE) + 1
        logger.info("[Apify] Batch %d: %d URLs", batch_num, len(batch))

        try:
            run_id = _apify_start_actor(batch, apify_token)
            dataset_id = _apify_wait_for_run(run_id, apify_token)
            raw_items = _apify_fetch_dataset(dataset_id, apify_token)

            if raw_items:
                logger.info("[Apify] First result keys: %s", list(raw_items[0].keys()))
                if len(raw_items) > 1:
                    logger.info("[Apify] Second result keys: %s", list(raw_items[1].keys()))

            normalised = [_normalise_profile(p) for p in raw_items]
            all_profiles.extend(normalised)

        except RuntimeError as exc:
            logger.error("[Apify] Batch %d failed: %s", batch_num, exc)

    logger.info("[Apify] Enrichment complete. %d profiles returned.", len(all_profiles))

    # Debug: log every extracted URL so we can see what the actor returned
    for i, p in enumerate(all_profiles):
        logger.info("[Apify] Profile %d extracted URL: %s", i, p.get("linkedin_url"))

    # Strategy 1: match by extracted LinkedIn URL (both sides normalised)
    url_lookup: dict[str, dict] = {}
    unmatched: list[dict] = []
    for profile in all_profiles:
        url = profile.get("linkedin_url")
        if url:
            url_lookup[url] = profile
        else:
            unmatched.append(profile)

    if unmatched:
        logger.warning("%d profile(s) have no extractable URL.", len(unmatched))

    matched = 0
    failed = 0

    for url, indices in url_map.items():
        profile = url_lookup.pop(url, None)
        for idx in indices:
            rec = records[idx]
            if profile:
                _merge_profile(rec, profile)
                matched += 1
            else:
                rec.li_scrape_status = "failed"
                failed += 1

    # Strategy 2: positional fallback
    if unmatched and matched == 0 and failed > 0:
        logger.info("[Apify] Positional fallback: 1st URL -> 1st result, etc.")
        flat_indices: list[int] = []
        for url in unique_urls:
            flat_indices.extend(url_map[url])
        for pos, profile in enumerate(unmatched):
            if pos >= len(flat_indices):
                break
            rec = records[flat_indices[pos]]
            if rec.li_scrape_status == "failed":
                _merge_profile(rec, profile)
                matched += 1
                failed -= 1

    ok = sum(1 for r in records if r.li_scrape_status == "success")
    logger.info("Enrichment done: %d/%d succeeded (%d failed).", ok, len(records), failed)
    return records


# ═══════════════════════════════════════════════════════════════════════════════
# Step 4 — Export CSV
# ═══════════════════════════════════════════════════════════════════════════════

def export(records: list[VolunteerRecord], input_path: str) -> str:
    out_dir = Path(input_path).parent
    out_file = out_dir / f"enriched_volunteers_{TIMESTAMP}.csv"
    rows = []
    for rec in records:
        row = asdict(rec)
        for key, val in row.items():
            if isinstance(val, (list, dict)):
                row[key] = json.dumps(val, ensure_ascii=False)
        rows.append(row)
    pd.DataFrame(rows).to_csv(out_file, index=False)
    logger.info("Output written -> %s", out_file)
    return str(out_file)


# ═══════════════════════════════════════════════════════════════════════════════
# Step 5 — Summary
# ═══════════════════════════════════════════════════════════════════════════════

def print_summary(records: list[VolunteerRecord]):
    visible = [r for r in records if r.full_name or r.email or r.linkedin_url]
    hidden = len(records) - len(visible)
    print()
    print("=" * 60)
    suffix = f"  ({hidden} empty rows hidden)" if hidden else ""
    print(f"  PIPELINE SUMMARY  --  {len(visible)} volunteers{suffix}")
    print("=" * 60)
    for rec in visible:
        if rec.li_scrape_status == "success":
            icon = "✓"
        elif rec.li_scrape_status == "failed":
            icon = "✗"
        else:
            icon = "-"
        skills_form = ", ".join(rec.self_reported_skills[:3]) or "-"
        skills_li = ", ".join(str(s) for s in rec.li_skills[:3]) or "-"
        print()
        print(f"  [{icon}] {rec.full_name or '(no name)'}")
        print(f"      Email          : {mask_email_display(rec.email)}")
        print(f"      LinkedIn       : {rec.linkedin_url or '-'}")
        print(f"      Duration       : {rec.volunteer_duration or '-'}")
        print(f"      Form skills    : {skills_form}")
        print(f"      LinkedIn skills: {skills_li}")
        if rec.li_headline:
            print(f"      Headline       : {rec.li_headline}")
        if rec.li_current_company:
            print(f"      Current company: {rec.li_current_company}")
    print()
    print("=" * 60)
    print()


# ═══════════════════════════════════════════════════════════════════════════════
# CLI
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description="CrowdDoing volunteer pipeline -- local mode")
    parser.add_argument("--file", "-f", required=True, help="Path to the .xlsx file")
    parser.add_argument("--parse-only", action="store_true", help="Skip Apify enrichment")
    parser.add_argument("--apify-token", default=os.environ.get("APIFY_TOKEN", ""),
                        help="Apify API token (default: $APIFY_TOKEN env var)")
    args = parser.parse_args()

    logger.info("=== CrowdDoing Volunteer Pipeline -- LOCAL MODE ===")

    df = load_xlsx(args.file)
    records = parse_all(df)

    if args.parse_only:
        logger.info("--parse-only flag set -- skipping Apify enrichment.")
        for rec in records:
            rec.li_scrape_status = "skipped"
    else:
        if not args.apify_token:
            logger.error("No Apify token found.\n"
                         "  export APIFY_TOKEN='apify_api_xxxx'\n"
                         "  Or: --apify-token apify_api_xxxx\n"
                         "  Or: --parse-only")
            sys.exit(1)
        records = enrich(records, args.apify_token)

    output_path = export(records, args.file)
    print_summary(records)

    logger.info("Done. Enriched file: %s", output_path)
    logger.info("Log file: pipeline_run_%s.log", TIMESTAMP)


if __name__ == "__main__":
    main()
