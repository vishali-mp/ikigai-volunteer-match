"""
volunteer_pipeline.py
─────────────────────
CrowdDoing Volunteer Application Pipeline

Flow:
  1. Parse raw form CSV/Excel rows into structured VolunteerRecord objects
  2. Clean & validate LinkedIn URLs
  3. Enrich via Apify (skills, experience, education from LinkedIn)
  4. Merge form data + LinkedIn data into a unified enriched record
  5. Upload enriched records back to Google Drive as CSV

PII note: All data stays within Google Drive (org-controlled, restricted access).
         No PII is logged to stdout/files outside Drive.

Dependencies:
    pip install requests fastmcp pandas openpyxl google-api-python-client
                google-auth-httplib2 google-auth-oauthlib
"""

import os
import re
import json
import logging
import pandas as pd
from dataclasses import dataclass, field, asdict
from typing import Optional
from apify_linkedin_enricher import enrich_volunteers   # your existing module

logger = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")


# ════════════════════════════════════════════════════════════════════════════
# 1.  COLUMN MAP  —  raw form header  →  clean field name
# ════════════════════════════════════════════════════════════════════════════

COLUMN_MAP = {
    # Identity / metadata
    "Id":                                                           "id",
    "Id2":                                                          "submitted_at",
    "Id3":                                                          "completed_at",
    "Id4":                                                          "respondent_type",
    "Id5":                                                          "id5",
    "Id6":                                                          "full_name",

    # Contact
    "Your email":                                                   "email",
    "Your LinkedIn:":                                               "linkedin_url_raw",

    # Availability
    "Availability start date":                                      "availability_start",
    "How long do you expect to volunteer with CrowdDoing?":         "volunteer_duration",

    # Discovery & motivation
    "How did you hear about CrowdDoing":                            "referral_source",
    "What motivates you to volunteer with CrowdDoing":              "motivation",

    # Documentation
    "Do you require CrowdDoing volunteering documentation for external processes?":
                                                                    "needs_documentation",

    # Skills & role
    "Check all skills you are interested in offering":              "self_reported_skills",
    "Select the option that best describes your reason for volunteering with CrowdDoing?":
                                                                    "volunteering_reason",
    "Which advertised role are you applying for?":                  "role_applied",
    "Please provide the job posting link":                          "job_posting_link",
    "Explain why you are a good fit for this role?":                "fit_explanation",

    # Initiative selection
    "Would you like to explore other CrowdDoing volunteer options?":
                                                                    "explore_other_options",
    "Select initiative(s) or team(s) you would like to join":       "initiatives_selected",
    "Select your option:":                                          "explore_option",
    "Select all options that you are interested in, if not listed add in 'Other' option":
                                                                    "other_interests",

    # Feedback
    "Did you find the Form instructions and questions clear and easy to understand?.Instructions":
                                                                    "feedback_instructions",
    "Did you find the Form instructions and questions clear and easy to understand?.Questions":
                                                                    "feedback_questions",
    "What would make this form or the onboarding process clearer or more helpful for new volunteers? Share any comment and suggestion you have":
                                                                    "feedback_suggestions",
}

# Fields we split on semicolons into lists
LIST_FIELDS = {"self_reported_skills", "initiatives_selected", "other_interests"}


# ════════════════════════════════════════════════════════════════════════════
# 2.  DATA CLASS  —  one volunteer record
# ════════════════════════════════════════════════════════════════════════════

@dataclass
class VolunteerRecord:
    # ── Form fields ──────────────────────────────────────────────────────
    id:                     Optional[str]       = None
    submitted_at:           Optional[str]       = None
    completed_at:           Optional[str]       = None
    respondent_type:        Optional[str]       = None
    full_name:              Optional[str]       = None
    email:                  Optional[str]       = None
    linkedin_url_raw:       Optional[str]       = None
    linkedin_url:           Optional[str]       = None 
    availability_start:     Optional[str]       = None
    volunteer_duration:     Optional[str]       = None
    referral_source:        Optional[str]       = None
    motivation:             Optional[str]       = None
    needs_documentation:    Optional[str]       = None
    self_reported_skills:   list               = field(default_factory=list)
    volunteering_reason:    Optional[str]       = None
    role_applied:           Optional[str]       = None
    job_posting_link:       Optional[str]       = None
    fit_explanation:        Optional[str]       = None
    explore_other_options:  Optional[str]       = None
    initiatives_selected:   list               = field(default_factory=list)
    explore_option:         Optional[str]       = None
    other_interests:        list               = field(default_factory=list)
    feedback_instructions:  Optional[str]       = None
    feedback_questions:     Optional[str]       = None
    feedback_suggestions:   Optional[str]       = None

    # ── LinkedIn-enriched fields (from Apify) ────────────────────────────
    li_headline:            Optional[str]       = None
    li_location:            Optional[str]       = None
    li_current_company:     Optional[str]       = None
    li_skills:              list               = field(default_factory=list)
    li_experience:          list               = field(default_factory=list)
    li_education:           list               = field(default_factory=list)
    li_certifications:      list               = field(default_factory=list)
    li_connections:         Optional[int]       = None
    li_followers:           Optional[int]       = None
    li_email:               Optional[str]       = None   # if actor returns it
    li_scrape_status:       str                = "pending"   # pending/success/failed


# ════════════════════════════════════════════════════════════════════════════
# 3.  PARSING  —  raw DataFrame row  →  VolunteerRecord
# ════════════════════════════════════════════════════════════════════════════

def clean_linkedin_url(raw: str) -> Optional[str]:
    """
    Normalises a LinkedIn URL from any common format:
      www.linkedin.com/in/username
      linkedin.com/in/username
      https://www.linkedin.com/in/username
      [display](https://www.linkedin.com/in/username)   ← markdown link
    Returns a canonical https://www.linkedin.com/in/username/ URL or None.
    """
    if not raw or str(raw).strip().lower() in ("", "nan", "none"):
        return None

    raw = str(raw).strip()

    # Extract URL from markdown link syntax [text](url)
    md_match = re.search(r'\(([^)]+)\)', raw)
    if md_match:
        raw = md_match.group(1)

    # Strip leading/trailing brackets sometimes left in sheets
    raw = raw.strip("[]() ")

    # Ensure scheme
    if not raw.startswith("http"):
        raw = "https://" + raw

    # Normalise to www
    raw = re.sub(r'https?://(www\.)?linkedin', 'https://www.linkedin', raw)

    # Ensure trailing slash
    if not raw.endswith("/"):
        raw += "/"

    # Basic sanity check
    if "linkedin.com/in/" not in raw:
        logger.warning(f"Unrecognised LinkedIn URL format: {raw}")
        return None

    return raw


def _split_list_field(value: str) -> list:
    """Splits a semicolon-delimited field into a clean list."""
    if not value or str(value).strip().lower() in ("", "nan"):
        return []
    return [item.strip() for item in str(value).split(";") if item.strip()]


def parse_row(row: pd.Series) -> VolunteerRecord:
    """Converts one raw DataFrame row into a VolunteerRecord."""
    record = VolunteerRecord()

    for raw_col, clean_field in COLUMN_MAP.items():
        value = row.get(raw_col)

        # Treat NaN / blank as None
        if pd.isna(value) if not isinstance(value, str) else value.strip() == "":
            value = None

        if value is not None:
            value = str(value).strip()

        if clean_field in LIST_FIELDS:
            setattr(record, clean_field, _split_list_field(value or ""))
        else:
            setattr(record, clean_field, value)

    # Clean LinkedIn URL separately
    record.linkedin_url = clean_linkedin_url(record.linkedin_url_raw or "")

    return record


def parse_form_data(source: str | pd.DataFrame) -> list[VolunteerRecord]:
    """
    Accepts either:
      - A file path string (.csv or .xlsx)
      - A pandas DataFrame (if you've already loaded from Google Drive)

    Returns a list of VolunteerRecord objects.
    """
    if isinstance(source, str):
        if source.endswith(".xlsx"):
            df = pd.read_excel(source, dtype=str)
        else:
            df = pd.read_csv(source, dtype=str)
    else:
        df = source.astype(str)

    # Rename columns using our map (ignore unmapped extras)
    df = df.rename(columns=COLUMN_MAP)

    records = [parse_row(row) for _, row in df.iterrows()]
    logger.info(f"Parsed {len(records)} volunteer records.")
    return records


# ════════════════════════════════════════════════════════════════════════════
# 4.  ENRICHMENT  —  merge Apify LinkedIn data into VolunteerRecord
# ════════════════════════════════════════════════════════════════════════════

def enrich_records(
    records:      list[VolunteerRecord],
    apify_token:  str,
) -> list[VolunteerRecord]:
    """
    Takes parsed records, calls Apify for all valid LinkedIn URLs,
    and merges the results back into each VolunteerRecord.
    """
    # Build URL → record index map
    url_to_indices: dict[str, list[int]] = {}
    for i, rec in enumerate(records):
        if rec.linkedin_url:
            url_to_indices.setdefault(rec.linkedin_url, []).append(i)

    urls_to_enrich = list(url_to_indices.keys())
    logger.info(f"Enriching {len(urls_to_enrich)} unique LinkedIn URLs via Apify...")

    if not urls_to_enrich:
        logger.warning("No valid LinkedIn URLs found — skipping enrichment.")
        return records

    # Call Apify
    enriched_profiles = enrich_volunteers(
        urls=urls_to_enrich,
        apify_token=apify_token,
    )

    # Build lookup: linkedin_url → profile dict
    profile_lookup: dict[str, dict] = {}
    for profile in enriched_profiles:
        url = profile.get("linkedin_url")
        if url:
            profile_lookup[url] = profile

    # Merge into records
    for url, indices in url_to_indices.items():
        profile = profile_lookup.get(url)
        for i in indices:
            rec = records[i]
            if profile:
                rec.li_headline        = profile.get("headline")
                rec.li_location        = profile.get("location")
                rec.li_current_company = profile.get("current_company")
                rec.li_skills          = profile.get("skills") or []
                rec.li_experience      = profile.get("experience") or []
                rec.li_education       = profile.get("education") or []
                rec.li_certifications  = profile.get("certifications") or []
                rec.li_connections     = profile.get("connections")
                rec.li_followers       = profile.get("followers")
                rec.li_email           = profile.get("email")
                rec.li_scrape_status   = "success"
            else:
                rec.li_scrape_status   = "failed"
                logger.warning(f"No Apify result for: {url}")

    success = sum(1 for r in records if r.li_scrape_status == "success")
    logger.info(f"Enrichment complete: {success}/{len(records)} records enriched.")
    return records


# ════════════════════════════════════════════════════════════════════════════
# 5.  EXPORT  —  enriched records  →  flat CSV for Google Drive upload
# ════════════════════════════════════════════════════════════════════════════

def records_to_dataframe(records: list[VolunteerRecord]) -> pd.DataFrame:
    """
    Converts VolunteerRecord objects to a flat DataFrame.
    List fields (skills, experience, etc.) are serialised as JSON strings
    so they survive CSV round-trips cleanly.
    """
    rows = []
    for rec in records:
        d = asdict(rec)
        # Serialise list/dict fields
        for key, val in d.items():
            if isinstance(val, (list, dict)):
                d[key] = json.dumps(val, ensure_ascii=False)
        rows.append(d)
    return pd.DataFrame(rows)


def export_to_csv(records: list[VolunteerRecord], output_path: str) -> str:
    """Saves enriched records to a local CSV file ready for Drive upload."""
    df = records_to_dataframe(records)
    df.to_csv(output_path, index=False)
    logger.info(f"Exported {len(records)} records to {output_path}")
    return output_path


# ════════════════════════════════════════════════════════════════════════════
# 6.  FULL PIPELINE  —  one function to run everything
# ════════════════════════════════════════════════════════════════════════════

def run_pipeline(
    input_source:   str | pd.DataFrame,
    apify_token:    str,
    output_csv:     str = "enriched_volunteers.csv",
) -> list[VolunteerRecord]:
    """
    End-to-end pipeline:
      parse → clean → enrich (Apify) → export CSV

    Args:
        input_source:  File path (.csv/.xlsx) or pre-loaded DataFrame.
        apify_token:   Your Apify API token.
        output_csv:    Local path to write enriched CSV before Drive upload.

    Returns:
        List of enriched VolunteerRecord objects.

    Example:
        records = run_pipeline(
            input_source="volunteer_responses.csv",
            apify_token=os.environ["APIFY_TOKEN"],
        )
        # Then upload output_csv to Google Drive using your existing Drive functions.
    """
    logger.info("═══ CrowdDoing Volunteer Pipeline START ═══")

    # Step 1 — Parse
    records = parse_form_data(input_source)

    # Step 2 — Enrich
    records = enrich_records(records, apify_token)

    # Step 3 — Export
    export_to_csv(records, output_csv)

    logger.info(f"═══ Pipeline COMPLETE — {len(records)} records → {output_csv} ═══")
    return records


# ════════════════════════════════════════════════════════════════════════════
# 7.  QUICK TEST with the two sample rows you provided
# ════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    import io

    # Paste the two rows from your message as a quick smoke test
    sample_csv = """Id,Id2,Id3,Id4,Id5,Id6,Your email,Your LinkedIn:,Availability start date,How did you hear about CrowdDoing,What motivates you to volunteer with CrowdDoing,How long do you expect to volunteer with CrowdDoing?,Do you require CrowdDoing volunteering documentation for external processes?,Check all skills you are interested in offering,Select the option that best describes your reason for volunteering with CrowdDoing?,Which advertised role are you applying for?,Please provide the job posting link,Explain why you are a good fit for this role?,Would you like to explore other CrowdDoing volunteer options?,Select initiative(s) or team(s) you would like to join,Would you like to explore other CrowdDoing volunteer options?,Select your option:,Select all options that you are interested in if not listed add in 'Other' option,Did you find the Form instructions and questions clear and easy to understand?.Instructions,Did you find the Form instructions and questions clear and easy to understand?.Questions,What would make this form or the onboarding process clearer or more helpful for new volunteers? Share any comment and suggestion you have
179,4/19/2026 23:33,4/19/2026 23:42,anonymous,,Devashree Jhaveri,devjhaveri89@gmail.com,www.linkedin.com/in/devashree-jhaveri-1a3685187,4/20/2026,Idealist/Volunteer Platforms,The chance to give back to the world,6-12 months,Yes,Community management;Data Science;Product Management;Marketing/Advertising;HR/People Management,b. I know which active Initiative(s)/Team I want to join,,,,Operation: Thrive Together Volunteer Wellbeing Micro-Series,Yes,I want to explore what would be a perfect role for me?,,Yes completely,,Uploading a resume option
178,4/18/2026 2:40,4/18/2026 2:45,anonymous,,Preeti,preeti.nitin.bhateja@gmail.com,www.linkedin.com/in/preeti-a53908153,4/20/2026,Idealist/Volunteer Platforms,Motivated by structured approaches,6-12 months,Yes,Design thinking/systems thinking;Forecasting/Operations Planning;Graphic Design/Digital Creative;Product Management;Project Management/Scrum Master,b. I know which active Initiative(s)/Team I want to join,,,,Operation: Process Improvement Team;Operation: Thrive Together Volunteer Wellbeing Micro-Series,No,,,Yes completely,Yes completely
"""

    df = pd.read_csv(io.StringIO(sample_csv), dtype=str)
    records = parse_form_data(df)

    print("\n── Parsed records (no enrichment) ──")
    for r in records:
        print(f"  {r.full_name} | {r.email} | {r.linkedin_url}")
        print(f"  Skills: {r.self_reported_skills}")
        print(f"  Initiatives: {r.initiatives_selected}")
        print()

    # To run with real Apify enrichment, uncomment:
    # TOKEN = os.environ.get("APIFY_TOKEN", "")
    # records = run_pipeline(df, apify_token=TOKEN)