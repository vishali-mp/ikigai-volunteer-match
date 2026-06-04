"""
mcp_enrich_tool.py
──────────────────
Wraps apify_linkedin_enricher.py as a FastMCP tool so your LLM agent can call
`enrich_linkedin_profiles` as part of the CrowdDoing volunteer pipeline.

Setup:
    pip install fastmcp requests

    export APIFY_TOKEN="apify_api_xxxx"

Run:
    python mcp_enrich_tool.py
"""

import os
import json
import logging
from fastmcp import FastMCP
from apify_linkedin_enricher import enrich_volunteers

logging.basicConfig(level=logging.INFO)

mcp   = FastMCP("CrowdDoing LinkedIn Enricher")
TOKEN = os.environ.get("APIFY_TOKEN", "")


@mcp.tool()
def enrich_linkedin_profiles(linkedin_urls: list[str]) -> str:
    """
    Enriches a list of LinkedIn profile URLs using the Apify scraper.

    Accepts a list of public LinkedIn profile URLs (extracted from volunteer
    application forms) and returns structured JSON containing each volunteer's
    name, headline, current company, skills, experience, and education.

    Args:
        linkedin_urls: List of LinkedIn URLs, e.g.
                       ["https://www.linkedin.com/in/jane-doe/"]

    Returns:
        JSON string: list of volunteer profile objects, or an error message.
    """
    if not TOKEN:
        return json.dumps({"error": "APIFY_TOKEN environment variable not set."})

    if not linkedin_urls:
        return json.dumps({"error": "No LinkedIn URLs provided."})

    try:
        profiles = enrich_volunteers(
            urls=linkedin_urls,
            apify_token=TOKEN,
            batch_size=50,
        )
        return json.dumps(profiles, indent=2, default=str)

    except Exception as exc:
        logging.error(f"[MCP tool] enrich_linkedin_profiles failed: {exc}")
        return json.dumps({"error": str(exc)})


if __name__ == "__main__":
    mcp.run()
