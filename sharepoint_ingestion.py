"""
sharepoint_ingestion.py
───────────────────────
Downloads the CrowdDoing volunteer application .xlsx from Azure SharePoint
using the Microsoft Graph API, and returns a pandas DataFrame ready for
the volunteer_pipeline.py enrichment step.

Auth method: App-only (client credentials) — no user login needed.
             Requires an Azure AD App Registration with Sites.Read.All permission.

Setup (one-time — do this in Azure Portal):
  1. Azure Portal → Azure Active Directory → App registrations → New registration
  2. Note your:  TENANT_ID, CLIENT_ID
  3. Certificates & secrets → New client secret → note CLIENT_SECRET
  4. API permissions → Add → Microsoft Graph → Application → Sites.Read.All → Grant admin consent

Environment variables (put in .env or your secret manager):
  AZURE_TENANT_ID      = "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
  AZURE_CLIENT_ID      = "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
  AZURE_CLIENT_SECRET  = "your-client-secret"
  SHAREPOINT_HOST      = "yourorg.sharepoint.com"
  SHAREPOINT_SITE_NAME = "CrowdDoing"          # the site name in the URL
  SHAREPOINT_FILE_PATH = "Shared Documents/Volunteer Applications/responses.xlsx"

Dependencies:
  pip install requests pandas openpyxl msal
"""

import io
import os
import logging
import requests
import pandas as pd
import msal

logger = logging.getLogger(__name__)


# ════════════════════════════════════════════════════════════════════════════
# 1.  AUTH  —  get an access token via client credentials (app-only)
# ════════════════════════════════════════════════════════════════════════════

def get_access_token(
    tenant_id:     str,
    client_id:     str,
    client_secret: str,
) -> str:
    """
    Obtains a Microsoft Graph access token using MSAL client credentials flow.
    Token is cached in memory by MSAL for its lifetime (~1 hour).

    Args:
        tenant_id:     Azure AD tenant ID (from App Registration overview).
        client_id:     App (client) ID from Azure AD App Registration.
        client_secret: Client secret value (not the secret ID).

    Returns:
        Bearer token string.

    Raises:
        RuntimeError: If token acquisition fails.
    """
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    scope     = ["https://graph.microsoft.com/.default"]

    app = msal.ConfidentialClientApplication(
        client_id,
        authority=authority,
        client_credential=client_secret,
    )

    result = app.acquire_token_for_client(scopes=scope)

    if "access_token" not in result:
        error = result.get("error_description", result.get("error", "Unknown error"))
        raise RuntimeError(f"[SharePoint] Failed to get access token: {error}")

    logger.info("[SharePoint] Access token acquired successfully.")
    return result["access_token"]


# ════════════════════════════════════════════════════════════════════════════
# 2.  SITE LOOKUP  —  resolve SharePoint site name → site ID
# ════════════════════════════════════════════════════════════════════════════

def get_site_id(
    token:           str,
    sharepoint_host: str,
    site_name:       str,
) -> str:
    """
    Looks up the Graph site ID for a given SharePoint site.

    Args:
        token:           Bearer token from get_access_token().
        sharepoint_host: e.g. "yourorg.sharepoint.com"
        site_name:       The site name from the URL, e.g. "CrowdDoing"
                         (from https://yourorg.sharepoint.com/sites/CrowdDoing)

    Returns:
        Site ID string (used in subsequent Graph API calls).
    """
    url     = f"https://graph.microsoft.com/v1.0/sites/{sharepoint_host}:/sites/{site_name}"
    headers = {"Authorization": f"Bearer {token}"}

    resp = requests.get(url, headers=headers, timeout=15)

    if resp.status_code != 200:
        raise RuntimeError(
            f"[SharePoint] Could not resolve site '{site_name}'. "
            f"Status: {resp.status_code} | {resp.text}"
        )

    site_id = resp.json()["id"]
    logger.info(f"[SharePoint] Resolved site '{site_name}' → site_id={site_id}")
    return site_id


# ════════════════════════════════════════════════════════════════════════════
# 3.  FILE DOWNLOAD  —  download .xlsx bytes from SharePoint
# ════════════════════════════════════════════════════════════════════════════

def download_xlsx_bytes(
    token:     str,
    site_id:   str,
    file_path: str,
) -> bytes:
    """
    Downloads an Excel file from SharePoint and returns its raw bytes.

    Args:
        token:     Bearer token.
        site_id:   Graph site ID from get_site_id().
        file_path: Path relative to the drive root, e.g.
                   "Shared Documents/Volunteer Applications/responses.xlsx"

    Returns:
        Raw .xlsx file bytes.
    """
    # Encode the file path for the Graph API
    encoded_path = file_path.replace(" ", "%20")
    url = (
        f"https://graph.microsoft.com/v1.0/sites/{site_id}"
        f"/drive/root:/{encoded_path}:/content"
    )
    headers = {"Authorization": f"Bearer {token}"}

    logger.info(f"[SharePoint] Downloading: {file_path}")
    resp = requests.get(url, headers=headers, timeout=60)

    if resp.status_code != 200:
        raise RuntimeError(
            f"[SharePoint] Failed to download file '{file_path}'. "
            f"Status: {resp.status_code} | {resp.text}"
        )

    logger.info(f"[SharePoint] Downloaded {len(resp.content):,} bytes.")
    return resp.content


# ════════════════════════════════════════════════════════════════════════════
# 4.  LIST FILES  —  find all .xlsx files in a SharePoint folder
# ════════════════════════════════════════════════════════════════════════════

def list_xlsx_files(
    token:       str,
    site_id:     str,
    folder_path: str = "Shared Documents",
) -> list[dict]:
    """
    Lists all .xlsx files in a SharePoint folder.
    Useful if new volunteer batches are dropped as separate files.

    Args:
        token:       Bearer token.
        site_id:     Graph site ID.
        folder_path: Folder path relative to drive root.

    Returns:
        List of dicts with keys: name, id, size, lastModifiedDateTime, webUrl
    """
    encoded = folder_path.replace(" ", "%20")
    url = (
        f"https://graph.microsoft.com/v1.0/sites/{site_id}"
        f"/drive/root:/{encoded}:/children"
    )
    headers = {"Authorization": f"Bearer {token}"}

    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()

    items = resp.json().get("value", [])
    xlsx_files = [
        {
            "name":                 item["name"],
            "id":                   item["id"],
            "size":                 item.get("size"),
            "lastModifiedDateTime": item.get("lastModifiedDateTime"),
            "webUrl":               item.get("webUrl"),
        }
        for item in items
        if item["name"].endswith(".xlsx")
    ]

    logger.info(f"[SharePoint] Found {len(xlsx_files)} .xlsx file(s) in '{folder_path}'.")
    return xlsx_files


# ════════════════════════════════════════════════════════════════════════════
# 5.  UPLOAD  —  write enriched CSV back to SharePoint
# ════════════════════════════════════════════════════════════════════════════

def upload_csv_to_sharepoint(
    token:           str,
    site_id:         str,
    local_csv_path:  str,
    dest_folder:     str = "Shared Documents/Volunteer Applications/Processed",
) -> str:
    """
    Uploads a local CSV file back to a SharePoint folder.
    Used as the final step after enrichment to store results in Drive.

    Args:
        token:          Bearer token.
        site_id:        Graph site ID.
        local_csv_path: Local path to the enriched CSV file.
        dest_folder:    Destination folder path in SharePoint.

    Returns:
        Web URL of the uploaded file.
    """
    filename     = os.path.basename(local_csv_path)
    encoded_dest = f"{dest_folder}/{filename}".replace(" ", "%20")
    url = (
        f"https://graph.microsoft.com/v1.0/sites/{site_id}"
        f"/drive/root:/{encoded_dest}:/content"
    )
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type":  "text/csv",
    }

    with open(local_csv_path, "rb") as f:
        resp = requests.put(url, headers=headers, data=f, timeout=60)

    if resp.status_code not in (200, 201):
        raise RuntimeError(
            f"[SharePoint] Upload failed for '{filename}'. "
            f"Status: {resp.status_code} | {resp.text}"
        )

    web_url = resp.json().get("webUrl", "")
    logger.info(f"[SharePoint] Uploaded '{filename}' → {web_url}")
    return web_url


# ════════════════════════════════════════════════════════════════════════════
# 6.  PUBLIC ENTRYPOINT  —  one call to load the DataFrame
# ════════════════════════════════════════════════════════════════════════════

def load_volunteer_xlsx(
    tenant_id:      str  = None,
    client_id:      str  = None,
    client_secret:  str  = None,
    sharepoint_host:str  = None,
    site_name:      str  = None,
    file_path:      str  = None,
    sheet_name:     str  = None,   # None = first sheet
) -> pd.DataFrame:
    """
    Downloads the volunteer application .xlsx from SharePoint and returns
    a pandas DataFrame ready to pass into volunteer_pipeline.parse_form_data().

    All args fall back to environment variables if not passed explicitly.

    Args:
        tenant_id:       Azure AD tenant ID.        (env: AZURE_TENANT_ID)
        client_id:       Azure AD app client ID.    (env: AZURE_CLIENT_ID)
        client_secret:   Azure AD client secret.    (env: AZURE_CLIENT_SECRET)
        sharepoint_host: e.g. "yourorg.sharepoint.com" (env: SHAREPOINT_HOST)
        site_name:       SharePoint site name.      (env: SHAREPOINT_SITE_NAME)
        file_path:       Path to .xlsx in Drive.    (env: SHAREPOINT_FILE_PATH)
        sheet_name:      Sheet to read (default: first sheet).

    Returns:
        pd.DataFrame with raw volunteer form responses.

    Example:
        df = load_volunteer_xlsx()   # reads all config from env vars
        records = parse_form_data(df)
    """
    # Fall back to env vars
    tenant_id      = tenant_id      or os.environ["AZURE_TENANT_ID"]
    client_id      = client_id      or os.environ["AZURE_CLIENT_ID"]
    client_secret  = client_secret  or os.environ["AZURE_CLIENT_SECRET"]
    sharepoint_host= sharepoint_host or os.environ["SHAREPOINT_HOST"]
    site_name      = site_name      or os.environ["SHAREPOINT_SITE_NAME"]
    file_path      = file_path      or os.environ["SHAREPOINT_FILE_PATH"]

    token   = get_access_token(tenant_id, client_id, client_secret)
    site_id = get_site_id(token, sharepoint_host, site_name)
    xlsx    = download_xlsx_bytes(token, site_id, file_path)

    df = pd.read_excel(io.BytesIO(xlsx), sheet_name=sheet_name, dtype=str)
    logger.info(f"[SharePoint] Loaded DataFrame: {df.shape[0]} rows × {df.shape[1]} cols.")
    return df


# ════════════════════════════════════════════════════════════════════════════
# 7.  FULL PIPELINE INTEGRATION  —  SharePoint → enrich → SharePoint
# ════════════════════════════════════════════════════════════════════════════

def run_full_pipeline_from_sharepoint(
    apify_token:    str,
    output_csv:     str = "enriched_volunteers.csv",
    upload_back:    bool = True,
) -> list:
    """
    Complete end-to-end runner:
      1. Pull .xlsx from SharePoint
      2. Parse & enrich via Apify
      3. Export CSV locally
      4. Upload enriched CSV back to SharePoint

    Args:
        apify_token:  Your Apify API token (env: APIFY_TOKEN).
        output_csv:   Local temp file path for the enriched CSV.
        upload_back:  Whether to upload the result back to SharePoint.

    Returns:
        List of enriched VolunteerRecord objects.
    """
    from volunteer_pipeline import run_pipeline   # avoid circular import at module level

    # Step 1 — Load from SharePoint
    df = load_volunteer_xlsx()

    # Step 2 & 3 — Parse + Enrich + Export CSV
    records = run_pipeline(
        input_source=df,
        apify_token=apify_token,
        output_csv=output_csv,
    )

    # Step 4 — Upload enriched CSV back to SharePoint
    if upload_back:
        tenant_id     = os.environ["AZURE_TENANT_ID"]
        client_id     = os.environ["AZURE_CLIENT_ID"]
        client_secret = os.environ["AZURE_CLIENT_SECRET"]
        sp_host       = os.environ["SHAREPOINT_HOST"]
        site_name     = os.environ["SHAREPOINT_SITE_NAME"]

        token   = get_access_token(tenant_id, client_id, client_secret)
        site_id = get_site_id(token, sp_host, site_name)
        url     = upload_csv_to_sharepoint(token, site_id, output_csv)
        logger.info(f"[Pipeline] Enriched data available at: {url}")

    return records


# ════════════════════════════════════════════════════════════════════════════
# 8.  CLI ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

    import os
    APIFY_TOKEN = os.environ.get("APIFY_TOKEN", "")

    if not APIFY_TOKEN:
        print("Set APIFY_TOKEN environment variable first.")
    else:
        records = run_full_pipeline_from_sharepoint(apify_token=APIFY_TOKEN)
        print(f"\nDone! {len(records)} volunteers processed.")
