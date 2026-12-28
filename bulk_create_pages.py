import html
import os
import re
import time
from datetime import date, datetime
from dotenv import load_dotenv
import openpyxl
import pandas as pd
import requests
from requests.auth import HTTPBasicAuth
import yaml

# ==================== 1. LOAD .ENV ====================
load_dotenv()

CONFLUENCE_BASE_URL = os.getenv("CONFLUENCE_BASE_URL", "").rstrip("/")
EMAIL = os.getenv("EMAIL", "")
API_TOKEN = os.getenv("API_TOKEN", "")

if not all([CONFLUENCE_BASE_URL, EMAIL, API_TOKEN]):
    raise ValueError(
        "Missing required environment variables in .env file: "
        "CONFLUENCE_BASE_URL, EMAIL, and API_TOKEN must all be set."
    )

# ==================== 2. LOAD CONFIG.YAML ====================
CONFIG_FILE = "config.yaml"

if not os.path.exists(CONFIG_FILE):
    raise FileNotFoundError(f"Configuration file '{CONFIG_FILE}' not found.")

with open(CONFIG_FILE, "r", encoding="utf-8") as f:
    config = yaml.safe_load(f) or {}

confluence_cfg = config.get("confluence", {}) or {}
SPACE_ID = str(confluence_cfg.get("space_id", ""))
PARENT_PAGE_ID = str(confluence_cfg.get("parent_page_id", ""))

if not SPACE_ID or not PARENT_PAGE_ID:
    raise ValueError("Missing 'space_id' or 'parent_page_id' under 'confluence:' in config.yaml.")

file_cfg = config.get("file", {}) or {}
EXCEL_FILE_PATH = file_cfg.get("excel_path", "")
CONFIGURED_TITLE_COL = file_cfg.get("title_column", "")

if not EXCEL_FILE_PATH or not os.path.exists(EXCEL_FILE_PATH):
    raise FileNotFoundError(f"Excel file not found at path: '{EXCEL_FILE_PATH}'")

def clean_string(val):
    """Replaces non-breaking spaces and strips whitespace."""
    if pd.isna(val) or val is None:
        return ""
    return str(val).replace("\xa0", " ").strip()

def normalize_key(key):
    """Normalizes keys for flexible matching."""
    return clean_string(key).lower().replace("_", "-").replace(" ", "-")

raw_metadata = (
    config.get("metadata")
    or config.get("metadata_column_keys")
    or config.get("meta_data")
    or {}
)

if isinstance(raw_metadata, dict):
    CONFIG_METADATA = raw_metadata
elif isinstance(raw_metadata, list):
    CONFIG_METADATA = {}
    for item in raw_metadata:
        if isinstance(item, dict):
            CONFIG_METADATA.update(item)
        elif isinstance(item, str):
            CONFIG_METADATA[item] = ""
else:
    CONFIG_METADATA = {}

CONFIG_PAGE_OWNER = clean_string(
    config.get("page_owner")
    or config.get("page-owner")
    or config.get("default_page_owner")
    or confluence_cfg.get("page_owner")
    or confluence_cfg.get("page-owner")
    or ""
)

if CONFIG_PAGE_OWNER:
    owner_key_found = False
    for k in CONFIG_METADATA.keys():
        if normalize_key(k) in ("page-owner", "owner"):
            if not clean_string(CONFIG_METADATA[k]):
                CONFIG_METADATA[k] = CONFIG_PAGE_OWNER
            owner_key_found = True
            break
    if not owner_key_found:
        CONFIG_METADATA["page-owner"] = CONFIG_PAGE_OWNER

print(f"Loaded {len(CONFIG_METADATA)} metadata fields from config.yaml: {list(CONFIG_METADATA.keys())}")

# ==================== 3. CONFLUENCE API HELPER ====================
AUTH = HTTPBasicAuth(EMAIL, API_TOKEN)
HEADERS = {
    "Accept": "application/json",
    "Content-Type": "application/json"
}

USER_ACCOUNT_ID_CACHE = {}

def resolve_user_account_id(user_identifier):
    """
    Resolves an account ID, 'auto'/'me', display name, or email to an Atlassian Account ID.
    """
    user_str = clean_string(user_identifier).lstrip("@").strip()
    if not user_str:
        return ""

    if user_str in USER_ACCOUNT_ID_CACHE:
        return USER_ACCOUNT_ID_CACHE[user_str]

    # 1. Direct Atlassian Account ID format (e.g. 712020:3f979656-...)
    is_account_id = (" " not in user_str) and ("@" not in user_str) and (":" in user_str or len(user_str) >= 24)
    if is_account_id:
        USER_ACCOUNT_ID_CACHE[user_str] = user_str
        return user_str

    # 2. 'auto', 'me', 'current', or matching the authenticated email -> fetch current user
    if user_str.lower() in ("auto", "me", "current", "self") or user_str.lower() == EMAIL.lower():
        try:
            curr_url = f"{CONFLUENCE_BASE_URL}/wiki/rest/api/user/current"
            res = requests.get(curr_url, auth=AUTH, headers=HEADERS, timeout=10)
            if res.status_code == 200:
                acc_id = res.json().get("accountId")
                if acc_id:
                    print(f"Resolved current user '{user_str}' to Account ID: {acc_id}")
                    USER_ACCOUNT_ID_CACHE[user_str] = acc_id
                    return acc_id
        except Exception as e:
            print(f"Notice: Current user lookup issue: {e}")

    # 3. Confluence Cloud CQL User Search endpoint
    try:
        search_url = f"{CONFLUENCE_BASE_URL}/wiki/rest/api/search/user"
        cql_query = f'user.fullname ~ "{user_str}"'
        res = requests.get(search_url, params={"cql": cql_query}, auth=AUTH, headers=HEADERS, timeout=10)
        if res.status_code == 200:
            data = res.json()
            results = data.get("results", [])
            for item in results:
                user_obj = item.get("user", item) if isinstance(item, dict) else {}
                acc_id = user_obj.get("accountId")
                display_name = user_obj.get("displayName", user_str)
                if acc_id:
                    print(f"Resolved page-owner '{user_str}' to Account ID: {acc_id} ({display_name})")
                    USER_ACCOUNT_ID_CACHE[user_str] = acc_id
                    return acc_id
    except Exception as e:
        print(f"Notice: Confluence user search for '{user_str}' encountered an issue: {e}")

    # 4. Atlassian site-wide user search fallback
    try:
        site_base = CONFLUENCE_BASE_URL.replace("/wiki", "")
        jira_search_url = f"{site_base}/rest/api/3/user/search"
        res = requests.get(jira_search_url, params={"query": user_str}, auth=AUTH, headers=HEADERS, timeout=10)
        if res.status_code == 200:
            users = res.json()
            if isinstance(users, list) and users:
                acc_id = users[0].get("accountId")
                if acc_id:
                    print(f"Resolved page-owner '{user_str}' via site user search to: {acc_id}")
                    USER_ACCOUNT_ID_CACHE[user_str] = acc_id
                    return acc_id
    except Exception as e:
        pass

    # Fallback to original string if unresolvable
    USER_ACCOUNT_ID_CACHE[user_str] = user_str
    return user_str

def format_cell_value(val):
    """Formats values into clean strings, handling dates and nulls."""
    if pd.isna(val) or val is None:
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    return clean_string(val)

def build_page_properties_macro(metadata_dict):
    """
    Builds the Confluence Page Properties macro table (storage format).
    """
    if not metadata_dict:
        return ""

    rows_html = []
    today_str = datetime.today().strftime("%Y-%m-%d")

    for raw_key, raw_val in metadata_dict.items():
        key_label = clean_string(raw_key)
        norm_key = normalize_key(raw_key)
        val = clean_string(raw_val)

        # Dynamic date resolution only for date fields
        if any(w in norm_key for w in ("date", "updated", "reviewed", "approved", "effective")):
            if val.lower() in ("auto", "today"):
                val = today_str

        # Render Page Owner (matches LMNOP storage format)
        if norm_key in ("page-owner", "owner"):
            resolved_id = resolve_user_account_id(val) if val else resolve_user_account_id("auto")
            if resolved_id and " " not in resolved_id and "@" not in resolved_id:
                val_html = f'<ac:link><ri:user ri:account-id="{html.escape(resolved_id)}" /></ac:link>'
            elif val:
                val_html = html.escape(val)
            else:
                val_html = ""
        elif re.match(r"^\d{4}-\d{2}-\d{2}$", val):
            val_html = f'<time datetime="{html.escape(val)}" />'
        elif val:
            val_html = html.escape(val)
        else:
            val_html = ""

        td_html = f"<p>{val_html}</p>" if val_html else "<p />"
        th_html = f"<p><strong>{html.escape(key_label)}</strong></p>"

        rows_html.append(f"<tr><th>{th_html}</th><td>{td_html}</td></tr>")

    table_body = "".join(rows_html)
    return (
        '<ac:structured-macro ac:name="details" ac:schema-version="1">'
        '<ac:rich-text-body>'
        f"<table><tbody>{table_body}</tbody></table>"
        "</ac:rich-text-body>"
        "</ac:structured-macro>"
    )

def build_facility_data_table(row_data):
    """
    Builds the 2-column Name/Value facility data table.
    """
    rows_html = []
    for col_name, val in row_data.items():
        display_col = clean_string(col_name)
        display_val = format_cell_value(val)
        rows_html.append(
            f"<tr><td><p>{html.escape(display_col)}</p></td><td><p>{html.escape(display_val)}</p></td></tr>"
        )

    table_rows = "".join(rows_html)
    return (
        "<table>"
        "<thead>"
        "<tr><th><p><strong>Name</strong></p></th><th><p><strong>Value</strong></p></th></tr>"
        "</thead>"
        f"<tbody>{table_rows}</tbody>"
        "</table>"
    )

def build_page_body_storage(metadata_dict, row_data):
    """
    Combines the Page Properties macro and the facility details table.
    """
    parts = []
    if metadata_dict:
        parts.append(build_page_properties_macro(metadata_dict))
    if row_data:
        parts.append(build_facility_data_table(row_data))
    return "".join(parts)

def create_confluence_page(title, body_storage):
    """
    Creates a new page under PARENT_PAGE_ID using the Confluence Cloud REST API v2.
    """
    url = f"{CONFLUENCE_BASE_URL}/wiki/api/v2/pages"
    payload = {
        "spaceId": SPACE_ID,
        "status": "current",
        "title": title,
        "parentId": PARENT_PAGE_ID,
        "body": {
            "representation": "storage",
            "value": body_storage
        }
    }

    response = requests.post(url, json=payload, auth=AUTH, headers=HEADERS)

    if response.status_code in (200, 201):
        page_data = response.json()
        return True, page_data.get("id"), None
    elif response.status_code == 400 and "already exists" in response.text.lower():
        return False, None, "Page with this title already exists"
    else:
        return False, None, f"HTTP {response.status_code}: {response.text}"

# ==================== 4. MAIN PROCESSING LOGIC ====================
def main():
    print(f"Reading Excel file: {EXCEL_FILE_PATH}")
    df = pd.read_excel(EXCEL_FILE_PATH)

    if df.empty:
        print("Excel file is empty. No pages to create.")
        return

    print(f"Found {len(df)} rows in Excel sheet.")

    title_col = None
    if CONFIGURED_TITLE_COL:
        for col in df.columns:
            if normalize_key(col) == normalize_key(CONFIGURED_TITLE_COL):
                title_col = col
                break

    if not title_col:
        for col in df.columns:
            norm = normalize_key(col)
            if norm in ("facility-name", "facility", "facilityname", "page-title", "title", "account-name"):
                title_col = col
                break

    if not title_col:
        title_col = df.columns[0]
        print(f"Notice: Auto-identifying title column failed. Using first column: '{title_col}'")
    else:
        print(f"Using '{title_col}' as page title column.")

    created_count = 0
    skipped_count = 0
    error_count = 0

    for idx, row in df.iterrows():
        raw_title = clean_string(row[title_col])
        if not raw_title:
            print(f"Row {idx + 2}: Skipping (empty title).")
            skipped_count += 1
            continue

        metadata_dict = dict(CONFIG_METADATA)

        excel_col_map = {normalize_key(c): c for c in df.columns}
        for meta_k in metadata_dict.keys():
            norm_k = normalize_key(meta_k)
            if norm_k not in ("page-owner", "owner") and norm_k in excel_col_map:
                excel_val = format_cell_value(row[excel_col_map[norm_k]])
                if excel_val:
                    metadata_dict[meta_k] = excel_val

        row_data = {col: row[col] for col in df.columns}
        body_storage = build_page_body_storage(metadata_dict, row_data)

        print(f"[{idx + 1}/{len(df)}] Creating: '{raw_title}'... ", end="", flush=True)
        success, page_id, err_msg = create_confluence_page(raw_title, body_storage)

        if success:
            print(f"SUCCESS (Page ID: {page_id})")
            created_count += 1
        else:
            print(f"FAILED: {err_msg}")
            if "already exists" in (err_msg or ""):
                skipped_count += 1
            else:
                error_count += 1

        time.sleep(0.3)

    print("\n" + "=" * 40)
    print(f"Summary: {created_count} created, {skipped_count} skipped, {error_count} failed.")
    print("=" * 40)

if __name__ == "__main__":
    main()