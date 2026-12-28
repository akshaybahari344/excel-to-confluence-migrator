import base64
from datetime import date, datetime
import html
import os
import re
import sys
from dotenv import load_dotenv
import openpyxl
import pandas as pd
import requests
import yaml

# ==========================================
# 0. DIRECTORY & FILE RESOLUTION
# ==========================================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CWD = os.getcwd()
SEARCH_DIRS = [SCRIPT_DIR, CWD, os.path.dirname(SCRIPT_DIR)]

def find_file(filename: str) -> str:
    """Checks SCRIPT_DIR, current working dir, and parent dir for the file."""
    if not filename:
        return None
    if os.path.isabs(filename) and os.path.exists(filename):
        return filename
    for d in SEARCH_DIRS:
        candidate = os.path.join(d, filename)
        if os.path.exists(candidate):
            return os.path.abspath(candidate)
    return None

# ==========================================
# 1. LOAD CREDENTIALS (.env) & CONFIG (config.yaml)
# ==========================================
env_path = find_file(".env")
if env_path:
    load_dotenv(dotenv_path=env_path)
else:
    load_dotenv()

CONFLUENCE_BASE_URL = os.getenv("CONFLUENCE_BASE_URL")
EMAIL = os.getenv("EMAIL")
API_TOKEN = os.getenv("API_TOKEN")

if not all([CONFLUENCE_BASE_URL, EMAIL, API_TOKEN]):
    print("❌ Error: Missing CONFLUENCE_BASE_URL, EMAIL, or API_TOKEN in .env")
    sys.exit(1)

CONFLUENCE_BASE_URL = CONFLUENCE_BASE_URL.rstrip("/")

config_path = find_file("config.yaml")
if not config_path:
    print("❌ Error: 'config.yaml' not found in search paths.")
    sys.exit(1)

with open(config_path, "r", encoding="utf-8") as f:
    config = yaml.safe_load(f) or {}

CONFLUENCE_CFG = config.get("confluence") or {}
FILE_CFG = config.get("file") or {}

# Read space_id (primary) or fallback to space_key
SPACE_ID = (
    CONFLUENCE_CFG.get("space_id")
    or CONFLUENCE_CFG.get("spaceId")
    or config.get("space_id")
    or config.get("spaceId")
)

SPACE_KEY = (
    CONFLUENCE_CFG.get("space_key")
    or CONFLUENCE_CFG.get("spaceKey")
    or config.get("space_key")
    or config.get("spaceKey")
)

if not SPACE_ID and not SPACE_KEY:
    print("❌ Error: 'space_id' is not defined under 'confluence' in config.yaml")
    sys.exit(1)

# Read excel_path under 'file:' (e.g. file -> excel_path)
EXCEL_FILE_CONFIG = (
    FILE_CFG.get("excel_path")
    or FILE_CFG.get("excel_file")
    or FILE_CFG.get("path")
    or CONFLUENCE_CFG.get("excel_path")
    or CONFLUENCE_CFG.get("excel_file")
    or config.get("excel_path")
    or config.get("excel_file")
)

if not EXCEL_FILE_CONFIG:
    print("❌ Error: 'excel_path' is not defined under 'file' in config.yaml")
    print("   Please ensure config.yaml has:")
    print("   file:")
    print("     excel_path: \"Subpage.xlsx\"")
    sys.exit(1)

DRY_RUN = CONFLUENCE_CFG.get("dry_run", config.get("dry_run", True))
CFG_PARENT_COL = CONFLUENCE_CFG.get("parent_column", config.get("parent_column"))
CFG_TITLE_COL = CONFLUENCE_CFG.get("title_column", config.get("title_column"))

# Parse metadata from config.yaml
raw_meta = (
    config.get("metadata")
    or CONFLUENCE_CFG.get("metadata")
    or config.get("metadata_column_keys")
    or {}
)

METADATA_CFG = {}
if isinstance(raw_meta, list):
    for item in raw_meta:
        if isinstance(item, dict):
            METADATA_CFG.update(item)
elif isinstance(raw_meta, dict):
    METADATA_CFG = raw_meta

EXCEL_PATH = find_file(EXCEL_FILE_CONFIG)

auth_str = f"{EMAIL}:{API_TOKEN}"
encoded_auth = base64.b64encode(auth_str.encode("utf-8")).decode("utf-8")
headers = {
    "Authorization": f"Basic {encoded_auth}",
    "Content-Type": "application/json",
    "Accept": "application/json"
}

TODAY_STR = date.today().isoformat()
PARENT_CACHE = {}
USER_CACHE = {}

# ==========================================
# 2. RESOLVE NUMERIC SPACE ID & USERS
# ==========================================
def resolve_space_id() -> str:
    """Returns space_id if defined; otherwise resolves space_key to numeric ID."""
    if SPACE_ID:
        return str(SPACE_ID).strip()

    # Fallback resolution if only space_key was provided
    url = f"{CONFLUENCE_BASE_URL}/wiki/api/v2/spaces?keys={SPACE_KEY}"
    res = requests.get(url, headers=headers)
    if res.status_code == 200:
        results = res.json().get("results", [])
        if results:
            return str(results[0]["id"])

    v1_url = f"{CONFLUENCE_BASE_URL}/wiki/rest/api/space/{SPACE_KEY}"
    res = requests.get(v1_url, headers=headers)
    if res.status_code == 200:
        return str(res.json().get("id", ""))

    print(f"❌ Error: Could not determine numeric space ID for space key '{SPACE_KEY}'")
    sys.exit(1)

def resolve_user_account_id(user_str: str) -> str:
    """Resolves an Atlassian account ID from an account ID, email, or display name."""
    if not user_str:
        return ""

    clean_user = str(user_str).strip().lstrip("@")
    if clean_user in USER_CACHE:
        return USER_CACHE[clean_user]

    # If already an Atlassian Account ID format
    id_match = re.search(r"(712020:[a-f0-9\-]+|[0-9a-f]{24})", clean_user)
    if id_match:
        acc_id = id_match.group(1)
        USER_CACHE[clean_user] = acc_id
        return acc_id

    # Check if 'current', 'me', or matches authenticated account
    if clean_user.lower() in ("me", "current", "currentuser()"):
        try:
            url = f"{CONFLUENCE_BASE_URL}/wiki/rest/api/user/current"
            res = requests.get(url, headers=headers, timeout=10)
            if res.status_code == 200:
                acc_id = res.json().get("accountId")
                if acc_id:
                    USER_CACHE[clean_user] = acc_id
                    return acc_id
        except Exception:
            pass

    # Search Confluence Cloud REST API
    try:
        url = f"{CONFLUENCE_BASE_URL}/wiki/rest/api/search/user"
        cql_query = f'user.fullname ~ "{clean_user}"'
        res = requests.get(url, headers=headers, params={"cql": cql_query}, timeout=10)
        if res.status_code == 200:
            results = res.json().get("results", [])
            if results:
                user_obj = results[0].get("user", results[0])
                acc_id = user_obj.get("accountId")
                if acc_id:
                    USER_CACHE[clean_user] = acc_id
                    return acc_id
    except Exception as e:
        print(f"⚠️ Confluence user search error for '{clean_user}': {e}")

    USER_CACHE[clean_user] = clean_user
    return clean_user

def parse_date_to_iso(val) -> str:
    """Converts dates into YYYY-MM-DD ISO format for Confluence <time datetime='...' />."""
    if val is None:
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    if not s:
        return ""
    if s.upper() == "TODAY":
        return TODAY_STR
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s

    formats = [
        "%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d",
        "%m-%d-%Y", "%d-%m-%Y",
        "%Y.%m.%d", "%d.%m.%Y", "%m.%d.%Y",
        "%B %d, %Y", "%b %d, %Y", "%d %B %Y", "%d %b %Y"
    ]
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return s

# ==========================================
# 3. EXCEL LOADER
# ==========================================
def load_excel_handling_merged_cells(file_path: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active

    merged_cell_map = {}
    for rng in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = rng.bounds
        shared_value = ws.cell(row=min_row, column=min_col).value

        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                merged_cell_map[(r, c)] = shared_value

    all_rows = []
    for r in range(1, ws.max_row + 1):
        row_data = []
        for c in range(1, ws.max_column + 1):
            if (r, c) in merged_cell_map:
                row_data.append(merged_cell_map[(r, c)])
            else:
                row_data.append(ws.cell(row=r, column=c).value)
        all_rows.append(row_data)

    if not all_rows:
        return pd.DataFrame()

    headers_list = [str(h).strip() if h is not None else f"Unnamed: {idx}" for idx, h in enumerate(all_rows[0])]
    return pd.DataFrame(all_rows[1:], columns=headers_list)

# ==========================================
# 4. MACRO & TABLE BUILDERS
# ==========================================
def build_metadata_macro(meta: dict) -> str:
    """Builds the Page Properties (details) macro from config.yaml metadata."""
    if not meta:
        return ""

    rows_html = []
    for key, val in meta.items():
        clean_key = str(key).strip().lower().replace("_", "-").replace(" ", "-")
        safe_key = html.escape(clean_key)
        str_val = "" if val is None else str(val).strip()

        # User mentions
        if clean_key in ("page-owner", "owner") or re.search(r"(?:712020:[a-f0-9\-]+|[0-9a-f]{24})", str_val):
            if str_val:
                acc_id = resolve_user_account_id(str_val)
                if acc_id and (":" in acc_id or len(acc_id) == 24):
                    cell_content = f'<ac:link><ri:user ri:account-id="{html.escape(acc_id)}" /></ac:link>'
                else:
                    cell_content = html.escape(str_val)
            else:
                cell_content = ""

        # Date fields
        elif clean_key.endswith("-on") or clean_key.endswith("-date") or "date" in clean_key:
            if str_val.upper() == "TODAY":
                cell_content = f'<time datetime="{TODAY_STR}" />'
            elif str_val:
                iso_date = parse_date_to_iso(val)
                if iso_date and re.match(r"^\d{4}-\d{2}-\d{2}$", iso_date):
                    cell_content = f'<time datetime="{iso_date}" />'
                else:
                    cell_content = html.escape(str_val)
            else:
                cell_content = ""

        # Regular text
        elif str_val:
            cell_content = html.escape(str_val)
        else:
            cell_content = ""

        rows_html.append(f"<tr><th><strong>{safe_key}</strong></th><td>{cell_content}</td></tr>")

    return (
        f'<p>\n'
        f'  <ac:structured-macro ac:name="details" ac:schema-version="1">\n'
        f'    <ac:rich-text-body>\n'
        f'      <table>\n'
        f'        <tbody>\n'
        f'          {"".join(rows_html)}\n'
        f'        </tbody>\n'
        f'      </table>\n'
        f'    </ac:rich-text-body>\n'
        f'  </ac:structured-macro>\n'
        f'</p>'
    )

def format_cell_value(val) -> str:
    if pd.isna(val) or val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    return str(val).strip()

def build_dynamic_data_table(row: pd.Series, excluded_cols: set) -> str:
    table_rows_html = [
        "<tr>\n"
        "  <th><strong>Name</strong></th>\n"
        "  <th><strong>Value</strong></th>\n"
        "</tr>"
    ]

    for col in row.index:
        col_str = str(col).strip()
        norm_col = col_str.lower().replace("_", " ")

        if norm_col in excluded_cols or col_str.startswith("Unnamed:"):
            continue

        raw_val = format_cell_value(row[col])
        safe_header = html.escape(col_str)
        safe_value = html.escape(raw_val).replace("\n", "<br/>") if raw_val else ""

        table_rows_html.append(f"<tr><td><strong>{safe_header}</strong></td><td>{safe_value}</td></tr>")

    return (
        f'<table>\n'
        f'  <tbody>\n'
        f'    {"".join(table_rows_html)}\n'
        f'  </tbody>\n'
        f'</table>'
    )

# ==========================================
# 5. CONFLUENCE API LOOKUP & CREATION
# ==========================================
def get_page_id_by_title(title: str, space_id: str):
    """Searches for a parent page ID by title within the specified numeric space ID."""
    clean_title = title.strip()
    cache_key = clean_title.lower()
    if cache_key in PARENT_CACHE:
        return PARENT_CACHE[cache_key]

    # 1. Confluence REST API v2 direct page lookup by space-id and title
    url = f"{CONFLUENCE_BASE_URL}/wiki/api/v2/pages"
    params = {
        "space-id": str(space_id),
        "title": clean_title,
        "status": "current"
    }
    res = requests.get(url, headers=headers, params=params)

    if res.status_code == 200:
        results = res.json().get("results", [])
        if results:
            page_id = results[0]["id"]
            PARENT_CACHE[cache_key] = page_id
            return page_id

    # 2. Fallback using CQL search with space.id
    cql_url = f"{CONFLUENCE_BASE_URL}/wiki/rest/api/content/search"
    cql_params = {"cql": f'space.id = {space_id} and title ~ "{clean_title}"'}
    cql_res = requests.get(cql_url, headers=headers, params=cql_params)

    if cql_res.status_code == 200:
        for item in cql_res.json().get("results", []):
            if item.get("title", "").strip().lower() == clean_title.lower():
                page_id = item["id"]
                PARENT_CACHE[cache_key] = page_id
                return page_id

    return None

def create_child_page_v2(space_id: str, parent_page_id: str, title: str, full_html_body: str):
    url = f"{CONFLUENCE_BASE_URL}/wiki/api/v2/pages"
    payload = {
        "spaceId": str(space_id),
        "status": "current",
        "title": title,
        "parentId": str(parent_page_id),
        "body": {
            "representation": "storage",
            "value": full_html_body
        }
    }

    res = requests.post(url, headers=headers, json=payload)
    if res.status_code in (200, 201):
        new_page = res.json()
        web_link = new_page.get("_links", {}).get("webui", "")
        web_url = f"{CONFLUENCE_BASE_URL}/wiki{web_link}" if web_link else f"{CONFLUENCE_BASE_URL}/wiki/pages/{new_page.get('id')}"
        print(f"  ✅ Created: '{title}' -> {web_url}")
        return new_page
    else:
        err_msg = res.json().get("message", res.text)
        if "already exists" in err_msg.lower():
            print(f"  ⚠️ Page '{title}' already exists in space. Skipping creation.")
        else:
            print(f"  ❌ Failed to create '{title}': {res.status_code} - {err_msg}")
        return None

# ==========================================
# 6. MAIN EXECUTION
# ==========================================
def main():
    if not EXCEL_PATH or not os.path.exists(EXCEL_PATH):
        print(f"\n❌ Error: Excel file '{EXCEL_FILE_CONFIG}' could not be found.")
        sys.exit(1)

    print(f"📄 Excel file located: {EXCEL_PATH}")
    space_id = resolve_space_id()
    print(f"✅ Using numeric Space ID: {space_id}\n")

    df = load_excel_handling_merged_cells(EXCEL_PATH)

    # Determine parent and title columns from config.yaml or standard headers
    parent_col = None
    title_col = None

    if CFG_PARENT_COL and CFG_PARENT_COL in df.columns:
        parent_col = CFG_PARENT_COL
    if CFG_TITLE_COL and CFG_TITLE_COL in df.columns:
        title_col = CFG_TITLE_COL

    # Auto-detect if not explicitly configured in YAML
    if not parent_col or not title_col:
        for col in df.columns:
            norm = str(col).strip().lower().replace("_", " ")
            if not parent_col and norm in ("parent page", "parent title", "parent facility", "parent", "facility", "parent name"):
                parent_col = col
            elif not title_col and norm in ("page title", "subpage title", "title", "subpage"):
                title_col = col

    if not parent_col or not title_col:
        print(f"❌ Error: Could not detect parent and title columns. Please specify 'parent_column' and 'title_column' in config.yaml.")
        print(f" Found columns in Excel: {list(df.columns)}")
        sys.exit(1)

    print(f"📌 Parent column: '{parent_col}'")
    print(f"📌 Title column: '{title_col}'")

    excluded_columns = {
        str(parent_col).strip().lower().replace("_", " "),
        str(title_col).strip().lower().replace("_", " ")
    }

    metadata_html = build_metadata_macro(METADATA_CFG)

    if DRY_RUN:
        print("\n⚠️ DRY_RUN = True in config.yaml. No pages will be created. Set 'dry_run: false' in config.yaml to create pages.\n")

    for idx, row in df.iterrows():
        parent_name = format_cell_value(row[parent_col])
        subpage_title = format_cell_value(row[title_col])

        if not parent_name or not subpage_title:
            continue

        parent_id = get_page_id_by_title(parent_name, space_id)
        if not parent_id:
            print(f"❌ Row {idx + 1}: Parent page '{parent_name}' not found in space ID '{space_id}'. Skipping.")
            continue

        data_table_html = build_dynamic_data_table(row, excluded_columns)
        full_page_body = f"{metadata_html}\n{data_table_html}" if metadata_html else data_table_html

        if DRY_RUN:
            print(f"[Dry Run] Row {idx + 1}: Would create '{subpage_title}' under parent '{parent_name}' (ID: {parent_id})")
        else:
            print(f"Creating '{subpage_title}' under '{parent_name}'...")
            create_child_page_v2(space_id, parent_id, subpage_title, full_page_body)

    print("\nExecution complete.")

if __name__ == "__main__":
    main()