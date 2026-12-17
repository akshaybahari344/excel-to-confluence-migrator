import html
import re
import time
from datetime import datetime
import openpyxl
import pandas as pd
import requests
from requests.auth import HTTPBasicAuth
import yaml

# ==================== LOAD CONFIG.YAML ====================
CONFIG_FILE = "config.yaml"

with open(CONFIG_FILE, "r", encoding="utf-8") as f:
    config = yaml.safe_load(f)

# File & Default values from config.yaml
EXCEL_FILE_PATH = config["file"]["excel_path"]
DEFAULT_OWNER_ACCOUNT_ID = config["defaults"]["page_owner_account_id"]

# Metadata keys set from config.yaml
METADATA_COLUMN_KEYS = set(config.get("metadata_column_keys", []))

# ==================== CONFLUENCE CREDENTIALS ====================
CONFLUENCE_BASE_URL = "https://pipelinerx.atlassian.net"
EMAIL = "akshay.bahari@centricconsulting.com"
API_TOKEN = "ATATT3xFfGF0kXJhoa9SJ2rJ-1i6tVQmI0McMvfAGCOGfX0ksMdFUeck7n6UxI8E4afhnj4w4Expj8xVdPw1RK2hCN1Qnv2g_MjdzTe3YZKM0Q5tzZreYIks_G1E_-kf2PDc90nATXYMHJthByFrFfmuT0kq-UXC3VL8mf-q7kUjFWyjXifIO4g=C3FFCE18"  # https://id.atlassian.com/manage-profile/security/api-tokens

# Numeric IDs for target space and parent page
SPACE_ID = "2803630084"          # spip dev (SD space)
PARENT_PAGE_ID = "3214540803"    # Engineer Sandbox
# ================================================================


def load_excel_and_unmerge(file_path):
    """
    Loads Excel workbook, unmerges any vertically or horizontally merged cell blocks,
    and propagates the top-left value across all cells in that block.
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active

    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = (
            merged_range.min_col,
            merged_range.min_row,
            merged_range.max_col,
            merged_range.max_row,
        )
        top_left_val = ws.cell(row=min_row, column=min_col).value
        ws.unmerge_cells(str(merged_range))

        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                ws.cell(row=r, column=c, value=top_left_val)

    data = list(ws.values)
    if not data:
        return pd.DataFrame()

    # Clean headers: normalize whitespace and non-breaking spaces
    raw_headers = data[0]
    clean_headers = []
    for idx, h in enumerate(raw_headers):
        if h is not None and str(h).strip():
            clean_headers.append(str(h).replace("\xa0", " ").strip())
        else:
            clean_headers.append(f"Column_{idx + 1}")

    df = pd.DataFrame(data[1:], columns=clean_headers)
    return df


def normalize_key(key):
    """
    Normalizes any column header variation like:
    'Page Owner', 'page_owner', or 'Page-Owner ' -> 'page-owner'
    """
    return str(key).replace("\xa0", " ").strip().lower().replace("_", "-").replace(" ", "-")


def resolve_page_owner(val):
    """
    Validates if val is an Atlassian Account ID (e.g. 712020:...).
    Otherwise falls back to DEFAULT_OWNER_ACCOUNT_ID from config.
    """
    if val and re.match(r"^[0-9a-zA-Z:\-]+$", str(val).strip()) and ":" in str(val):
        return str(val).strip()
    return DEFAULT_OWNER_ACCOUNT_ID


def build_dynamic_storage_xml(row, columns):
    """
    Dynamically builds Confluence Storage Format XHTML:
    1. Page Properties macro populated from config metadata keys or empty strings.
    2. Dynamically transposed table containing all non-metadata data columns.
    """
    row_dict = {col: row[col] for col in columns}
    normalized_dict = {
        normalize_key(k): ("" if pd.isna(v) else str(v).strip())
        for k, v in row_dict.items()
    }

    # --- 1. METADATA PROPERTIES BLOCK ---
    owner_id = resolve_page_owner(normalized_dict.get("page-owner", ""))
    dept_owner = html.escape(normalized_dict.get("department-owner", ""))
    audience = html.escape(normalized_dict.get("audience", ""))
    info_type = html.escape(normalized_dict.get("information-type", ""))

    raw_date = normalized_dict.get("last-updated-on", "")
    if not raw_date:
        last_updated = datetime.now().strftime("%Y-%m-%d")
    else:
        last_updated = html.escape(raw_date)

    last_reviewed = html.escape(normalized_dict.get("last-reviewed-on", ""))
    review_team = html.escape(normalized_dict.get("review-team", ""))
    last_approved = html.escape(normalized_dict.get("last-approved-on", ""))
    approval_team = html.escape(normalized_dict.get("approval-team", ""))
    effective_on = html.escape(normalized_dict.get("effective-on", ""))
    review_on = html.escape(normalized_dict.get("review-on", ""))

    metadata_macro = f"""
    <p>
    <ac:structured-macro ac:name="details">
      <ac:rich-text-body>
        <table>
          <tbody>
            <tr><th><strong>page-owner</strong></th><td><ac:link><ri:user ri:account-id="{owner_id}" /></ac:link></td></tr>
            <tr><th><strong>department-owner</strong></th><td>{dept_owner}</td></tr>
            <tr><th><strong>audience</strong></th><td>{audience}</td></tr>
            <tr><th><strong>information-type</strong></th><td>{info_type}</td></tr>
            <tr><th><strong>last-updated-on</strong></th><td><time datetime="{last_updated}" /></td></tr>
            <tr><th><strong>last-reviewed-on</strong></th><td>{last_reviewed}</td></tr>
            <tr><th><strong>review-team</strong></th><td>{review_team}</td></tr>
            <tr><th><strong>last-approved-on</strong></th><td>{last_approved}</td></tr>
            <tr><th><strong>approval-team</strong></th><td>{approval_team}</td></tr>
            <tr><th><strong>effective-on</strong></th><td>{effective_on}</td></tr>
            <tr><th><strong>review-on</strong></th><td>{review_on}</td></tr>
          </tbody>
        </table>
      </ac:rich-text-body>
    </ac:structured-macro>
    </p>
    """

    # --- 2. DYNAMIC TRANSPOSED TABLE ---
    # Iterates through every column; excludes those listed in METADATA_COLUMN_KEYS
    table_rows_html = []
    for col_name in columns:
        if normalize_key(col_name) in METADATA_COLUMN_KEYS:
            continue

        raw_val = row_dict.get(col_name)
        val_str = "" if (pd.isna(raw_val) or raw_val is None) else str(raw_val).strip()

        escaped_label = html.escape(str(col_name))
        escaped_val = html.escape(val_str)

        table_rows_html.append(
            f"<tr><td><strong>{escaped_label}</strong></td><td>{escaped_val}</td></tr>"
        )

    details_table = f"""
    <h2>Account details</h2>
    <table>
      <tbody>
        <tr>
          <th><strong>Name</strong></th>
          <th><strong>Value</strong></th>
        </tr>
        {"".join(table_rows_html)}
      </tbody>
    </table>
    """

    return metadata_macro + details_table


def determine_page_title(row, columns):
    """
    Finds the title for the page:
    1. Checks standard name/title column keywords.
    2. Defaults to the first column in the Excel file.
    """
    preferred_title_names = ["facility name", "facility", "account name", "name", "title", "site name"]

    col_map = {str(c).strip().lower(): c for c in columns}
    for preferred in preferred_title_names:
        if preferred in col_map:
            val = row.get(col_map[preferred])
            if pd.notna(val) and str(val).strip():
                return str(val).strip()

    # Fallback to first column
    first_col = columns[0]
    first_val = row.get(first_col)
    if pd.notna(first_val) and str(first_val).strip():
        return str(first_val).strip()

    return None


def create_page(title, body_xml):
    """Calls Confluence REST API v2 POST /wiki/api/v2/pages"""
    url = f"{CONFLUENCE_BASE_URL}/wiki/api/v2/pages"
    payload = {
        "spaceId": SPACE_ID,
        "parentId": PARENT_PAGE_ID,
        "status": "current",
        "title": title,
        "body": {
            "representation": "storage",
            "value": body_xml,
        },
    }

    return requests.post(
        url,
        json=payload,
        auth=HTTPBasicAuth(EMAIL, API_TOKEN),
        headers={"Accept": "application/json", "Content-Type": "application/json"},
    )


def main():
    print(f"Loading configuration from {CONFIG_FILE}...")
    print(f"Reading Excel file: {EXCEL_FILE_PATH}...")
    df = load_excel_and_unmerge(EXCEL_FILE_PATH)

    if df.empty:
        print("Error: No data found in the Excel workbook.")
        return

    columns = list(df.columns)
    print(f"Detected {len(columns)} dynamic columns: {columns}")
    print(f"Total records to process: {len(df)}\n")

    for idx, row in df.iterrows():
        title = determine_page_title(row, columns)
        if not title:
            print(f"Skipping row {idx + 1}: Could not determine a page title.")
            continue

        print(f"[{idx + 1}/{len(df)}] Creating page: '{title}'...")
        body_xml = build_dynamic_storage_xml(row, columns)
        response = create_page(title, body_xml)

        if response.status_code in [200, 201]:
            page_id = response.json().get("id")
            print(f"  -> SUCCESS: Created page ID {page_id}")
        elif response.status_code == 400 and "title already exists" in response.text.lower():
            print(f"  -> SKIPPED: Page '{title}' already exists in this space.")
        else:
            print(f"  -> FAILED ({response.status_code}): {response.text}")

        time.sleep(0.5)


if __name__ == "__main__":
    main()