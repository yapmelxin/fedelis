from pathlib import Path
import re
from collections import defaultdict
from difflib import SequenceMatcher

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


# ============================================================
# CONFIG
# ============================================================

SOURCE_FILE = Path(r"C:\Users\yapmx\Downloads\Event Pre-Registration Prospect.xlsx")
OUTPUT_FILE = Path(r"C:\Users\yapmx\Downloads\Cleaned_Attendee_Contacts.xlsx")

TARGET_SHEETS = ["2023-2025", "2022", "2012-2021"]

# False = process all rows, including hidden rows.
# True = only process visible rows in Excel.
PROCESS_VISIBLE_ROWS_ONLY = False

FUZZY_MATCH_THRESHOLD = 0.88


# ============================================================
# BASIC CLEANING HELPERS
# ============================================================

def clean_text(value):
    if pd.isna(value):
        return ""

    value = str(value).strip()

    if value.lower() in ["nan", "none", "null"]:
        return ""

    value = re.sub(r"\s+", " ", value)
    return value


def clean_lower(value):
    return clean_text(value).lower()


def clean_email(value):
    value = clean_lower(value)

    if not value:
        return ""

    value = value.replace(" ", "")
    value = value.replace(",", ".")
    value = value.replace(";", "")
    value = value.replace("mailto:", "")

    match = re.search(
        r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}",
        value
    )

    if match:
        return match.group(0).lower()

    return ""


def is_valid_email(value):
    value = clean_email(value)

    if not value:
        return False

    pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
    return bool(re.match(pattern, value))


def get_email_domain(email):
    email = clean_email(email)

    if "@" in email:
        return email.split("@")[-1]

    return ""


def is_public_email_domain(domain):
    public_domains = {
        "gmail.com",
        "yahoo.com",
        "yahoo.com.my",
        "hotmail.com",
        "outlook.com",
        "live.com",
        "icloud.com",
        "me.com",
        "aol.com",
        "msn.com",
    }

    return domain.lower() in public_domains


def clean_phone(value):
    value = clean_text(value)

    if not value:
        return ""

    value = re.sub(r"[^\d+]", "", value)

    if value.startswith("00"):
        value = "+" + value[2:]

    digits = re.sub(r"\D", "", value)

    if value.startswith("+"):
        return value

    if digits.startswith("60"):
        return "+" + digits

    if digits.startswith("0"):
        return "+60" + digits[1:]

    if len(digits) in [9, 10]:
        return "+60" + digits

    return digits


def phone_key(value):
    phone = clean_phone(value)
    digits = re.sub(r"\D", "", phone)

    if len(digits) >= 9:
        return digits[-9:]

    return digits


def clean_name(value):
    value = clean_text(value)

    value = re.sub(
        r"\b(Mr|Ms|Mrs|Miss|Dr|Dato|Datuk|Prof|Professor|Ir|Ts)\.?\b",
        "",
        value,
        flags=re.IGNORECASE
    )

    value = re.sub(r"\s+", " ", value).strip()
    value = value.title()

    return value


def name_key(value):
    value = clean_lower(value)

    value = re.sub(
        r"\b(Mr|Ms|Mrs|Miss|Dr|Dato|Datuk|Prof|Professor|Ir|Ts)\.?\b",
        "",
        value,
        flags=re.IGNORECASE
    )

    value = re.sub(r"[^a-z0-9\s]", " ", value)
    value = re.sub(r"\s+", " ", value).strip()

    return value


def normalize_company_name(value):
    value = clean_lower(value)

    if not value:
        return ""

    replacements = {
        "sendirian berhad": "sdn bhd",
        "sdn. bhd.": "sdn bhd",
        "sdn. bhd": "sdn bhd",
        "sdn bhd.": "sdn bhd",
        "s/b": "sdn bhd",
        "s.b.": "sdn bhd",
        "sdb bhd": "sdn bhd",
        "snd bhd": "sdn bhd",
        "sdn bhd": "sdn bhd",
        "berhad": "bhd",
        "bhd.": "bhd",
        "pte ltd": "pte ltd",
        "private limited": "pte ltd",
        "limited": "ltd",
    }

    for wrong, correct in replacements.items():
        value = value.replace(wrong, correct)

    value = re.sub(r"[^\w\s&]", " ", value)
    value = re.sub(r"\s+", " ", value).strip()

    removable_words = [
        "sdn bhd",
        "bhd",
        "pte ltd",
        "ltd",
        "plc",
        "llp",
        "inc",
        "corp",
        "corporation",
        "company",
        "co",
        "enterprise",
        "enterprises",
    ]

    for word in removable_words:
        value = re.sub(rf"\b{re.escape(word)}\b", "", value)

    value = re.sub(r"\s+", " ", value).strip()

    # Removes spacing so "Baker Tilly" and "Bakertilly" can match
    value = re.sub(r"\s+", "", value)

    return value


def similarity(a, b):
    a = clean_lower(a)
    b = clean_lower(b)

    if not a or not b:
        return 0

    return SequenceMatcher(None, a, b).ratio()


def join_unique(values, separator=" | "):
    output = []

    for value in values:
        value = clean_text(value)

        if value and value not in output:
            output.append(value)

    return separator.join(output)


# ============================================================
# HEADER DETECTION
# ============================================================

def normalize_header(value):
    value = clean_lower(value)
    value = re.sub(r"[^a-z0-9]+", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def find_header_row(workbook_path, sheet_name):
    wb = load_workbook(workbook_path, read_only=False, data_only=True)
    ws = wb[sheet_name]

    best_row = None
    best_score = 0

    for row_number in range(1, min(ws.max_row, 30) + 1):
        values = [
            normalize_header(ws.cell(row_number, col).value)
            for col in range(1, ws.max_column + 1)
        ]

        row_text = " | ".join(values)

        score = 0

        if "date of event" in row_text:
            score += 1

        if "event" in row_text:
            score += 1

        if "company name" in row_text:
            score += 1

        if "email" in row_text:
            score += 1

        if "attendees first name" in row_text or "attendees name" in row_text:
            score += 1

        if score > best_score:
            best_score = score
            best_row = row_number

    if best_row is None or best_score < 3:
        raise ValueError(f"Could not detect header row for sheet: {sheet_name}")

    return best_row


def extract_year_from_sheet_name(sheet_name):
    years = re.findall(r"\b(20\d{2}|19\d{2})\b", str(sheet_name))

    if years:
        return max(int(year) for year in years)

    return 0


# ============================================================
# COLUMN STANDARDIZATION
# ============================================================

COLUMN_ALIASES = {
    "date_of_event": [
        "date of event",
        "event date",
        "date event",
        "date added",
        "date",
    ],
    "event": [
        "event",
        "attended event",
        "attended events",
    ],
    "category": [
        "categories",
        "category",
        "industry",
    ],
    "company_name": [
        "company name",
        "company",
        "organisation",
        "organization",
        "customer",
    ],
    "nature_of_business": [
        "nature of business",
        "business nature",
        "industry",
    ],
    "full_name": [
        "attendees name",
        "attendee name",
        "name",
        "contact person",
    ],
    "first_name": [
        "attendees first name",
        "attendee first name",
        "contact person first name",
        "contact first name",
        "first name",
    ],
    "last_name": [
        "attendees last name",
        "attendee last name",
        "contact person last name",
        "contact last name",
        "last name",
    ],
    "job_title": [
        "job titles",
        "job title",
        "designation",
        "position",
    ],
    "contact": [
        "contact",
        "mobile no",
        "mobile",
        "phone no",
        "phone",
        "phone number",
        "contact no",
        "tel",
        "telephone",
    ],
    "email": [
        "email",
        "email address",
        "e mail",
        "e mail address",
    ],
    "country": [
        "country",
    ],
    "location_state": [
        "location state",
        "location",
        "state",
        "location state country",
    ],
    "salesperson": [
        "salesperson",
        "sales person",
        "pic",
    ],
    "user_no": [
        "user no",
        "user no.",
        "no of users",
        "no. of users",
    ],
}


def standardize_columns(df):
    normalized_columns = {
        col: normalize_header(col)
        for col in df.columns
    }

    rename_map = {}

    for standard_col, aliases in COLUMN_ALIASES.items():
        normalized_aliases = [normalize_header(alias) for alias in aliases]

        for original_col, normalized_col in normalized_columns.items():
            if normalized_col in normalized_aliases:
                rename_map[original_col] = standard_col
                break

    df = df.rename(columns=rename_map)

    required_columns = [
        "date_of_event",
        "event",
        "category",
        "company_name",
        "nature_of_business",
        "full_name",
        "first_name",
        "last_name",
        "job_title",
        "contact",
        "email",
        "country",
        "location_state",
        "salesperson",
        "user_no",
    ]

    for col in required_columns:
        if col not in df.columns:
            df[col] = ""

    return df


# ============================================================
# READ SHEETS
# ============================================================

def get_visible_row_numbers(workbook_path, sheet_name):
    wb = load_workbook(workbook_path, read_only=False, data_only=True)
    ws = wb[sheet_name]

    visible_rows = []

    for row_number in range(1, ws.max_row + 1):
        if ws.row_dimensions[row_number].hidden:
            continue

        visible_rows.append(row_number)

    return visible_rows


def read_sheet(workbook_path, sheet_name):
    header_excel_row = find_header_row(workbook_path, sheet_name)
    header_index = header_excel_row - 1

    print(f"Reading sheet: {sheet_name}")
    print(f"Detected header row: {header_excel_row}")

    df = pd.read_excel(
        workbook_path,
        sheet_name=sheet_name,
        engine="openpyxl",
        dtype=str,
        header=header_index,
    )

    df.columns = [
        clean_text(col) if clean_text(col) else f"Unnamed_{i}"
        for i, col in enumerate(df.columns)
    ]

    first_data_excel_row = header_excel_row + 1
    df["_excel_row_number"] = [
        first_data_excel_row + i
        for i in range(len(df))
    ]

    if PROCESS_VISIBLE_ROWS_ONLY:
        visible_rows = get_visible_row_numbers(workbook_path, sheet_name)
        df = df[df["_excel_row_number"].isin(visible_rows)].copy()

    df["_source_sheet"] = sheet_name
    df["_source_sheet_year"] = extract_year_from_sheet_name(sheet_name)

    df = standardize_columns(df)

    important_columns = [
        "date_of_event",
        "event",
        "company_name",
        "full_name",
        "first_name",
        "last_name",
        "contact",
        "email",
    ]

    df["_important_data"] = df[important_columns].apply(
        lambda row: " ".join(clean_text(v) for v in row),
        axis=1
    )

    df = df[df["_important_data"].str.strip() != ""].copy()
    df = df.drop(columns=["_important_data"])

    return df


def read_target_sheets(workbook_path):
    all_frames = []

    xls = pd.ExcelFile(workbook_path, engine="openpyxl")
    available_sheets = xls.sheet_names

    for sheet_name in TARGET_SHEETS:
        if sheet_name not in available_sheets:
            print(f"Skipped missing sheet: {sheet_name}")
            continue

        df = read_sheet(workbook_path, sheet_name)
        all_frames.append(df)

    if not all_frames:
        raise ValueError("No target sheets were found.")

    combined = pd.concat(all_frames, ignore_index=True)
    combined["_source_order"] = range(1, len(combined) + 1)

    return combined


# ============================================================
# DATA CLEANING
# ============================================================

def clean_raw_data(df):
    df = df.copy()

    for col in df.columns:
        df[col] = df[col].apply(clean_text)

    df["email_clean"] = df["email"].apply(clean_email)
    df["email_valid"] = df["email_clean"].apply(is_valid_email)
    df["email_domain"] = df["email_clean"].apply(get_email_domain)

    df["phone_clean"] = df["contact"].apply(clean_phone)
    df["phone_key"] = df["contact"].apply(phone_key)

    df["first_name_clean"] = df["first_name"].apply(clean_name)
    df["last_name_clean"] = df["last_name"].apply(clean_name)
    df["full_name_raw_clean"] = df["full_name"].apply(clean_name)

    df["full_name_clean"] = df.apply(
        lambda row: row["full_name_raw_clean"]
        if row["full_name_raw_clean"]
        else clean_text(row["first_name_clean"] + " " + row["last_name_clean"]),
        axis=1
    )

    df["full_name_key"] = df["full_name_clean"].apply(name_key)

    df["company_clean"] = df["company_name"].apply(clean_text)
    df["company_key"] = df["company_name"].apply(normalize_company_name)

    df["job_title_clean"] = df["job_title"].apply(clean_text)
    df["event_clean"] = df["event"].apply(clean_text)
    df["category_clean"] = df["category"].apply(clean_text)
    df["country_clean"] = df["country"].apply(clean_text)
    df["location_state_clean"] = df["location_state"].apply(clean_text)
    df["salesperson_clean"] = df["salesperson"].apply(clean_text)
    df["date_of_event_clean"] = df["date_of_event"].apply(clean_text)

    df["event_date_sort"] = pd.to_datetime(
        df["date_of_event_clean"],
        errors="coerce",
        format="mixed"
    )
    df["_source_sheet_year"] = pd.to_numeric(
        df["_source_sheet_year"],
        errors="coerce"
    ).fillna(0).astype(int)

    df["_excel_row_number"] = pd.to_numeric(
        df["_excel_row_number"],
        errors="coerce"
    ).fillna(0).astype(int)

    df["_source_order"] = pd.to_numeric(
        df["_source_order"],
        errors="coerce"
    ).fillna(0).astype(int)

    return df


# ============================================================
# LATEST ROW LOGIC
# ============================================================

def sort_group_latest_first(group):
    return group.sort_values(
        by=[
            "event_date_sort",
            "_source_sheet_year",
            "_source_order",
            "_excel_row_number",
        ],
        ascending=[False, False, False, False],
        na_position="last"
    )


def sort_group_oldest_first(group):
    return group.sort_values(
        by=[
            "event_date_sort",
            "_source_sheet_year",
            "_source_order",
            "_excel_row_number",
        ],
        ascending=[True, True, True, True],
        na_position="first"
    )


def get_latest_row(group):
    return sort_group_latest_first(group).iloc[0]


def choose_latest_non_empty(group, column):
    sorted_group = sort_group_latest_first(group)

    for _, row in sorted_group.iterrows():
        value = clean_text(row.get(column, ""))

        if value:
            return value

    return ""


# ============================================================
# DUPLICATE GROUPING
# ============================================================

class UnionFind:
    def __init__(self, items):
        self.parent = {item: item for item in items}

    def find(self, item):
        if self.parent[item] != item:
            self.parent[item] = self.find(self.parent[item])

        return self.parent[item]

    def union(self, a, b):
        root_a = self.find(a)
        root_b = self.find(b)

        if root_a != root_b:
            self.parent[root_b] = root_a


def get_matching_keys(row):
    keys = []

    email = clean_text(row.get("email_clean", ""))
    full_name = clean_text(row.get("full_name_key", ""))
    company = clean_text(row.get("company_key", ""))
    phone = clean_text(row.get("phone_key", ""))
    domain = clean_text(row.get("email_domain", ""))

    if email:
        keys.append(f"EMAIL::{email}")

    if full_name and phone and len(phone) >= 7:
        keys.append(f"NAME_PHONE::{full_name}::{phone}")

    if full_name and company and len(company) >= 3:
        keys.append(f"NAME_COMPANY::{full_name}::{company}")

    if full_name and domain and not is_public_email_domain(domain):
        keys.append(f"NAME_BUSINESS_DOMAIN::{full_name}::{domain}")

    return keys


def build_duplicate_groups(df):
    df = df.copy()

    indexes = list(df.index)
    uf = UnionFind(indexes)

    key_owner = {}

    for idx, row in df.iterrows():
        keys = get_matching_keys(row)

        for key in keys:
            if key in key_owner:
                uf.union(idx, key_owner[key])
            else:
                key_owner[key] = idx

    root_to_indexes = defaultdict(list)

    for idx in indexes:
        root = uf.find(idx)
        root_to_indexes[root].append(idx)

    grouped_indexes = list(root_to_indexes.values())

    grouped_indexes.sort(
        key=lambda group_indexes: (
            df.loc[group_indexes, "_source_sheet_year"].max(),
            df.loc[group_indexes, "_source_order"].max(),
            df.loc[group_indexes, "_excel_row_number"].max(),
        ),
        reverse=True
    )

    group_map = {}

    for group_number, group_indexes in enumerate(grouped_indexes, start=1):
        group_id = f"G{group_number:05d}"

        for idx in group_indexes:
            group_map[idx] = group_id

    df["duplicate_group_id"] = df.index.map(group_map)

    return df


def determine_group_reason(group):
    if len(group) <= 1:
        return "Unique"

    reasons = []

    email_counts = group["email_clean"][group["email_clean"] != ""].value_counts()

    name_phone_values = group.apply(
        lambda row: f"{row['full_name_key']}::{row['phone_key']}"
        if row["full_name_key"] and row["phone_key"]
        else "",
        axis=1
    )

    name_company_values = group.apply(
        lambda row: f"{row['full_name_key']}::{row['company_key']}"
        if row["full_name_key"] and row["company_key"]
        else "",
        axis=1
    )

    business_domain_values = group.apply(
        lambda row: f"{row['full_name_key']}::{row['email_domain']}"
        if row["full_name_key"]
        and row["email_domain"]
        and not is_public_email_domain(row["email_domain"])
        else "",
        axis=1
    )

    if any(email_counts > 1):
        reasons.append("Same Email")

    if any(name_phone_values.value_counts().drop(labels=[""], errors="ignore") > 1):
        reasons.append("Same Name + Phone")

    if any(name_company_values.value_counts().drop(labels=[""], errors="ignore") > 1):
        reasons.append("Same Name + Company")

    if any(business_domain_values.value_counts().drop(labels=[""], errors="ignore") > 1):
        reasons.append("Same Name + Business Email Domain")

    unique_emails = sorted(set(group["email_clean"][group["email_clean"] != ""]))

    if len(unique_emails) > 1:
        reasons.append("Different Emails Same Person")

    if not reasons:
        reasons.append("Linked Match")

    return " + ".join(reasons)


# ============================================================
# FINAL CONTACTS
# ============================================================

def merge_group(group):
    chronological_group = sort_group_oldest_first(group)
    latest_row = get_latest_row(group)

    unique_emails = sorted(set(group["email_clean"][group["email_clean"] != ""]))
    latest_email = choose_latest_non_empty(group[group["email_valid"] == True], "email_clean")

    if not latest_email:
        latest_email = choose_latest_non_empty(group, "email_clean")

    duplicate_reason = determine_group_reason(group)

    return {
        "Company Name": choose_latest_non_empty(group, "company_clean"),
        "Company Key": choose_latest_non_empty(group, "company_key"),
        "Full Name": choose_latest_non_empty(group, "full_name_clean"),
        "First Name": choose_latest_non_empty(group, "first_name_clean"),
        "Last Name": choose_latest_non_empty(group, "last_name_clean"),
        "Job Title": choose_latest_non_empty(group, "job_title_clean"),
        "Contact": choose_latest_non_empty(group, "phone_clean"),
        "Email": latest_email,
        "All Emails Found": " | ".join(unique_emails),
        "Email Domain": get_email_domain(latest_email),
        "Nature Of Business": choose_latest_non_empty(group, "nature_of_business"),
        "Category": join_unique(chronological_group["category_clean"]),
        "Country": choose_latest_non_empty(group, "country_clean"),
        "Location State": choose_latest_non_empty(group, "location_state_clean"),
        "Salesperson": join_unique(chronological_group["salesperson_clean"]),
        "Latest Event": clean_text(latest_row.get("event_clean", "")),
        "Latest Event Date": clean_text(latest_row.get("date_of_event_clean", "")),
        "Events Attended": join_unique(chronological_group["event_clean"]),
        "Event Count": chronological_group["event_clean"].replace("", pd.NA).dropna().nunique(),
        "Source Sheets": join_unique(chronological_group["_source_sheet"]),
        "Source Row Numbers": join_unique(chronological_group["_excel_row_number"].astype(str)),
        "Duplicate Group ID": clean_text(latest_row.get("duplicate_group_id", "")),
        "Duplicate Row Count": len(group),
        "Duplicate Method": duplicate_reason,
        "Different Emails Found": "Yes" if len(unique_emails) > 1 else "No",
        "Needs Review": "Yes" if len(unique_emails) > 1 else "No",
    }


def build_cleaned_contacts(df):
    contacts = []

    for _, group in df.groupby("duplicate_group_id", dropna=False):
        contacts.append(merge_group(group))

    contacts_df = pd.DataFrame(contacts)

    if not contacts_df.empty:
        contacts_df = contacts_df.sort_values(
            by=["Company Name", "Full Name", "Email"],
            ascending=True
        )

    return contacts_df


# ============================================================
# DUPLICATED ROWS SHEET
# ============================================================

def create_duplicated_rows_sheet(df):
    duplicated_rows = []

    for group_id, group in df.groupby("duplicate_group_id", dropna=False):
        if len(group) <= 1:
            continue

        latest_row = get_latest_row(group)
        latest_index = latest_row.name
        duplicate_reason = determine_group_reason(group)

        all_emails = sorted(set(group["email_clean"][group["email_clean"] != ""]))
        kept_email = choose_latest_non_empty(group[group["email_valid"] == True], "email_clean")

        if not kept_email:
            kept_email = choose_latest_non_empty(group, "email_clean")

        for idx, row in sort_group_latest_first(group).iterrows():
            duplicated_rows.append({
                "Duplicate Group ID": group_id,
                "Row Status": "KEPT - Latest Row" if idx == latest_index else "REMOVED - Older Duplicate",
                "Duplicate Reason": duplicate_reason,
                "Different Emails Same Person": "Yes" if len(all_emails) > 1 else "No",
                "All Emails In Group": " | ".join(all_emails),
                "Kept Email": kept_email,
                "Source Sheet": row.get("_source_sheet", ""),
                "Source Row Number": row.get("_excel_row_number", ""),
                "Date Of Event": row.get("date_of_event_clean", ""),
                "Event": row.get("event_clean", ""),
                "Company Name": row.get("company_clean", ""),
                "Company Key": row.get("company_key", ""),
                "Full Name": row.get("full_name_clean", ""),
                "First Name": row.get("first_name_clean", ""),
                "Last Name": row.get("last_name_clean", ""),
                "Job Title": row.get("job_title_clean", ""),
                "Contact Original": row.get("contact", ""),
                "Contact Clean": row.get("phone_clean", ""),
                "Email Original": row.get("email", ""),
                "Email Clean": row.get("email_clean", ""),
                "Email Valid": row.get("email_valid", ""),
                "Country": row.get("country_clean", ""),
                "Location State": row.get("location_state_clean", ""),
            })

    return pd.DataFrame(duplicated_rows)


def create_duplicate_group_summary(df):
    rows = []

    for group_id, group in df.groupby("duplicate_group_id", dropna=False):
        if len(group) <= 1:
            continue

        latest_row = get_latest_row(group)
        unique_emails = sorted(set(group["email_clean"][group["email_clean"] != ""]))

        rows.append({
            "Duplicate Group ID": group_id,
            "Duplicate Reason": determine_group_reason(group),
            "Rows In Group": len(group),
            "Kept Full Name": latest_row.get("full_name_clean", ""),
            "Kept Company": latest_row.get("company_clean", ""),
            "Kept Email": choose_latest_non_empty(group[group["email_valid"] == True], "email_clean"),
            "All Emails Found": " | ".join(unique_emails),
            "Different Emails Found": "Yes" if len(unique_emails) > 1 else "No",
            "Source Sheets": join_unique(group["_source_sheet"]),
            "Source Row Numbers": join_unique(group["_excel_row_number"].astype(str)),
        })

    return pd.DataFrame(rows)


# ============================================================
# REVIEW / REPORT SHEETS
# ============================================================

def create_possible_duplicate_review(df):
    review_rows = []

    valid_review_df = df[
        (df["full_name_key"].astype(str).str.strip() != "")
        & (
            (df["company_key"].astype(str).str.strip() != "")
            | (df["phone_key"].astype(str).str.strip() != "")
            | (df["email_domain"].astype(str).str.strip() != "")
        )
    ].copy()

    for full_name_key, name_group in valid_review_df.groupby("full_name_key", dropna=False):
        if not full_name_key or len(name_group) <= 1:
            continue

        if len(name_group) > 50:
            continue

        records = name_group.to_dict("records")

        for i in range(len(records)):
            for j in range(i + 1, len(records)):
                row_a = records[i]
                row_b = records[j]

                if row_a["duplicate_group_id"] == row_b["duplicate_group_id"]:
                    continue

                company_score = similarity(row_a["company_key"], row_b["company_key"])

                phone_match = (
                    row_a["phone_key"]
                    and row_b["phone_key"]
                    and row_a["phone_key"] == row_b["phone_key"]
                )

                same_business_domain = (
                    row_a["email_domain"]
                    and row_b["email_domain"]
                    and row_a["email_domain"] == row_b["email_domain"]
                    and not is_public_email_domain(row_a["email_domain"])
                )

                if phone_match or company_score >= FUZZY_MATCH_THRESHOLD or same_business_domain:
                    review_rows.append({
                        "Review Reason": "Phone Match" if phone_match else "Similar Company / Same Business Domain",
                        "Name A": row_a["full_name_clean"],
                        "Company A": row_a["company_clean"],
                        "Phone A": row_a["phone_clean"],
                        "Email A": row_a["email_clean"],
                        "Group A": row_a["duplicate_group_id"],
                        "Sheet A": row_a["_source_sheet"],
                        "Row A": row_a["_excel_row_number"],
                        "Name B": row_b["full_name_clean"],
                        "Company B": row_b["company_clean"],
                        "Phone B": row_b["phone_clean"],
                        "Email B": row_b["email_clean"],
                        "Group B": row_b["duplicate_group_id"],
                        "Sheet B": row_b["_source_sheet"],
                        "Row B": row_b["_excel_row_number"],
                        "Company Similarity": round(company_score, 3),
                    })

    return pd.DataFrame(review_rows)


def create_invalid_email_report(df):
    invalid = df[
        (df["email"].astype(str).str.strip() != "")
        & (~df["email_valid"])
    ].copy()

    columns = [
        "_source_sheet",
        "_excel_row_number",
        "company_name",
        "full_name",
        "first_name",
        "last_name",
        "contact",
        "email",
        "event",
    ]

    available_columns = [col for col in columns if col in invalid.columns]

    return invalid[available_columns]


def create_company_summary(cleaned_contacts):
    if cleaned_contacts.empty:
        return pd.DataFrame()

    summary = cleaned_contacts.groupby("Company Key", dropna=False).agg({
        "Company Name": "first",
        "Full Name": "count",
        "Email": lambda x: (x != "").sum(),
        "Event Count": "sum",
    }).reset_index()

    summary = summary.rename(columns={
        "Full Name": "Contact Count",
        "Email": "Contacts With Email",
        "Event Count": "Total Event Attendance Count",
    })

    summary = summary.sort_values(by="Contact Count", ascending=False)

    return summary


# ============================================================
# EXCEL FORMATTING
# ============================================================

def format_excel_file(file_path):
    wb = load_workbook(file_path)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3"),
    )

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical="top", wrap_text=True)

        for column_cells in ws.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter

            for cell in column_cells:
                value = clean_text(cell.value)
                max_length = max(max_length, len(value))

            ws.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 45)

    wb.save(file_path)


# ============================================================
# MAIN
# ============================================================

def main():
    if not SOURCE_FILE.exists():
        raise FileNotFoundError(f"Source file not found: {SOURCE_FILE}")

    raw_df = read_target_sheets(SOURCE_FILE)
    cleaned_raw = clean_raw_data(raw_df)

    if cleaned_raw.empty:
        raise ValueError("No rows were loaded. Please check the sheet names or header rows.")

    cleaned_raw = build_duplicate_groups(cleaned_raw)

    cleaned_contacts = build_cleaned_contacts(cleaned_raw)
    duplicated_rows = create_duplicated_rows_sheet(cleaned_raw)
    duplicate_group_summary = create_duplicate_group_summary(cleaned_raw)
    possible_duplicates = create_possible_duplicate_review(cleaned_raw)
    invalid_emails = create_invalid_email_report(cleaned_raw)
    company_summary = create_company_summary(cleaned_contacts)

    different_email_groups = 0

    if not duplicate_group_summary.empty:
        different_email_groups = int(
            (duplicate_group_summary["Different Emails Found"] == "Yes").sum()
        )

    readme = pd.DataFrame({
        "Item": [
            "Source File",
            "Processed Sheets",
            "Process Visible Rows Only",
            "Raw Rows Processed",
            "Cleaned Contacts",
            "Duplicated Rows Found",
            "Duplicate Groups Found",
            "Groups Where Same Person Used Different Emails",
            "Rows With Valid Email",
            "Rows With Missing / Invalid Email",
            "Deduplication Logic",
            "Latest Row Logic",
            "Important Fix",
        ],
        "Value": [
            str(SOURCE_FILE),
            ", ".join(TARGET_SHEETS),
            str(PROCESS_VISIBLE_ROWS_ONLY),
            len(cleaned_raw),
            len(cleaned_contacts),
            len(duplicated_rows),
            len(duplicate_group_summary),
            different_email_groups,
            int(cleaned_raw["email_valid"].sum()),
            int((~cleaned_raw["email_valid"]).sum()),
            "Rows are grouped using same email, same name + phone, same name + company, or same name + business email domain.",
            "For duplicate groups, the latest row is kept based on Date Of Event, then sheet year, then row order.",
            "This version detects the actual header row automatically. Your workbook headers are not on row 1.",
        ],
    })

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        readme.to_excel(writer, sheet_name="README", index=False)
        cleaned_contacts.to_excel(writer, sheet_name="Cleaned Contacts", index=False)
        duplicated_rows.to_excel(writer, sheet_name="Duplicated Rows", index=False)
        duplicate_group_summary.to_excel(writer, sheet_name="Duplicate Groups", index=False)
        possible_duplicates.to_excel(writer, sheet_name="Possible Duplicate Review", index=False)
        invalid_emails.to_excel(writer, sheet_name="Invalid Emails", index=False)
        company_summary.to_excel(writer, sheet_name="Company Summary", index=False)
        cleaned_raw.to_excel(writer, sheet_name="Raw Standardized", index=False)

    format_excel_file(OUTPUT_FILE)

    print("Cleaning completed.")
    print(f"Output saved to: {OUTPUT_FILE}")
    print(f"Raw rows processed: {len(cleaned_raw)}")
    print(f"Cleaned contacts: {len(cleaned_contacts)}")
    print(f"Duplicated rows found: {len(duplicated_rows)}")
    print(f"Duplicate groups found: {len(duplicate_group_summary)}")
    print(f"Different-email duplicate groups: {different_email_groups}")


if __name__ == "__main__":
    main()