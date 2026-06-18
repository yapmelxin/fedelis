"""
Merge Cleaned Attendee Contacts into the master Contacts table.

Requirements:
    pip install pandas openpyxl pywin32

Important:
- Microsoft Excel must be installed because this script uses Excel itself
  through pywin32. This preserves the original workbook's formulas, tables,
  formatting, dropdowns, validations, and other sheets more reliably than
  saving the master workbook through openpyxl.
- Close the master and output workbooks before running.
"""

from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable
import re
import shutil
import subprocess
import sys

import pandas as pd

try:
    import win32com.client as win32
except ImportError as exc:
    raise SystemExit(
        "pywin32 is not installed.\n"
        "Run this command first:\n"
        "    pip install pandas openpyxl pywin32"
    ) from exc


# =============================================================================
# CONFIGURATION
# =============================================================================

DOWNLOADS = Path(r"C:\Users\yapmx\Downloads")

CLEANED_CONTACTS_FILE = r"C:\Users\yapmx\Downloads\fedelis\results\data_cleaning_results\Cleaned_Attendee_Contacts.xlsx"
MASTER_FILE = r"C:\Users\yapmx\Downloads\fedelis\Master Database.xlsx"
RUN_TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")
OUTPUT_FILE = r"C:\Users\yapmx\Downloads\fedelis\results\data_cleaning_results\Contacts_Master_Database_Merged_" + {RUN_TIMESTAMP} + ".xlsx"

CLEANED_CONTACTS_SHEET = "Cleaned Contacts"
CONTACTS_SHEET = "Contacts"

# The script uses the first Excel table found on the Contacts sheet.
# Set this to an exact table name only if the Contacts sheet has multiple tables.
CONTACTS_TABLE_NAME: str | None = None

# Report sheets added to the copied master workbook.
REPORT_SHEETS = [
    "Merge Summary",
    "Contacts With Duplicates",
    "Newly Added",
    "Updated Existing",
    "Removed Personal Emails",
    "Removed Duplicates",
    "Duplicate Groups",
]

TODAY = datetime.today()

# Colour guide used in Contacts and report sheets.
NEW_CONTACT_RGB = (198, 239, 206)          # Green
UPDATED_CONTACT_RGB = (255, 242, 204)      # Yellow
DUPLICATE_CONTACT_RGB = (255, 199, 206)    # Red
REMOVED_PERSONAL_RGB = (217, 217, 217)     # Grey

# Personal/free-email domains to remove from both the master Contacts data
# and Cleaned Contacts before the final Contacts table is written.
PERSONAL_EMAIL_DOMAINS = {
    "gmail.com",
    "googlemail.com",
    "hotmail.com",
    "hotmail.com.my",
    "hotmail.co.uk",
    "outlook.com",
    "outlook.com.my",
    "live.com",
    "live.com.my",
    "msn.com",
    "yahoo.com",
    "yahoo.com.my",
    "yahoo.co.uk",
    "ymail.com",
    "rocketmail.com",
    "icloud.com",
    "me.com",
    "mac.com",
    "aol.com",
    "protonmail.com",
    "proton.me",
    "gmx.com",
    "gmx.net",
    "mail.com",
    "yandex.com",
    "yandex.ru",
    "zoho.com",
}

# Prefixes also cover country variants such as yahoo.co.in and hotmail.co.uk.
PERSONAL_DOMAIN_PREFIXES = (
    "gmail.",
    "googlemail.",
    "hotmail.",
    "outlook.",
    "live.",
    "yahoo.",
    "ymail.",
    "rocketmail.",
    "icloud.",
    "aol.",
    "protonmail.",
    "gmx.",
    "yandex.",
)


# =============================================================================
# EXACT CONTACTS TABLE STRUCTURE
# =============================================================================

CONTACT_HEADERS = [
    "0",
    "Company Name",
    "No. of Users",
    "Industry",
    "Basis",
    "Salesperson",
    "Attended FEDELIS Event",
    "Fedelis Customer",
    "Purchased M365",
    "M365 Renewal Month",
    "Purchase M365 Training",
    "Dropbox",
    "Dropbox Sign",
    "Email Solution Provider",
    "Contact Person First Name",
    "Contact Person Last Name",
    "Job Title",
    "Mobile No",
    "Phone No.",
    "Ext No. / DL",
    "Fax No.",
    "Email Address",
    "Email Validity",
    "Domain",
    "Date Added",
    "Email Source",
    "Address 1",
    "Address 2",
    "Postcode",
    "Location (State)",
    "Country",
    "Email Distinct Count",
]

FORMULA_HEADERS = {
    "No. of Users",
    "Industry",
    "Email Solution Provider",
    "Location (State)",
    "Country",
}

CONTACT_FORMULAS = {
    "No. of Users": (
        '=IF(OR([@Domain]="gmail.com",[@Domain]="yahoo.com",'
        '[@Domain]="outlook.com",[@Domain]="hotmail.com"),'
        'VLOOKUP([@[Company Name]],Company[[Company Name]:[Country]],2,FALSE),'
        'VLOOKUP([@Domain],Company[[Domain Vlookup Ref]:[Country]],3,FALSE))'
    ),
    "Industry": (
        '=IF(OR([@Domain]="gmail.com",[@Domain]="yahoo.com",'
        '[@Domain]="outlook.com"),'
        'VLOOKUP([@[Company Name]],Company[[Company Name]:[Country]],3,FALSE),'
        'VLOOKUP([@Domain],Company[[Domain Vlookup Ref]:[Country]],4,FALSE))'
    ),
    "Email Solution Provider": (
        '=IF(OR([@Domain]="gmail.com",[@Domain]="yahoo.com",'
        '[@Domain]="outlook.com",[@Domain]="hotmail.com"),'
        'VLOOKUP([@[Company Name]],Company[[Company Name]:[Country]],14,FALSE),'
        'VLOOKUP([@Domain],Company[[Domain Vlookup Ref]:[Country]],15,FALSE))'
    ),
    "Location (State)": (
        '=VLOOKUP([@Domain],Company[[Domain Vlookup Ref]:[Country]],22,FALSE)'
    ),
    "Country": (
        '=VLOOKUP([@Domain],Company[[Domain Vlookup Ref]:[Country]],23,FALSE)'
    ),
}

# Fields where existing master values should be retained when present.
MASTER_PREFERRED_HEADERS = {
    "Basis",
    "Salesperson",
    "Fedelis Customer",
    "Purchased M365",
    "M365 Renewal Month",
    "Purchase M365 Training",
    "Dropbox",
    "Dropbox Sign",
    "Phone No.",
    "Ext No. / DL",
    "Fax No.",
    "Address 1",
    "Address 2",
    "Postcode",
}

# Fields that should use the most recent non-empty value.
LATEST_CONTACT_HEADERS = {
    "Company Name",
    "Contact Person First Name",
    "Contact Person Last Name",
    "Job Title",
    "Mobile No",
    "Email Address",
}


# =============================================================================
# GENERAL HELPERS
# =============================================================================

def clean_text(value: Any) -> str:
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    text = str(value).strip()

    if text.lower() in {"nan", "none", "null", "nat"}:
        return ""

    return re.sub(r"\s+", " ", text)


def normalize_header(value: Any) -> str:
    text = clean_text(value).lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_email(value: Any) -> str:
    text = clean_text(value).lower()

    if not text:
        return ""

    text = text.replace("mailto:", "").replace(" ", "")
    text = text.replace(",", ".").replace(";", "")

    match = re.search(
        r"[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}",
        text,
        flags=re.IGNORECASE,
    )
    return match.group(0).lower() if match else ""


def extract_emails(value: Any) -> list[str]:
    text = clean_text(value).lower()

    if not text:
        return []

    matches = re.findall(
        r"[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}",
        text,
        flags=re.IGNORECASE,
    )

    output: list[str] = []

    for item in matches:
        email = normalize_email(item)

        if email and email not in output:
            output.append(email)

    return output


def email_domain(value: Any) -> str:
    email = normalize_email(value)
    return email.split("@", 1)[1] if "@" in email else ""


def is_valid_email(value: Any) -> bool:
    email = normalize_email(value)
    return bool(
        re.fullmatch(
            r"[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}",
            email,
            flags=re.IGNORECASE,
        )
    )


def is_personal_email(value: Any) -> bool:
    domain = email_domain(value)

    if not domain:
        return False

    if domain in PERSONAL_EMAIL_DOMAINS:
        return True

    return any(domain.startswith(prefix) for prefix in PERSONAL_DOMAIN_PREFIXES)


def normalize_phone(value: Any) -> str:
    text = clean_text(value)

    if not text:
        return ""

    text = re.sub(r"[^\d+]", "", text)

    if text.startswith("00"):
        text = "+" + text[2:]

    digits = re.sub(r"\D", "", text)

    if text.startswith("+"):
        return text

    if digits.startswith("60"):
        return "+" + digits

    if digits.startswith("0"):
        return "+60" + digits[1:]

    if len(digits) in {9, 10}:
        return "+60" + digits

    return digits


def phone_key(value: Any) -> str:
    digits = re.sub(r"\D", "", normalize_phone(value))
    return digits[-9:] if len(digits) >= 9 else digits


def clean_name(value: Any) -> str:
    text = clean_text(value)

    if not text:
        return ""

    text = re.sub(
        r"\b(Mr|Ms|Mrs|Miss|Dr|Dato|Datuk|Prof|Professor|Ir|Ts)\.?\b",
        "",
        text,
        flags=re.IGNORECASE,
    )
    text = re.sub(r"\s+", " ", text).strip()
    return text.title()


def name_key(value: Any) -> str:
    text = clean_name(value).lower()
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_company(value: Any) -> str:
    text = clean_text(value).lower()

    if not text:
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
        "berhad": "bhd",
        "bhd.": "bhd",
        "private limited": "pte ltd",
        "limited": "ltd",
    }

    for old, new in replacements.items():
        text = text.replace(old, new)

    text = re.sub(r"[^\w\s&]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()

    removable = [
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

    for word in removable:
        text = re.sub(rf"\b{re.escape(word)}\b", "", text)

    return re.sub(r"\s+", "", text).strip()


def split_full_name(full_name: Any) -> tuple[str, str]:
    name = clean_name(full_name)

    if not name:
        return "", ""

    parts = name.split()

    if len(parts) == 1:
        return parts[0], ""

    return parts[0], " ".join(parts[1:])


def unique_join(values: Iterable[Any], separator: str = " | ") -> str:
    output: list[str] = []

    for value in values:
        text = clean_text(value)

        if text and text not in output:
            output.append(text)

    return separator.join(output)


def parse_date(value: Any) -> pd.Timestamp:
    if value is None or clean_text(value) == "":
        return pd.NaT

    # Excel serial date.
    if isinstance(value, (int, float)) and 20000 <= float(value) <= 80000:
        return pd.Timestamp("1899-12-30") + pd.to_timedelta(float(value), unit="D")

    try:
        return pd.to_datetime(value, errors="coerce", format="mixed")
    except TypeError:
        return pd.to_datetime(value, errors="coerce")


def excel_rgb(red: int, green: int, blue: int) -> int:
    # VBA/COM RGB value.
    return red + (green * 256) + (blue * 65536)


def safe_excel_value(value: Any) -> Any:
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, pd.Timestamp):
        if pd.isna(value):
            return ""
        return value.to_pydatetime()

    return value


def make_unique_sheet_name(base: str, existing_names: set[str]) -> str:
    candidate = base[:31]
    counter = 2

    while candidate.lower() in {name.lower() for name in existing_names}:
        suffix = f" {counter}"
        candidate = (base[: 31 - len(suffix)] + suffix)
        counter += 1

    return candidate


# =============================================================================
# COLUMN MAPPING FOR CLEANED CONTACTS
# =============================================================================

CLEANED_ALIASES = {
    "Company Name": ["company name", "company"],
    "Contact Person First Name": [
        "contact person first name",
        "first name",
        "attendees first name",
        "attendee first name",
    ],
    "Contact Person Last Name": [
        "contact person last name",
        "last name",
        "attendees last name",
        "attendee last name",
    ],
    "Full Name": ["full name", "attendees name", "attendee name", "name"],
    "Job Title": ["job title", "job titles", "designation", "position"],
    "Mobile No": ["mobile no", "mobile", "contact", "contact no", "phone"],
    "Phone No.": ["phone no", "phone no.", "telephone", "tel"],
    "Email Address": ["email address", "email", "e mail"],
    "All Emails Found": ["all emails found"],
    "Domain": ["domain", "email domain"],
    "Attended FEDELIS Event": [
        "attended fedelis event",
        "events attended",
        "attended event",
        "event",
    ],
    "Latest Event": ["latest event"],
    "Latest Event Date": ["latest event date"],
    "Date Added": ["date added"],
    "Email Source": ["email source"],
    "Salesperson": ["salesperson", "sales person", "pic"],
    "Basis": ["basis"],
    "Fedelis Customer": ["fedelis customer"],
    "Purchased M365": ["purchased m365", "purchase m365"],
    "M365 Renewal Month": ["m365 renewal month"],
    "Purchase M365 Training": [
        "purchase m365 training",
        "purchased m365 training",
    ],
    "Dropbox": ["dropbox"],
    "Dropbox Sign": ["dropbox sign"],
    "Ext No. / DL": ["ext no dl", "ext no", "dl"],
    "Fax No.": ["fax no", "fax"],
}


def find_dataframe_column(
    columns: Iterable[Any],
    aliases: Iterable[str],
) -> Any | None:
    normalized_to_original: dict[str, Any] = {}

    for column in columns:
        normalized_to_original.setdefault(normalize_header(column), column)

    for alias in aliases:
        found = normalized_to_original.get(normalize_header(alias))

        if found is not None:
            return found

    return None


def dataframe_value(
    row: pd.Series,
    source_columns: dict[str, Any | None],
    target_name: str,
) -> Any:
    source_column = source_columns.get(target_name)

    if source_column is None:
        return ""

    return row.get(source_column, "")


# =============================================================================
# READ CLEANED CONTACTS
# =============================================================================

def read_cleaned_contacts() -> pd.DataFrame:
    print(f"Reading cleaned contacts: {CLEANED_CONTACTS_FILE.name}")

    raw = pd.read_excel(
        CLEANED_CONTACTS_FILE,
        sheet_name=CLEANED_CONTACTS_SHEET,
        dtype=object,
        engine="openpyxl",
    )

    source_columns = {
        target: find_dataframe_column(raw.columns, aliases)
        for target, aliases in CLEANED_ALIASES.items()
    }

    required_found = {
        key: source_columns.get(key)
        for key in [
            "Company Name",
            "Contact Person First Name",
            "Contact Person Last Name",
            "Full Name",
            "Email Address",
            "Mobile No",
        ]
    }

    print("Cleaned Contacts column mapping:")
    for target, source in required_found.items():
        print(f"  {target}: {source if source is not None else '[not found]'}")

    records: list[dict[str, Any]] = []

    for row_number, (_, row) in enumerate(raw.iterrows(), start=2):
        first_name = clean_name(
            dataframe_value(row, source_columns, "Contact Person First Name")
        )
        last_name = clean_name(
            dataframe_value(row, source_columns, "Contact Person Last Name")
        )
        full_name = clean_name(dataframe_value(row, source_columns, "Full Name"))

        # Fill missing first/last names from Full Name only as a fallback.
        fallback_first, fallback_last = split_full_name(full_name)

        if not first_name:
            first_name = fallback_first

        if not last_name:
            last_name = fallback_last

        email = normalize_email(
            dataframe_value(row, source_columns, "Email Address")
        )

        all_emails = extract_emails(
            dataframe_value(row, source_columns, "All Emails Found")
        )

        if email and email not in all_emails:
            all_emails.insert(0, email)

        latest_event_date_raw = dataframe_value(
            row,
            source_columns,
            "Latest Event Date",
        )
        date_added_raw = dataframe_value(row, source_columns, "Date Added")
        latest_event_date = parse_date(latest_event_date_raw)
        date_added = parse_date(date_added_raw)

        event_values = [
            dataframe_value(row, source_columns, "Attended FEDELIS Event"),
            dataframe_value(row, source_columns, "Latest Event"),
        ]

        record = {header: "" for header in CONTACT_HEADERS}
        record.update(
            {
                "0": "",
                "Company Name": clean_text(
                    dataframe_value(row, source_columns, "Company Name")
                ),
                "Basis": clean_text(
                    dataframe_value(row, source_columns, "Basis")
                ),
                "Salesperson": clean_text(
                    dataframe_value(row, source_columns, "Salesperson")
                ),
                "Attended FEDELIS Event": unique_join(event_values),
                "Fedelis Customer": clean_text(
                    dataframe_value(row, source_columns, "Fedelis Customer")
                ),
                "Purchased M365": clean_text(
                    dataframe_value(row, source_columns, "Purchased M365")
                ),
                "M365 Renewal Month": clean_text(
                    dataframe_value(row, source_columns, "M365 Renewal Month")
                ),
                "Purchase M365 Training": clean_text(
                    dataframe_value(row, source_columns, "Purchase M365 Training")
                ),
                "Dropbox": clean_text(
                    dataframe_value(row, source_columns, "Dropbox")
                ),
                "Dropbox Sign": clean_text(
                    dataframe_value(row, source_columns, "Dropbox Sign")
                ),
                "Contact Person First Name": first_name,
                "Contact Person Last Name": last_name,
                "Job Title": clean_text(
                    dataframe_value(row, source_columns, "Job Title")
                ),
                "Mobile No": normalize_phone(
                    dataframe_value(row, source_columns, "Mobile No")
                ),
                "Phone No.": normalize_phone(
                    dataframe_value(row, source_columns, "Phone No.")
                ),
                "Ext No. / DL": clean_text(
                    dataframe_value(row, source_columns, "Ext No. / DL")
                ),
                "Fax No.": clean_text(
                    dataframe_value(row, source_columns, "Fax No.")
                ),
                "Email Address": email,
                "Email Validity": "Valid" if is_valid_email(email) else "",
                "Domain": (
                    email_domain(email)
                    or clean_text(dataframe_value(row, source_columns, "Domain")).lower()
                ),
                "Date Added": TODAY,
                "Email Source": (
                    clean_text(dataframe_value(row, source_columns, "Email Source"))
                    or "Event Pre-Registration Prospect"
                ),
                "Email Distinct Count": len(set(all_emails)),
            }
        )

        record.update(
            {
                "_source_type": "CLEANED",
                "_source_sheet": CLEANED_CONTACTS_SHEET,
                "_source_row": row_number,
                "_master_order": None,
                "_full_name": clean_text(f"{first_name} {last_name}") or full_name,
                "_all_emails": all_emails,
                "_sort_date": (
                    latest_event_date
                    if not pd.isna(latest_event_date)
                    else date_added
                ),
            }
        )

        important = [
            record["Company Name"],
            record["Contact Person First Name"],
            record["Contact Person Last Name"],
            record["Mobile No"],
            record["Email Address"],
        ]

        if any(clean_text(value) for value in important):
            records.append(record)

    return prepare_matching_fields(pd.DataFrame(records))


# =============================================================================
# EXCEL COM HELPERS
# =============================================================================

def get_contacts_table(worksheet: Any) -> Any:
    if CONTACTS_TABLE_NAME:
        try:
            return worksheet.ListObjects(CONTACTS_TABLE_NAME)
        except Exception as exc:
            raise RuntimeError(
                f'Excel table "{CONTACTS_TABLE_NAME}" was not found '
                f'on sheet "{CONTACTS_SHEET}".'
            ) from exc

    if worksheet.ListObjects.Count < 1:
        raise RuntimeError(
            f'No Excel table was found on sheet "{CONTACTS_SHEET}". '
            "The structured formulas require the Contacts data to remain in a table."
        )

    return worksheet.ListObjects(1)


def com_range_to_rows(com_value: Any) -> list[list[Any]]:
    if com_value is None:
        return []

    if not isinstance(com_value, tuple):
        return [[com_value]]

    if com_value and not isinstance(com_value[0], tuple):
        return [list(com_value)]

    return [list(row) for row in com_value]


def get_table_headers(table: Any) -> list[Any]:
    """Return the current Excel table headers as a normal Python list."""
    return [
        value
        for value in com_range_to_rows(table.HeaderRowRange.Value)[0]
    ]


def normalize_contacts_table_structure(table: Any) -> list[Any]:
    """
    Validate the Contacts table using the full required structure, including
    Address 1, Address 2 and Postcode.

    No columns are deleted. The Company sheet and Company table are untouched.
    """
    actual_headers = get_table_headers(table)
    build_actual_header_map(actual_headers)
    return actual_headers


def build_actual_header_map(actual_headers: list[Any]) -> dict[str, Any]:
    normalized_actual = {
        normalize_header(header): header
        for header in actual_headers
    }

    canonical_to_actual: dict[str, Any] = {}
    missing: list[str] = []

    for canonical in CONTACT_HEADERS:
        actual = normalized_actual.get(normalize_header(canonical))

        if actual is None:
            missing.append(canonical)
        else:
            canonical_to_actual[canonical] = actual

    if missing:
        raise RuntimeError(
            "The Contacts table is missing these required columns:\n  - "
            + "\n  - ".join(missing)
        )

    expected_normalized = [normalize_header(header) for header in CONTACT_HEADERS]
    actual_normalized = [normalize_header(header) for header in actual_headers]

    if actual_normalized != expected_normalized:
        raise RuntimeError(
            "The Contacts table columns are not in the exact required order.\n\n"
            f"Expected:\n{CONTACT_HEADERS}\n\n"
            f"Found:\n{actual_headers}"
        )

    return canonical_to_actual


def read_master_contacts(table: Any, actual_headers: list[Any]) -> pd.DataFrame:
    print("Reading current master Contacts table...")

    if table.DataBodyRange is None:
        return prepare_matching_fields(
            pd.DataFrame(columns=CONTACT_HEADERS)
        )

    rows = com_range_to_rows(table.DataBodyRange.Value2)
    records: list[dict[str, Any]] = []
    first_excel_row = int(table.DataBodyRange.Row)

    actual_to_canonical = {
        normalize_header(actual): canonical
        for actual, canonical in zip(actual_headers, CONTACT_HEADERS)
    }

    for offset, values in enumerate(rows):
        record = {header: "" for header in CONTACT_HEADERS}

        for actual_header, value in zip(actual_headers, values):
            canonical = actual_to_canonical[normalize_header(actual_header)]
            record[canonical] = value

        first_name = clean_name(record["Contact Person First Name"])
        last_name = clean_name(record["Contact Person Last Name"])
        email = normalize_email(record["Email Address"])

        record["Contact Person First Name"] = first_name
        record["Contact Person Last Name"] = last_name
        record["Mobile No"] = normalize_phone(record["Mobile No"])
        record["Phone No."] = normalize_phone(record["Phone No."])
        record["Email Address"] = email
        record["Domain"] = email_domain(email) or clean_text(record["Domain"]).lower()

        date_added = parse_date(record["Date Added"])

        record.update(
            {
                "_source_type": "MASTER",
                "_source_sheet": CONTACTS_SHEET,
                "_source_row": first_excel_row + offset,
                "_master_order": offset,
                "_full_name": clean_text(f"{first_name} {last_name}"),
                "_all_emails": [email] if email else [],
                "_sort_date": date_added,
            }
        )

        important = [
            record["0"],
            record["Company Name"],
            first_name,
            last_name,
            record["Mobile No"],
            email,
        ]

        if any(clean_text(value) for value in important):
            records.append(record)

    return prepare_matching_fields(pd.DataFrame(records))


# =============================================================================
# MATCHING AND DEDUPLICATION
# =============================================================================

def prepare_matching_fields(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        for column in [
            "_email",
            "_domain",
            "_phone_key",
            "_name_key",
            "_company_key",
        ]:
            df[column] = pd.Series(dtype=object)
        return df

    df = df.copy()

    df["_email"] = df["Email Address"].apply(normalize_email)
    df["_domain"] = df["_email"].apply(email_domain)
    df["_phone_key"] = df.apply(
        lambda row: (
            phone_key(row["Mobile No"])
            or phone_key(row["Phone No."])
        ),
        axis=1,
    )
    df["_name_key"] = df.apply(
        lambda row: name_key(
            clean_text(
                f'{row.get("Contact Person First Name", "")} '
                f'{row.get("Contact Person Last Name", "")}'
            )
            or row.get("_full_name", "")
        ),
        axis=1,
    )
    df["_company_key"] = df["Company Name"].apply(normalize_company)

    return df


class UnionFind:
    def __init__(self, items: Iterable[int]) -> None:
        self.parent = {item: item for item in items}
        self.rank = {item: 0 for item in items}

    def find(self, item: int) -> int:
        parent = self.parent[item]

        if parent != item:
            self.parent[item] = self.find(parent)

        return self.parent[item]

    def union(self, left: int, right: int) -> None:
        root_left = self.find(left)
        root_right = self.find(right)

        if root_left == root_right:
            return

        if self.rank[root_left] < self.rank[root_right]:
            root_left, root_right = root_right, root_left

        self.parent[root_right] = root_left

        if self.rank[root_left] == self.rank[root_right]:
            self.rank[root_left] += 1


def row_match_keys(row: pd.Series) -> list[str]:
    keys: list[str] = []

    all_emails = row.get("_all_emails", [])

    if not isinstance(all_emails, list):
        all_emails = extract_emails(all_emails)

    primary_email = normalize_email(row.get("_email", ""))

    if primary_email and primary_email not in all_emails:
        all_emails.append(primary_email)

    for email in all_emails:
        normalized = normalize_email(email)

        if normalized and not is_personal_email(normalized):
            keys.append(f"EMAIL::{normalized}")

    name = clean_text(row.get("_name_key", ""))
    phone = clean_text(row.get("_phone_key", ""))
    company = clean_text(row.get("_company_key", ""))
    domain = clean_text(row.get("_domain", ""))

    if name and phone and len(phone) >= 7:
        keys.append(f"NAME_PHONE::{name}::{phone}")

    if name and company and len(company) >= 3:
        keys.append(f"NAME_COMPANY::{name}::{company}")

    if name and domain and not is_personal_email(f"x@{domain}"):
        keys.append(f"NAME_DOMAIN::{name}::{domain}")

    return keys


def create_duplicate_groups(df: pd.DataFrame) -> pd.DataFrame:
    print("Grouping duplicate contacts...")

    if df.empty:
        df = df.copy()
        df["_group_id"] = pd.Series(dtype=object)
        return df

    result = df.copy().reset_index(drop=True)
    union_find = UnionFind(result.index)
    key_owner: dict[str, int] = {}

    for index, row in result.iterrows():
        for key in row_match_keys(row):
            previous = key_owner.get(key)

            if previous is None:
                key_owner[key] = index
            else:
                union_find.union(index, previous)

    root_members: defaultdict[int, list[int]] = defaultdict(list)

    for index in result.index:
        root_members[union_find.find(index)].append(index)

    ordered_groups = sorted(
        root_members.values(),
        key=lambda members: min(
            (
                result.loc[index, "_master_order"]
                for index in members
                if result.loc[index, "_master_order"] is not None
                and not pd.isna(result.loc[index, "_master_order"])
            ),
            default=10**12,
        ),
    )

    group_map: dict[int, str] = {}

    for number, members in enumerate(ordered_groups, start=1):
        group_id = f"G{number:06d}"

        for index in members:
            group_map[index] = group_id

    result["_group_id"] = result.index.map(group_map)
    return result


def sorted_latest_first(group: pd.DataFrame) -> pd.DataFrame:
    """
    Sort a group once by the newest available date.

    Cleaned Contacts wins a tie because it normally contains the newer attendee
    information. This function is intentionally kept lightweight because it is
    called for thousands of groups.
    """
    working = group.copy()
    working["_source_priority"] = working["_source_type"].map(
        {"MASTER": 0, "CLEANED": 1}
    ).fillna(0)

    return working.sort_values(
        by=["_sort_date", "_source_priority", "_source_row"],
        ascending=[False, False, False],
        na_position="last",
        kind="stable",
    )


def first_non_empty(sorted_group: pd.DataFrame, column: str) -> Any:
    """Return the first non-empty value from an already sorted group."""
    if sorted_group.empty or column not in sorted_group.columns:
        return ""

    for value in sorted_group[column].tolist():
        if clean_text(value):
            return value

    return ""


def collect_group_emails(group_records: list[dict[str, Any]]) -> list[str]:
    """Collect distinct non-personal business emails without DataFrame apply."""
    output: list[str] = []
    seen: set[str] = set()

    for record in group_records:
        values = record.get("_all_emails", [])

        if not isinstance(values, list):
            values = extract_emails(values)

        primary = normalize_email(record.get("Email Address", ""))

        if primary:
            values = list(values) + [primary]

        for email in values:
            normalized = normalize_email(email)

            if (
                normalized
                and not is_personal_email(normalized)
                and normalized not in seen
            ):
                seen.add(normalized)
                output.append(normalized)

    return output


def has_repeated_pair(
    records: list[dict[str, Any]],
    left_column: str,
    right_column: str,
) -> bool:
    seen: set[tuple[str, str]] = set()

    for record in records:
        left = clean_text(record.get(left_column, ""))
        right = clean_text(record.get(right_column, ""))

        if not left or not right:
            continue

        key = (left, right)

        if key in seen:
            return True

        seen.add(key)

    return False


def duplicate_reason_fast(
    records: list[dict[str, Any]],
    business_emails: list[str],
) -> str:
    """Determine the duplicate reason using plain Python sets."""
    if len(records) <= 1:
        return "Unique"

    reasons: list[str] = []

    primary_emails = [
        normalize_email(record.get("_email", ""))
        for record in records
    ]
    primary_emails = [email for email in primary_emails if email]

    if len(primary_emails) != len(set(primary_emails)):
        reasons.append("Same email")

    if has_repeated_pair(records, "_name_key", "_phone_key"):
        reasons.append("Same name + phone")

    if has_repeated_pair(records, "_name_key", "_company_key"):
        reasons.append("Same name + company")

    if has_repeated_pair(records, "_name_key", "_domain"):
        reasons.append("Same name + business domain")

    if len(business_emails) > 1:
        reasons.append("Different business emails for same person")

    return " + ".join(reasons) if reasons else "Linked duplicate"


def choose_existing_id_from_sorted(sorted_master: pd.DataFrame) -> Any:
    """Choose the smallest usable original master ID for reporting."""
    values: list[tuple[float, Any]] = []

    if sorted_master.empty:
        return ""

    for raw_value in sorted_master["0"].tolist():
        if not clean_text(raw_value):
            continue

        try:
            numeric = float(raw_value)
            display_value = int(numeric) if numeric.is_integer() else numeric
            values.append((numeric, display_value))
        except (TypeError, ValueError, AttributeError):
            values.append((10**15, raw_value))

    if not values:
        return ""

    values.sort(key=lambda item: item[0])
    return values[0][1]


def merge_one_group(group: pd.DataFrame) -> dict[str, Any]:
    """
    Merge one duplicate group.

    The previous version sorted the same group once for almost every output
    column. With thousands of groups, that caused the program to appear stuck.
    This version sorts each group only once.
    """
    sorted_group = sorted_latest_first(group)
    sorted_master = sorted_group[sorted_group["_source_type"] == "MASTER"]
    sorted_cleaned = sorted_group[sorted_group["_source_type"] == "CLEANED"]

    has_master = not sorted_master.empty
    has_cleaned = not sorted_cleaned.empty

    if has_master and has_cleaned:
        action = "UPDATED EXISTING"
    elif has_cleaned:
        action = "NEWLY ADDED"
    else:
        action = "EXISTING MASTER"

    merged = {header: "" for header in CONTACT_HEADERS}
    merged["0"] = choose_existing_id_from_sorted(sorted_master)

    for header in CONTACT_HEADERS:
        if header in {"0"} | FORMULA_HEADERS:
            continue

        if header in MASTER_PREFERRED_HEADERS:
            value = first_non_empty(sorted_master, header)

            if not clean_text(value):
                value = first_non_empty(sorted_group, header)

            merged[header] = value
        else:
            merged[header] = first_non_empty(sorted_group, header)

    merged["Attended FEDELIS Event"] = unique_join(
        sorted_group["Attended FEDELIS Event"].tolist()
    )

    records = sorted_group.to_dict("records")
    emails = collect_group_emails(records)

    latest_email = normalize_email(merged["Email Address"])

    if latest_email and latest_email not in emails:
        emails.insert(0, latest_email)

    if not latest_email and emails:
        latest_email = emails[0]

    merged["Email Address"] = latest_email
    merged["Domain"] = email_domain(latest_email)
    merged["Email Validity"] = "Valid" if is_valid_email(latest_email) else ""
    merged["Email Distinct Count"] = len(set(emails))

    if has_master:
        merged["Date Added"] = first_non_empty(sorted_master, "Date Added")
    else:
        merged["Date Added"] = TODAY

    merged["Email Source"] = unique_join(
        sorted_group["Email Source"].tolist()
    )

    # Explicitly recover missing names from Cleaned Contacts.
    if not clean_text(merged["Contact Person First Name"]):
        merged["Contact Person First Name"] = first_non_empty(
            sorted_cleaned,
            "Contact Person First Name",
        )

    if not clean_text(merged["Contact Person Last Name"]):
        merged["Contact Person Last Name"] = first_non_empty(
            sorted_cleaned,
            "Contact Person Last Name",
        )

    combined_name = first_non_empty(sorted_group, "_full_name")
    fallback_first, fallback_last = split_full_name(combined_name)

    if not clean_text(merged["Contact Person First Name"]):
        merged["Contact Person First Name"] = fallback_first

    if not clean_text(merged["Contact Person Last Name"]):
        merged["Contact Person Last Name"] = fallback_last

    master_orders = [
        int(value)
        for value in sorted_group["_master_order"].tolist()
        if value is not None and not pd.isna(value)
    ]

    source_rows = [
        (
            f'{record.get("_source_type", "")}:'
            f'{record.get("_source_sheet", "")}!'
            f'{record.get("_source_row", "")}'
        )
        for record in records
    ]

    merged.update(
        {
            "_action": action,
            "_group_id": sorted_group["_group_id"].iloc[0],
            "_duplicate_reason": duplicate_reason_fast(records, emails),
            "_rows_in_group": len(sorted_group),
            "_master_order": min(master_orders) if master_orders else None,
            "_all_emails": emails,
            "_source_rows": unique_join(source_rows),
            "_kept_index": sorted_group.index[0],
        }
    )

    return merged


def merge_groups(
    grouped: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    print("Merging duplicate groups...")

    merged_records: list[dict[str, Any]] = []
    removed_duplicate_records: list[dict[str, Any]] = []
    duplicate_group_records: list[dict[str, Any]] = []

    grouped_object = grouped.groupby("_group_id", sort=False)
    total_groups = int(grouped["_group_id"].nunique())

    for group_number, (group_id, group) in enumerate(
        grouped_object,
        start=1,
    ):
        merged = merge_one_group(group)
        merged_records.append(merged)

        if len(group) > 1:
            reason = merged["_duplicate_reason"]
            kept_index = merged["_kept_index"]

            duplicate_group_records.append(
                {
                    "Duplicate Group ID": group_id,
                    "Rows in Group": len(group),
                    "Reason": reason,
                    "Kept Contact ID": merged["0"],
                    "Kept Company Name": merged["Company Name"],
                    "Kept First Name": merged["Contact Person First Name"],
                    "Kept Last Name": merged["Contact Person Last Name"],
                    "Kept Email": merged["Email Address"],
                    "All Business Emails": unique_join(merged["_all_emails"]),
                    "Sources": merged["_source_rows"],
                }
            )

            for index, row in group.iterrows():
                if index == kept_index:
                    continue

                removed_duplicate_records.append(
                    {
                        "Duplicate Group ID": group_id,
                        "Removal Reason": reason,
                        "Source Type": row["_source_type"],
                        "Source Sheet": row["_source_sheet"],
                        "Source Row": row["_source_row"],
                        "Original Contact ID": row["0"],
                        "Company Name": row["Company Name"],
                        "Contact Person First Name": row[
                            "Contact Person First Name"
                        ],
                        "Contact Person Last Name": row[
                            "Contact Person Last Name"
                        ],
                        "Job Title": row["Job Title"],
                        "Mobile No": row["Mobile No"],
                        "Phone No.": row["Phone No."],
                        "Email Address": row["Email Address"],
                        "Domain": row["Domain"],
                        "Kept Contact ID": merged["0"],
                        "Kept Email": merged["Email Address"],
                    }
                )

        if group_number % 500 == 0 or group_number == total_groups:
            print(
                f"  Merged {group_number:,} of "
                f"{total_groups:,} groups..."
            )

    merged_df = pd.DataFrame(merged_records)
    removed_duplicates_df = pd.DataFrame(removed_duplicate_records)
    duplicate_groups_df = pd.DataFrame(duplicate_group_records)

    if merged_df.empty:
        return merged_df, removed_duplicates_df, duplicate_groups_df

    existing = merged_df[merged_df["_master_order"].notna()].copy()
    new = merged_df[merged_df["_master_order"].isna()].copy()

    existing = existing.sort_values("_master_order", kind="stable")
    new = new.sort_values(
        by=[
            "Company Name",
            "Contact Person First Name",
            "Contact Person Last Name",
            "Email Address",
        ],
        kind="stable",
    )

    final = pd.concat([existing, new], ignore_index=True)
    final = final.reset_index(drop=True)

    # Rebuild a clean sequential side number after filtering and deduplication.
    final["0"] = range(1, len(final) + 1)

    # Update report IDs so they match the final sequential numbering.
    group_to_final_id = dict(zip(final["_group_id"], final["0"]))

    if not duplicate_groups_df.empty:
        duplicate_groups_df["Kept Contact ID"] = (
            duplicate_groups_df["Duplicate Group ID"]
            .map(group_to_final_id)
            .fillna("")
        )

    if not removed_duplicates_df.empty:
        removed_duplicates_df["Kept Contact ID"] = (
            removed_duplicates_df["Duplicate Group ID"]
            .map(group_to_final_id)
            .fillna("")
        )

    # Internal value is no longer required after the reports are built.
    if "_kept_index" in final.columns:
        final = final.drop(columns=["_kept_index"])

    return final, removed_duplicates_df, duplicate_groups_df


# =============================================================================
# FILTER PERSONAL EMAILS
# =============================================================================

def remove_personal_email_rows(
    combined: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    personal_mask = combined["Email Address"].apply(is_personal_email)

    removed = combined[personal_mask].copy()
    eligible = combined[~personal_mask].copy()

    if not removed.empty:
        removed["Removal Reason"] = (
            "Personal/free email domain: "
            + removed["Email Address"].apply(email_domain)
        )

    return eligible.reset_index(drop=True), removed.reset_index(drop=True)


# =============================================================================
# WRITE CONTACTS TABLE
# =============================================================================

def resize_and_write_contacts_table(
    worksheet: Any,
    table: Any,
    actual_headers: list[Any],
    final_contacts: pd.DataFrame,
) -> None:
    print("Writing final Contacts table...")

    row_count = len(final_contacts)
    column_count = len(actual_headers)

    if row_count == 0:
        raise RuntimeError(
            "No contacts remain after filtering. The Contacts table was not changed."
        )

    header_row = int(table.HeaderRowRange.Row)
    first_column = int(table.Range.Column)
    last_column = first_column + column_count - 1
    last_row = header_row + row_count

    new_table_range = worksheet.Range(
        worksheet.Cells(header_row, first_column),
        worksheet.Cells(last_row, last_column),
    )
    table.Resize(new_table_range)

    actual_to_canonical = {
        normalize_header(actual): canonical
        for actual, canonical in zip(actual_headers, CONTACT_HEADERS)
    }

    output_rows: list[tuple[Any, ...]] = []

    for _, row in final_contacts.iterrows():
        output_row: list[Any] = []

        for actual_header in actual_headers:
            canonical = actual_to_canonical[normalize_header(actual_header)]

            if canonical in FORMULA_HEADERS:
                output_row.append("")
            else:
                output_row.append(safe_excel_value(row.get(canonical, "")))

        output_rows.append(tuple(output_row))

    table.DataBodyRange.Value = tuple(output_rows)

    # Reapply exact structured formulas to every row in the formula columns.
    canonical_to_actual = {
        canonical: actual
        for actual, canonical in zip(actual_headers, CONTACT_HEADERS)
    }

    for canonical_header, formula in CONTACT_FORMULAS.items():
        actual_header = canonical_to_actual[canonical_header]
        formula_range = table.ListColumns(actual_header).DataBodyRange
        formula_range.Formula = formula

    # Rebuild the first "0" column as an automatic sequence:
    # first row = 1, each next row = previous row + 1.
    number_header = canonical_to_actual["0"]
    number_range = table.ListColumns(number_header).DataBodyRange

    if number_range is not None and number_range.Rows.Count >= 1:
        number_range.Cells(1, 1).Value = 1

        if number_range.Rows.Count >= 2:
            second_cell = number_range.Cells(2, 1)
            second_cell.FormulaR1C1 = "=R[-1]C+1"

            if number_range.Rows.Count > 2:
                fill_range = worksheet.Range(
                    second_cell,
                    number_range.Cells(number_range.Rows.Count, 1),
                )
                second_cell.AutoFill(
                    Destination=fill_range,
                    Type=0,
                )

    # Preserve/standardize date formatting.
    date_header = canonical_to_actual["Date Added"]
    table.ListColumns(date_header).DataBodyRange.NumberFormat = "dd/mm/yyyy"

    # Highlight new and updated rows in the Contacts table.
    green = excel_rgb(*NEW_CONTACT_RGB)
    yellow = excel_rgb(*UPDATED_CONTACT_RGB)

    first_data_row = int(table.DataBodyRange.Row)

    for offset, action in enumerate(final_contacts["_action"].tolist()):
        row_range = worksheet.Range(
            worksheet.Cells(first_data_row + offset, first_column),
            worksheet.Cells(first_data_row + offset, last_column),
        )

        if action == "NEWLY ADDED":
            row_range.Interior.Color = green
        elif action == "UPDATED EXISTING":
            row_range.Interior.Color = yellow
        else:
            # Restore "no fill" only for unchanged rows. Table formatting remains.
            row_range.Interior.Pattern = -4142  # xlNone


# =============================================================================
# REPORT SHEETS
# =============================================================================

def delete_sheet_if_exists(workbook: Any, sheet_name: str) -> None:
    for index in range(1, workbook.Worksheets.Count + 1):
        worksheet = workbook.Worksheets(index)

        if str(worksheet.Name).lower() == sheet_name.lower():
            worksheet.Delete()
            return


def write_report_sheet(
    workbook: Any,
    sheet_name: str,
    dataframe: pd.DataFrame,
    *,
    highlight_rgb: tuple[int, int, int] | None = None,
) -> None:
    delete_sheet_if_exists(workbook, sheet_name)

    worksheet = workbook.Worksheets.Add(
        After=workbook.Worksheets(workbook.Worksheets.Count)
    )
    worksheet.Name = sheet_name

    if dataframe.empty:
        dataframe = pd.DataFrame({"Status": ["No rows"]})

    headers = list(dataframe.columns)
    rows = [
        tuple(safe_excel_value(value) for value in row)
        for row in dataframe.itertuples(index=False, name=None)
    ]

    header_range = worksheet.Range(
        worksheet.Cells(1, 1),
        worksheet.Cells(1, len(headers)),
    )
    header_range.Value = (tuple(headers),)
    header_range.Font.Bold = True
    header_range.Font.Color = excel_rgb(255, 255, 255)
    header_range.Interior.Color = excel_rgb(31, 78, 120)
    header_range.WrapText = True

    if rows:
        data_range = worksheet.Range(
            worksheet.Cells(2, 1),
            worksheet.Cells(1 + len(rows), len(headers)),
        )
        data_range.Value = tuple(rows)
        data_range.WrapText = True

        if highlight_rgb is not None:
            data_range.Interior.Color = excel_rgb(*highlight_rgb)

    used_range = worksheet.UsedRange
    used_range.AutoFilter()
    worksheet.Application.ActiveWindow.SplitRow = 1
    worksheet.Application.ActiveWindow.FreezePanes = True

    # Use a bounded width so very long source strings do not create huge columns.
    used_range.Columns.AutoFit()

    for column_number in range(1, len(headers) + 1):
        column = worksheet.Columns(column_number)

        if column.ColumnWidth > 45:
            column.ColumnWidth = 45

        if column.ColumnWidth < 12:
            column.ColumnWidth = 12


def build_contacts_with_duplicates_view(
    master_contacts: pd.DataFrame,
    grouped: pd.DataFrame,
    final_contacts: pd.DataFrame,
    removed_personal: pd.DataFrame,
) -> pd.DataFrame:
    """
    Build an audit sheet that keeps every original master row in its original
    position, including existing duplicates.

    The exact Contacts columns appear first. Audit columns are added on the
    right. New contacts are appended after the original master rows.
    """
    audit_columns = [
        "Audit Status",
        "Duplicate Group ID",
        "Duplicate Reason",
        "Final Contact ID",
        "Original Master Row",
    ]

    if master_contacts.empty:
        master_sorted = pd.DataFrame(columns=CONTACT_HEADERS)
    else:
        master_sorted = master_contacts.sort_values(
            "_master_order",
            kind="stable",
        ).copy()

    # Identify master rows removed because of a personal/free email.
    personal_master_keys: set[tuple[str, Any]] = set()

    if not removed_personal.empty:
        for _, row in removed_personal[
            removed_personal["_source_type"] == "MASTER"
        ].iterrows():
            personal_master_keys.add(
                (clean_text(row["_source_sheet"]), row["_source_row"])
            )

    # Map each eligible original master row back to its duplicate group.
    master_row_to_group: dict[tuple[str, Any], str] = {}

    if not grouped.empty:
        for _, row in grouped[
            grouped["_source_type"] == "MASTER"
        ].iterrows():
            master_row_to_group[
                (clean_text(row["_source_sheet"]), row["_source_row"])
            ] = clean_text(row["_group_id"])

    # Count only MASTER rows in each group. This is what determines whether
    # the original master database itself already contained duplicate rows.
    master_count_by_group: dict[str, int] = {}

    if not grouped.empty:
        master_group_counts = (
            grouped[grouped["_source_type"] == "MASTER"]
            .groupby("_group_id")
            .size()
        )
        master_count_by_group = {
            clean_text(group_id): int(count)
            for group_id, count in master_group_counts.items()
        }

    final_by_group: dict[str, dict[str, Any]] = {}

    if not final_contacts.empty:
        for _, row in final_contacts.iterrows():
            final_by_group[clean_text(row["_group_id"])] = row.to_dict()

    audit_records: list[dict[str, Any]] = []

    # Keep all original master rows in precisely the same order.
    for _, master_row in master_sorted.iterrows():
        record = {
            header: master_row.get(header, "")
            for header in CONTACT_HEADERS
        }

        source_key = (
            clean_text(master_row.get("_source_sheet", "")),
            master_row.get("_source_row", ""),
        )

        group_id = master_row_to_group.get(source_key, "")
        final_row = final_by_group.get(group_id, {})
        master_duplicate_count = master_count_by_group.get(group_id, 0)

        if source_key in personal_master_keys:
            status = "REMOVED PERSONAL EMAIL"
            reason = (
                "Personal/free email domain: "
                + email_domain(master_row.get("Email Address", ""))
            )
            final_id = ""
        elif group_id and master_duplicate_count > 1:
            status = "EXISTING DUPLICATE - RETAINED"
            reason = clean_text(final_row.get("_duplicate_reason", ""))
            final_id = final_row.get("0", "")
        elif group_id and clean_text(final_row.get("_action", "")) == "UPDATED EXISTING":
            status = "UPDATED EXISTING"
            reason = clean_text(final_row.get("_duplicate_reason", ""))
            final_id = final_row.get("0", "")
        else:
            status = "EXISTING MASTER"
            reason = clean_text(final_row.get("_duplicate_reason", ""))
            final_id = final_row.get("0", record.get("0", ""))

        record.update(
            {
                "Audit Status": status,
                "Duplicate Group ID": group_id,
                "Duplicate Reason": reason,
                "Final Contact ID": final_id,
                "Original Master Row": master_row.get("_source_row", ""),
            }
        )
        audit_records.append(record)

    # Append only genuinely new final contacts after the original master rows.
    new_contacts = final_contacts[
        final_contacts["_action"] == "NEWLY ADDED"
    ].copy()

    if not new_contacts.empty:
        new_contacts = new_contacts.sort_values(
            by=[
                "Company Name",
                "Contact Person First Name",
                "Contact Person Last Name",
                "Email Address",
            ],
            kind="stable",
        )

        for _, new_row in new_contacts.iterrows():
            record = {
                header: new_row.get(header, "")
                for header in CONTACT_HEADERS
            }
            record.update(
                {
                    "Audit Status": "NEWLY ADDED",
                    "Duplicate Group ID": new_row.get("_group_id", ""),
                    "Duplicate Reason": new_row.get("_duplicate_reason", ""),
                    "Final Contact ID": new_row.get("0", ""),
                    "Original Master Row": "",
                }
            )
            audit_records.append(record)

    return pd.DataFrame(
        audit_records,
        columns=CONTACT_HEADERS + audit_columns,
    )


def write_contacts_with_duplicates_sheet(
    workbook: Any,
    dataframe: pd.DataFrame,
) -> None:
    """
    Write the audit view and colour rows by status.

    Red: existing duplicate row retained in its original position.
    Green: newly added contact.
    Yellow: existing contact updated by Cleaned Contacts.
    Grey: removed because it used a personal/free email.
    """
    sheet_name = "Contacts With Duplicates"
    delete_sheet_if_exists(workbook, sheet_name)

    worksheet = workbook.Worksheets.Add(
        After=workbook.Worksheets(workbook.Worksheets.Count)
    )
    worksheet.Name = sheet_name

    if dataframe.empty:
        dataframe = pd.DataFrame({"Status": ["No rows"]})

    headers = list(dataframe.columns)
    rows = [
        tuple(safe_excel_value(value) for value in row)
        for row in dataframe.itertuples(index=False, name=None)
    ]

    header_range = worksheet.Range(
        worksheet.Cells(1, 1),
        worksheet.Cells(1, len(headers)),
    )
    header_range.Value = (tuple(headers),)
    header_range.Font.Bold = True
    header_range.Font.Color = excel_rgb(255, 255, 255)
    header_range.Interior.Color = excel_rgb(31, 78, 120)
    header_range.WrapText = True

    if rows:
        data_range = worksheet.Range(
            worksheet.Cells(2, 1),
            worksheet.Cells(1 + len(rows), len(headers)),
        )
        data_range.Value = tuple(rows)
        data_range.WrapText = True

        status_column = headers.index("Audit Status") + 1
        red = excel_rgb(*DUPLICATE_CONTACT_RGB)
        green = excel_rgb(*NEW_CONTACT_RGB)
        yellow = excel_rgb(*UPDATED_CONTACT_RGB)
        grey = excel_rgb(*REMOVED_PERSONAL_RGB)

        for row_offset in range(len(rows)):
            excel_row = row_offset + 2
            status = clean_text(
                worksheet.Cells(excel_row, status_column).Value
            )

            row_range = worksheet.Range(
                worksheet.Cells(excel_row, 1),
                worksheet.Cells(excel_row, len(headers)),
            )

            if status == "EXISTING DUPLICATE - RETAINED":
                row_range.Interior.Color = red
            elif status == "NEWLY ADDED":
                row_range.Interior.Color = green
            elif status == "UPDATED EXISTING":
                row_range.Interior.Color = yellow
            elif status == "REMOVED PERSONAL EMAIL":
                row_range.Interior.Color = grey

    used_range = worksheet.UsedRange
    used_range.AutoFilter()

    worksheet.Activate()
    worksheet.Application.ActiveWindow.SplitRow = 1
    worksheet.Application.ActiveWindow.FreezePanes = True

    used_range.Columns.AutoFit()

    for column_number in range(1, len(headers) + 1):
        column = worksheet.Columns(column_number)

        if column.ColumnWidth > 45:
            column.ColumnWidth = 45

        if column.ColumnWidth < 12:
            column.ColumnWidth = 12


def build_report_dataframes(
    final_contacts: pd.DataFrame,
    removed_personal: pd.DataFrame,
    removed_duplicates: pd.DataFrame,
    duplicate_groups: pd.DataFrame,
    master_contacts: pd.DataFrame,
    grouped: pd.DataFrame,
    master_count: int,
    cleaned_count: int,
) -> dict[str, pd.DataFrame]:
    contact_export_columns = CONTACT_HEADERS.copy()

    newly_added = final_contacts[
        final_contacts["_action"] == "NEWLY ADDED"
    ][contact_export_columns].copy()

    updated_existing = final_contacts[
        final_contacts["_action"] == "UPDATED EXISTING"
    ][contact_export_columns].copy()

    contacts_with_duplicates = build_contacts_with_duplicates_view(
        master_contacts=master_contacts,
        grouped=grouped,
        final_contacts=final_contacts,
        removed_personal=removed_personal,
    )

    removed_personal_columns = [
        "Removal Reason",
        "_source_type",
        "_source_sheet",
        "_source_row",
        "0",
        "Company Name",
        "Contact Person First Name",
        "Contact Person Last Name",
        "Job Title",
        "Mobile No",
        "Phone No.",
        "Email Address",
        "Domain",
        "Date Added",
        "Email Source",
    ]

    if removed_personal.empty:
        removed_personal_report = pd.DataFrame(columns=removed_personal_columns)
    else:
        removed_personal_report = removed_personal[
            removed_personal_columns
        ].rename(
            columns={
                "_source_type": "Source Type",
                "_source_sheet": "Source Sheet",
                "_source_row": "Source Row",
            }
        )

    summary = pd.DataFrame(
        {
            "Item": [
                "Master Contacts read",
                "Cleaned Contacts read",
                "Personal-email rows removed",
                "Duplicate rows removed",
                "Duplicate groups",
                "Existing contacts updated",
                "New contacts added",
                "Final Contacts rows",
                "Output workbook",
                "Colour guide",
                "Duplicate logic",
            ],
            "Value": [
                master_count,
                cleaned_count,
                len(removed_personal),
                len(removed_duplicates),
                len(duplicate_groups),
                len(updated_existing),
                len(newly_added),
                len(final_contacts),
                str(OUTPUT_FILE),
                (
                    "Contacts: Green = newly added; Yellow = updated existing. "
                    "Contacts With Duplicates: Red = duplicate existing row; "
                    "Grey = removed personal email."
                ),
                (
                    "Same business email, same name + phone, "
                    "same name + company, or same name + business domain. "
                    "For duplicates, the latest non-empty contact details are kept."
                ),
            ],
        }
    )

    return {
        "Merge Summary": summary,
        "Contacts With Duplicates": contacts_with_duplicates,
        "Newly Added": newly_added,
        "Updated Existing": updated_existing,
        "Removed Personal Emails": removed_personal_report,
        "Removed Duplicates": removed_duplicates,
        "Duplicate Groups": duplicate_groups,
    }


# =============================================================================
# MAIN
# =============================================================================

def main() -> None:
    if not CLEANED_CONTACTS_FILE.exists():
        raise FileNotFoundError(
            f"Cleaned contacts file not found:\n{CLEANED_CONTACTS_FILE}"
        )

    if not MASTER_FILE.exists():
        raise FileNotFoundError(
            f"Master workbook not found:\n{MASTER_FILE}"
        )

    if OUTPUT_FILE.exists():
        try:
            OUTPUT_FILE.unlink()
        except PermissionError as exc:
            raise PermissionError(
                f"Close this workbook before running the script:\n{OUTPUT_FILE}"
            ) from exc

    shutil.copy2(MASTER_FILE, OUTPUT_FILE)

    excel = None
    workbook = None

    try:
        print("Starting Microsoft Excel...")
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False

        workbook = excel.Workbooks.Open(
            str(OUTPUT_FILE.resolve()),
            UpdateLinks=0,
            ReadOnly=False,
            IgnoreReadOnlyRecommended=True,
        )

        contacts_sheet = workbook.Worksheets(CONTACTS_SHEET)
        contacts_table = get_contacts_table(contacts_sheet)

        # Validate the complete Contacts table structure, including
        # Address 1, Address 2 and Postcode.
        actual_headers = normalize_contacts_table_structure(contacts_table)

        master_contacts = read_master_contacts(
            contacts_table,
            actual_headers,
        )
        cleaned_contacts = read_cleaned_contacts()

        print(f"Master Contacts rows read: {len(master_contacts)}")
        print(f"Cleaned Contacts rows read: {len(cleaned_contacts)}")

        combined = pd.concat(
            [master_contacts, cleaned_contacts],
            ignore_index=True,
            sort=False,
        )

        eligible, removed_personal = remove_personal_email_rows(combined)

        print(f"Personal-email rows removed: {len(removed_personal)}")

        grouped = create_duplicate_groups(eligible)
        (
            final_contacts,
            removed_duplicates,
            duplicate_groups,
        ) = merge_groups(grouped)

        print(f"Duplicate rows removed: {len(removed_duplicates)}")
        print(f"Duplicate groups found: {len(duplicate_groups)}")
        print(f"Final Contacts rows: {len(final_contacts)}")

        resize_and_write_contacts_table(
            contacts_sheet,
            contacts_table,
            actual_headers,
            final_contacts,
        )

        reports = build_report_dataframes(
            final_contacts=final_contacts,
            removed_personal=removed_personal,
            removed_duplicates=removed_duplicates,
            duplicate_groups=duplicate_groups,
            master_contacts=master_contacts,
            grouped=grouped,
            master_count=len(master_contacts),
            cleaned_count=len(cleaned_contacts),
        )

        print("Writing report sheets...")

        for sheet_name in REPORT_SHEETS:
            if sheet_name == "Contacts With Duplicates":
                write_contacts_with_duplicates_sheet(
                    workbook,
                    reports[sheet_name],
                )
                continue

            highlight = None

            if sheet_name == "Newly Added":
                highlight = NEW_CONTACT_RGB
            elif sheet_name == "Updated Existing":
                highlight = UPDATED_CONTACT_RGB

            write_report_sheet(
                workbook,
                sheet_name,
                reports[sheet_name],
                highlight_rgb=highlight,
            )

        # Recalculate the lookup formulas against the preserved Company table.
        excel.Calculation = -4105  # xlCalculationAutomatic
        excel.CalculateFullRebuild()

        workbook.Save()

        # Close Excel before checking the file so all data is fully flushed
        # to disk. A timestamped name is used for every run so an older output
        # cannot be silently overwritten or confused with the new result.
        workbook.Close(SaveChanges=True)
        workbook = None

        excel.Quit()
        excel = None

        if not OUTPUT_FILE.is_file():
            raise RuntimeError(
                "Excel reported that the workbook was saved, but the output "
                f"file could not be found at:\n{OUTPUT_FILE}"
            )

        output_size = OUTPUT_FILE.stat().st_size

        if output_size <= 0:
            raise RuntimeError(
                f"The output file exists but is empty:\n{OUTPUT_FILE}"
            )

        print()
        print("Merge completed successfully.")
        print(f"Verified output file:\n{OUTPUT_FILE}")
        print(f"File size: {output_size:,} bytes")
        print(
            f"New contacts added: "
            f'{len(reports["Newly Added"])}'
        )
        print(
            f"Existing contacts updated: "
            f'{len(reports["Updated Existing"])}'
        )
        print(
            f"Personal-email rows removed: "
            f'{len(reports["Removed Personal Emails"])}'
        )
        print(
            f"Duplicate rows removed: "
            f'{len(reports["Removed Duplicates"])}'
        )
        print(
            f'Contacts With Duplicates rows: '
            f'{len(reports["Contacts With Duplicates"])}'
        )

        # Open File Explorer and select the exact output file.
        try:
            subprocess.Popen(
                ["explorer.exe", f"/select,{OUTPUT_FILE}"],
                close_fds=True,
            )
        except Exception:
            pass

    except Exception:
        # Do not leave a partially saved Excel process running.
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass

        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass

        raise

    else:
        if workbook is not None:
            workbook.Close(SaveChanges=True)

        if excel is not None:
            excel.Quit()


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print()
        print("ERROR:")
        print(error)
        print()
        print(
            "Make sure both Excel files are closed and that the filenames "
            "in the CONFIGURATION section are correct."
        )
        sys.exit(1)
