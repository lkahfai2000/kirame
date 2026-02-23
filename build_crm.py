"""
Plaza Sing CRM Builder — Phase 1: Cleanup & Standardization
Combines all monthly tabs from 2 Excel files into a single CRM Excel file.
"""
import pandas as pd
import numpy as np
import re
from datetime import datetime, date
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TODAY = date(2026, 2, 23)

# ─── Source files and sheets to process ───────────────────────────────────────
FILES = {
    "Plaza Sing Dec 2023-2024.xlsx": {
        "skip": ["do not delete"],
        "month_map": {
            "Dec 2023": "Dec 2023", "Jan": "Jan 2024", "Feb": "Feb 2024",
            "Mar": "Mar 2024", "Apr": "Apr 2024", "May": "May 2024",
            "Jun": "Jun 2024", "July": "Jul 2024", "Aug": "Aug 2024",
            "Sept": "Sep 2024", "Oct": "Oct 2024", "Nov": "Nov 2024",
            "Dec": "Dec 2024",
        },
    },
    "Plaza Sing 2025.xlsx": {
        "skip": ["Eyemask", "Sheet2"],
        "month_map": {
            "JAN ": "Jan 2025", "JAN": "Jan 2025", "FEB": "Feb 2025",
            "MAR": "Mar 2025", "APR": "Apr 2025", "MAY": "May 2025",
            "JUN": "Jun 2025", "JUL": "Jul 2025", "AUG": "Aug 2025",
            "SEP": "Sep 2025", "OCT": "Oct 2025", "NOV": "Nov 2025",
            "DEC": "Dec 2025",
        },
    },
}

# Unified column mapping — maps raw column names to clean names
COL_MAP = {
    "Name": "Customer Name",
    "Mobile number ": "Mobile",
    "Mobile number": "Mobile",
    "Service": "Service",
    "Style": "Style",
    "Payment ": "Payment Method",
    "Payment": "Payment Method",
    "Price": "Price",
    "Invoice no.": "Invoice No",
    "Approval code": "Approval Code",
    "Staff": "Staff",
    "Date": "Visit Date",
    "Date.1": "Visit Date",
    "After today (Current)": "Sessions Remaining",
    "Current Package": "Current Package",
    "After today (New)": "Sessions Remaining (New)",
    "New Package": "New Package",
    "Remark": "Remark",
}

DAYS_OF_WEEK = {
    "monday", "tuesday", "wednesday", "thursday", "friday",
    "saturday", "sunday", "saturaday",  # typo in data
}

# ─── Step 1: Parse & Combine ─────────────────────────────────────────────────

def load_all_sheets():
    """Read all monthly sheets from both files into one DataFrame."""
    all_frames = []

    for filename, config in FILES.items():
        filepath = f"/home/user/kirame/{filename}"
        xl = pd.ExcelFile(filepath)

        for sheet_name in xl.sheet_names:
            stripped = sheet_name.strip()
            if sheet_name in config["skip"] or stripped in config["skip"]:
                continue
            if sheet_name not in config["month_map"] and stripped not in config["month_map"]:
                continue

            source_month = config["month_map"].get(sheet_name) or config["month_map"].get(stripped)
            df = pd.read_excel(filepath, sheet_name=sheet_name)

            # Handle sheets where first column is "Date" instead of "Name" (May-Dec 2025)
            first_col = df.columns[0]
            if first_col == "Date" and "Date.1" in df.columns:
                df = df.rename(columns={"Date": "Name", "Date.1": "Date"})
            elif first_col == "Date" and "Date.1" not in df.columns:
                # Some sheets use Date as first col but have no Date.1
                # Check if second column looks like names
                pass

            # Keep only columns we know about
            rename = {}
            keep = []
            for col in df.columns:
                if col in COL_MAP:
                    rename[col] = COL_MAP[col]
                    keep.append(col)

            df = df[keep].rename(columns=rename)
            df["Source Month"] = source_month
            all_frames.append(df)

    combined = pd.concat(all_frames, ignore_index=True)
    print(f"  Combined: {len(combined)} raw rows from {len(all_frames)} sheets")
    return combined


def is_junk_row(row):
    """Detect header/separator rows (dates or day names in the Name column)."""
    name = row.get("Customer Name")
    if pd.isna(name):
        return True

    name_str = str(name).strip().lower()

    # Day of week
    if name_str in DAYS_OF_WEEK:
        return True

    # Date-like values (e.g., "2025-01-01 00:00:00", "1 Sept")
    if re.match(r"^\d{4}-\d{2}-\d{2}", name_str):
        return True
    if re.match(r"^\d{1,2}\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)", name_str):
        return True

    # Target rows
    if "target" in name_str:
        return True

    return False


def remove_junk_rows(df):
    """Remove header rows, separators, and fully empty rows."""
    before = len(df)
    mask = df.apply(is_junk_row, axis=1)
    df = df[~mask].reset_index(drop=True)

    # Also remove rows where Customer Name AND Mobile are both missing
    df = df.dropna(subset=["Customer Name", "Mobile"], how="all").reset_index(drop=True)

    print(f"  Removed {before - len(df)} junk rows, {len(df)} remaining")
    return df


# ─── Step 2: Data Cleaning ───────────────────────────────────────────────────

def clean_mobile(val):
    """Standardize mobile numbers. For dual numbers, keep first."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    # Handle dual numbers
    if "/" in s:
        s = s.split("/")[0]
    # Remove spaces, dashes, dots
    s = re.sub(r"[\s\-\.]", "", s)
    # Remove country code prefixes (e.g., 614..., 65...)
    if len(s) > 8 and s.startswith("65"):
        s = s[2:]
    elif len(s) > 10:
        # Likely has country code, take last 8 digits
        s = s[-8:]
    # Remove any non-digit characters
    s = re.sub(r"[^\d]", "", s)
    return s if s else None


def clean_name(val):
    """Standardize customer names."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    # Skip if it looks like a date
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):
        return None
    # Title case
    s = s.title()
    return s if s else None


def clean_service(val):
    """Map service values to canonical names."""
    if pd.isna(val):
        return None
    s = str(val).strip().lower()

    # Package purchase rows (description in service column)
    if "session" in s or "foc" in s or "credit" in s or "deposit" in s:
        return "Package Purchase"
    if "alacarte" in s or "updated" in s:
        return None

    if "kira" in s and "touchup" in s:
        return "Kira Touchup"
    if "kira" in s and "touch up" in s:
        return "Kira Touchup"
    if "kira" in s and "trial" in s:
        return "Kira Trial"
    if "kira" in s:
        return "Kira"
    if "kiri" in s and "trial" in s:
        return "Kiri Trial"
    if "kiri" in s and "touchup" in s:
        return "Kiri Touchup"
    if "kiri" in s:
        return "Kiri"
    if "kiki" in s and "touchup" in s:
        return "Kiki Touchup"
    if "kiki" in s and "touch up" in s:
        return "Kiki Touchup"
    if "kiki" in s and "trial" in s:
        return "Kiki Trial"
    if "kiki" in s:
        return "Kiki"
    if "kimi" in s and "trial" in s:
        return "Kimi Trial"
    if "kimi" in s:
        return "Kimi"
    if "klash" in s:
        return "Klash"
    if "3d" in s:
        return "3D"
    if "removal" in s:
        return "Removal"
    if "touchup" in s or "touch up" in s:
        return "Touchup"
    if "trial" in s:
        return "Trial"
    if "lash spa" in s or "lashspa" in s:
        return "Lash Spa"
    if "eyemask" in s:
        return "Eyemask"
    if "lower" in s:
        return "Lower Lash"

    return str(val).strip().title()


def clean_payment(val):
    """Parse payment method into clean categories."""
    if pd.isna(val):
        return None
    s = str(val).strip().lower()

    if s in ["package", "packge", "pacakage", "pacjage", "pacakge", "pkg", "use pacakge"]:
        return "Package"
    if s.startswith("package") or s.startswith("pkg ") or s.startswith("pkg9"):
        return "Package"
    if s.startswith("cc") or s == "credit card":
        return "CC"
    if s.startswith("credit") or s.startswith("-") and any(c.isdigit() for c in s):
        return "Credit"
    if s in ["nets", "net", "ntes", "nest"]:
        return "Nets"
    if "atome" in s:
        return "Atome"
    if "paylah" in s or "paylay" in s:
        return "PayLah"
    if s.startswith("paynow") or s.startswith("payynow") or s == "paynow to yp" or s == "pay to yp":
        return "PayNow"
    if "cash" in s:
        return "Cash"
    if "grab" in s:
        return "GrabPay"
    if s.startswith("rectif") or s.startswith("recitf") or s.startswith("retif"):
        return "Rectify"
    if s.startswith("redo") or s == "waived/redo" or s == "complimentary/redo":
        return "Redo"
    if s.startswith("waive"):
        return "Waived"
    if s.startswith("complimentary") or s == "foc from referral":
        return "Complimentary"
    if s.startswith("influencer"):
        return "Complimentary"
    if "refund" in s:
        return "Refund"
    if "void" in s or "no cc" in s or "target" in s:
        return None
    if s in ["na", "-", "f", "??", "paid", "not paid", "no more", "add more",
             "balance 500", "half payment/cc", "havent deduct", "haven deduct",
             "no deduct.", "11"]:
        return "Other"
    if "bank transfer" in s:
        return "Bank Transfer"
    if s.startswith("paid"):
        return "Other"
    if s.startswith("using "):
        return "Package"

    return "Other"


def clean_price(val):
    """Convert price to numeric."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    # Extract number from patterns like "credit-$169.2" or "credit-120"
    match = re.search(r"[\d]+\.?\d*", s)
    if match:
        try:
            return float(match.group())
        except ValueError:
            return None
    return None


def parse_visit_date(val):
    """Parse various date formats to datetime."""
    if pd.isna(val):
        return None
    if isinstance(val, (datetime, pd.Timestamp)):
        return pd.Timestamp(val)
    s = str(val).strip()
    # Try common formats
    for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"]:
        try:
            return pd.Timestamp(datetime.strptime(s, fmt))
        except ValueError:
            continue
    return None


def parse_sessions_remaining(val):
    """Extract numeric sessions remaining from mixed data.
    Values > 50 are likely dollar credit balances, not session counts.
    We store them but flag them differently in the summary.
    """
    if pd.isna(val):
        return None
    s = str(val).strip().lower()
    if s in ["-", "nan", "", "none"]:
        return None
    if "partial" in s or "deduct" in s:
        return None
    # Try to extract a number
    match = re.match(r"^[\d]+\.?\d*", s)
    if match:
        try:
            num = float(match.group())
            return num
        except ValueError:
            return None
    return None


def is_credit_balance(val):
    """Values > 50 are likely dollar credit balances, not session counts."""
    if pd.isna(val):
        return False
    return val > 50


def clean_data(df):
    """Apply all cleaning functions."""
    df["Mobile"] = df["Mobile"].apply(clean_mobile)
    df["Customer Name"] = df["Customer Name"].apply(clean_name)
    df["Service"] = df["Service"].apply(clean_service)
    df["Payment Method"] = df["Payment Method"].apply(clean_payment)
    df["Price"] = df["Price"].apply(clean_price)
    df["Visit Date"] = df["Visit Date"].apply(parse_visit_date)
    df["Sessions Remaining"] = df["Sessions Remaining"].apply(parse_sessions_remaining)
    df["Sessions Remaining (New)"] = df["Sessions Remaining (New)"].apply(parse_sessions_remaining)

    # Clean and deduplicate staff names
    STAFF_MAP = {
        "Qianhui": "Qian Hui", "Qianghui": "Qian Hui", "Qian Hui": "Qian Hui",
        "Zi Hui": "Zi Hui", "Zihui": "Zi Hui",
        "Yan Ping": "Yan Ping", "Yanping": "Yan Ping", "Yp": "Yan Ping",
        "Alice": "Alice",
        "Janice": "Janice",
        "Jacqueline": "Jacqueline",
        "Kailing": "Kai Ling", "Kai Ling": "Kai Ling",
        "Donna": "Donna",
        "Wendy": "Wendy",
    }
    def clean_staff(x):
        if pd.isna(x):
            return None
        s = str(x).strip().title()
        return STAFF_MAP.get(s, s)

    df["Staff"] = df["Staff"].apply(clean_staff)

    # Remove rows with no mobile number (can't identify customer)
    before = len(df)
    df = df.dropna(subset=["Mobile"]).reset_index(drop=True)
    print(f"  Dropped {before - len(df)} rows with no mobile, {len(df)} remaining")

    return df


# ─── Step 3: Customer Summary ────────────────────────────────────────────────

def build_customer_summary(df):
    """Create one row per unique customer."""
    # Work only with rows that have a visit date for date-based calculations
    df_dated = df.dropna(subset=["Visit Date"])

    customers = {}
    for mobile, group in df.groupby("Mobile"):
        dated = group.dropna(subset=["Visit Date"])

        # Most recent name
        if len(dated) > 0:
            latest_row = dated.sort_values("Visit Date").iloc[-1]
            name = latest_row["Customer Name"]
        else:
            name = group["Customer Name"].dropna().iloc[0] if len(group["Customer Name"].dropna()) > 0 else "Unknown"

        # Visit stats
        visit_dates = dated["Visit Date"].sort_values()
        total_visits = len(group)
        first_visit = visit_dates.iloc[0] if len(visit_dates) > 0 else None
        last_visit = visit_dates.iloc[-1] if len(visit_dates) > 0 else None
        days_since = (pd.Timestamp(TODAY) - last_visit).days if last_visit else None

        # Spend
        total_spend = group["Price"].sum()
        if pd.isna(total_spend):
            total_spend = 0

        # Sessions remaining — latest non-null value
        # Distinguish session counts (<=50) from credit balances (>50)
        sessions_cols = dated.sort_values("Visit Date")[["Sessions Remaining", "Sessions Remaining (New)"]].dropna(how="all")
        sessions_remaining = None
        credit_balance = None
        if len(sessions_cols) > 0:
            last_sess = sessions_cols.iloc[-1]
            # Prefer "New" if available (they just bought), else "Current"
            raw_val = None
            if pd.notna(last_sess.get("Sessions Remaining (New)")):
                raw_val = last_sess["Sessions Remaining (New)"]
            elif pd.notna(last_sess.get("Sessions Remaining")):
                raw_val = last_sess["Sessions Remaining"]

            if raw_val is not None:
                if is_credit_balance(raw_val):
                    credit_balance = raw_val
                    sessions_remaining = None
                else:
                    sessions_remaining = raw_val

        has_sessions = sessions_remaining is not None and sessions_remaining > 0
        has_credit = credit_balance is not None and credit_balance > 0
        active_package = "Yes" if has_sessions or has_credit else "No"

        # Preferred service (excluding package purchases and nulls)
        services = group["Service"].dropna()
        services = services[~services.isin(["Package Purchase"])]
        preferred_service = services.mode().iloc[0] if len(services) > 0 else None

        # Preferred staff
        staff = group["Staff"].dropna()
        preferred_staff = staff.mode().iloc[0] if len(staff) > 0 else None

        # Last remark
        remarks = dated.sort_values("Visit Date")["Remark"].dropna()
        last_remark = remarks.iloc[-1] if len(remarks) > 0 else None

        customers[mobile] = {
            "Customer Name": name,
            "Mobile": mobile,
            "Total Visits": total_visits,
            "First Visit Date": first_visit,
            "Last Visit Date": last_visit,
            "Credit Balance ($)": credit_balance,
            "Days Since Last Visit": days_since,
            "Total Spend": round(total_spend, 2) if total_spend else 0,
            "Sessions Remaining": sessions_remaining,
            "Active Package": active_package,
            "Preferred Service": preferred_service,
            "Preferred Staff": preferred_staff,
            "Last Remark": last_remark,
        }

    summary = pd.DataFrame(customers.values())
    print(f"  Customer Summary: {len(summary)} unique customers")
    return summary


# ─── Step 4: Health Status Scoring ───────────────────────────────────────────

def score_health(row):
    """
    Rule 1: Days Since Last Visit
    Rule 2: Package Sessions Remaining modifier
    """
    days = row["Days Since Last Visit"]
    sessions = row["Sessions Remaining"]
    credit = row.get("Credit Balance ($)")

    if pd.isna(days):
        return "Unknown"

    # Has remaining value (sessions or credit)?
    has_remaining = (pd.notna(sessions) and sessions > 0) or (pd.notna(credit) and credit > 0)
    has_plenty = (pd.notna(sessions) and sessions >= 3) or (pd.notna(credit) and credit >= 100)

    # Rule 1: Base tier from recency
    if days <= 45:
        tier = 2  # Active
    elif days <= 90:
        tier = 1  # Watch
    elif days <= 180:
        tier = 0  # At Risk
    else:
        tier = -1  # Churned

    # Rule 2: Modifier from package/credit status
    if has_plenty:
        tier += 1  # Safer — lots of sessions or credit left
    elif not has_remaining and days > 30:
        tier -= 1  # Riskier — nothing left and not visiting

    # Map tier to label
    if tier >= 2:
        return "Loyal"
    elif tier == 1:
        if not has_remaining:
            return "Renewal Due"
        return "Active"
    elif tier == 0:
        if not has_remaining:
            return "Renewal Due"
        return "Active"
    elif tier == -1:
        return "At Risk"
    else:
        return "Churned"


def apply_health_scoring(summary):
    """Add Health Status column to customer summary."""
    summary["Health Status"] = summary.apply(score_health, axis=1)

    # Print distribution
    print("\n  Health Status Distribution:")
    for status, count in summary["Health Status"].value_counts().items():
        print(f"    {status}: {count}")

    return summary


# ─── Step 5: Generate Excel ──────────────────────────────────────────────────

STATUS_COLORS = {
    "Loyal": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),      # Green
    "Active": PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid"),      # Blue
    "Renewal Due": PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid"),  # Yellow
    "At Risk": PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid"),      # Orange
    "Churned": PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid"),      # Red
    "Unknown": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),      # Gray
}

STATUS_ORDER = ["Churned", "At Risk", "Renewal Due", "Active", "Loyal", "Unknown"]


def generate_excel(summary, transactions, output_path):
    """Write both sheets to a formatted Excel file."""
    # Sort summary by Health Status priority (worst first)
    summary["_sort"] = summary["Health Status"].map(
        {s: i for i, s in enumerate(STATUS_ORDER)}
    )
    summary = summary.sort_values(["_sort", "Days Since Last Visit"], ascending=[True, False])
    summary = summary.drop(columns=["_sort"])

    # Sort transactions by Visit Date descending
    transactions = transactions.sort_values("Visit Date", ascending=False, na_position="last")

    # Write to Excel
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Customer Summary", index=False)
        transactions.to_excel(writer, sheet_name="Transaction Log", index=False)

    # Format with openpyxl
    wb = load_workbook(output_path)

    # ── Format Customer Summary ──
    ws = wb["Customer Summary"]
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # Find Health Status column index
    health_col = None
    for col_idx, cell in enumerate(ws[1], 1):
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = thin_border
        if cell.value == "Health Status":
            health_col = col_idx

    # Color-code rows by Health Status
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(wrap_text=True)
        if health_col:
            status = row[health_col - 1].value
            if status in STATUS_COLORS:
                for cell in row:
                    cell.fill = STATUS_COLORS[status]

    # Auto-width columns
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, 35)

    # Freeze top row
    ws.freeze_panes = "A2"

    # ── Format Transaction Log ──
    ws2 = wb["Transaction Log"]
    for col_idx, cell in enumerate(ws2[1], 1):
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = thin_border

    for col in ws2.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col[:50]:  # Sample first 50 rows for width
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws2.column_dimensions[col_letter].width = min(max_len + 2, 35)

    ws2.freeze_panes = "A2"

    # Add auto-filter
    ws.auto_filter.ref = ws.dimensions
    ws2.auto_filter.ref = ws2.dimensions

    wb.save(output_path)
    print(f"\n  Output saved to: {output_path}")


# ─── Main ────────────────────────────────────────────────────────────────────

def main():
    print("=" * 60)
    print("Plaza Sing CRM Builder — Phase 1")
    print("=" * 60)

    print("\n[1/5] Loading all sheets...")
    df = load_all_sheets()

    print("\n[2/5] Removing junk rows...")
    df = remove_junk_rows(df)

    print("\n[3/5] Cleaning data...")
    df = clean_data(df)

    print("\n[4/5] Building customer summary...")
    summary = build_customer_summary(df)
    summary = apply_health_scoring(summary)

    print("\n[5/5] Generating Excel file...")
    output_path = "/home/user/kirame/Plaza_Sing_CRM.xlsx"
    generate_excel(summary, df, output_path)

    print("\n" + "=" * 60)
    print("DONE!")
    print(f"  Unique customers: {len(summary)}")
    print(f"  Total transactions: {len(df)}")
    print(f"  Output: {output_path}")
    print("=" * 60)


if __name__ == "__main__":
    main()
