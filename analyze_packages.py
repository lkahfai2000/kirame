import pandas as pd
import re
from collections import Counter, defaultdict

###############################################################################
# CONFIG
###############################################################################
FILES = [
    '/home/user/kirame/Plaza Sing Dec 2023-2024.xlsx',
    '/home/user/kirame/Plaza Sing 2025.xlsx',
]
SKIP_SHEETS = {'do not delete', 'eyemask', 'sheet2'}

###############################################################################
# LOAD DATA
###############################################################################
all_dfs = []
for fpath in FILES:
    xl = pd.ExcelFile(fpath)
    fname = fpath.split('/')[-1]
    for sheet in xl.sheet_names:
        if sheet.strip().lower() in SKIP_SHEETS:
            continue
        df = pd.read_excel(fpath, sheet_name=sheet)
        df['_source_file'] = fname
        df['_source_sheet'] = sheet
        all_dfs.append(df)

combined = pd.concat(all_dfs, ignore_index=True)
print(f"Total rows loaded: {len(combined)}")
print(f"Sheets loaded: {len(all_dfs)}")
print()

###############################################################################
# Identify key columns (normalise names)
###############################################################################
# The key columns across sheets:
#   "After today (Current)"  -> sessions remaining (current package)
#   "Current Package"        -> current package name
#   "After today (New)"      -> sessions remaining (new package)
#   "New Package"            -> new package name
#   "Payment " (note space)  -> payment method
#   "Service"                -> service performed
#   "Price"                  -> price paid

sess_curr_col = 'After today (Current)'
pkg_curr_col  = 'Current Package'
sess_new_col  = 'After today (New)'
pkg_new_col   = 'New Package'
payment_col   = 'Payment '
service_col   = 'Service'
price_col     = 'Price'

###############################################################################
# HELPER: coerce sessions-remaining to numeric where possible
###############################################################################
def to_numeric_safe(series):
    return pd.to_numeric(series, errors='coerce')

###############################################################################
# 1. PACKAGE ANALYSIS
###############################################################################
print("=" * 80)
print("PACKAGE ANALYSIS")
print("=" * 80)

# --- 1a. Unique values in "Sessions Remaining" columns ---
print("\n--- 1a. Unique values in 'After today (Current)' column ---")
curr_vals = combined[sess_curr_col].dropna().astype(str).str.strip()
curr_vals = curr_vals[curr_vals != '']
print(f"Total non-empty entries: {len(curr_vals)}")
# Separate numeric vs text
curr_numeric = to_numeric_safe(curr_vals)
numeric_vals = curr_numeric.dropna().sort_values().unique()
text_vals = curr_vals[curr_numeric.isna()].unique()
print(f"Numeric values (sorted): {sorted(set(numeric_vals))}")
print(f"Text values: {sorted(set(text_vals))}")

print(f"\n--- 1a-2. Unique values in 'After today (New)' column ---")
new_vals = combined[sess_new_col].dropna().astype(str).str.strip()
new_vals = new_vals[(new_vals != '') & (new_vals != '-') & (new_vals != 'nan')]
print(f"Total non-empty entries: {len(new_vals)}")
new_numeric = to_numeric_safe(new_vals)
numeric_new = new_numeric.dropna().sort_values().unique()
text_new = new_vals[new_numeric.isna()].unique()
print(f"Numeric values (sorted): {sorted(set(numeric_new))}")
print(f"Text values: {sorted(set(text_new))}")

# --- 1b. Unique package names ---
print("\n--- 1b. Unique values in 'Current Package' column ---")
pkg_curr = combined[pkg_curr_col].dropna().astype(str).str.strip()
pkg_curr = pkg_curr[(pkg_curr != '') & (pkg_curr != '-') & (pkg_curr != 'nan')]
print(f"Total non-empty entries: {len(pkg_curr)}")
pkg_counter = Counter(pkg_curr.str.lower())
print(f"Distinct package names (case-insensitive): {len(pkg_counter)}")

print("\n--- 1b-2. Unique values in 'New Package' column ---")
pkg_new = combined[pkg_new_col].dropna().astype(str).str.strip()
pkg_new = pkg_new[(pkg_new != '') & (pkg_new != '-') & (pkg_new != 'nan')]
print(f"Total non-empty entries: {len(pkg_new)}")
pkg_new_counter = Counter(pkg_new.str.lower())
print(f"Distinct new-package names (case-insensitive): {len(pkg_new_counter)}")

# --- 1c. Package distribution (all packages) ---
print("\n--- 1c. Package name distribution (Current + New, top 40) ---")
all_pkgs = pd.concat([pkg_curr, pkg_new], ignore_index=True)
all_pkg_counter = Counter(all_pkgs.str.lower())
for pkg_name, cnt in all_pkg_counter.most_common(40):
    print(f"  {cnt:4d}x  {pkg_name}")

# --- 1d. Categorise packages by type and extract session counts ---
print("\n--- 1d. Package type extraction ---")
# Patterns like "10 foc 3", "6 foc 1", "10+2", "5+1", "20 sessions", "6 sessions"
# Also "credit converted to session"
pkg_size_pattern = re.compile(
    r'(\d+)\s*(?:sessions?\s+\w+\s+)?(?:foc|free|\+)\s*(\d+)',
    re.IGNORECASE
)
pkg_sessions_pattern = re.compile(r'(\d+)\s*sessions?', re.IGNORECASE)

package_sizes = []  # (base, bonus, total, original_text)
for pkg_text in all_pkgs.unique():
    text_lower = pkg_text.lower()
    m = pkg_size_pattern.search(text_lower)
    if m:
        base = int(m.group(1))
        bonus = int(m.group(2))
        package_sizes.append((base, bonus, base + bonus, pkg_text))
    else:
        m2 = pkg_sessions_pattern.search(text_lower)
        if m2:
            total = int(m2.group(1))
            package_sizes.append((total, 0, total, pkg_text))

# Deduplicate by (base, bonus)
seen = {}
for base, bonus, total, text in package_sizes:
    key = (base, bonus)
    if key not in seen:
        seen[key] = text
    
print(f"{'Base':>5}  {'Bonus':>5}  {'Total':>5}  Sample Text")
print(f"{'-'*5}  {'-'*5}  {'-'*5}  {'-'*40}")
for (base, bonus), text in sorted(seen.items(), key=lambda x: x[0]):
    total = base + bonus
    print(f"{base:5d}  {bonus:5d}  {total:5d}  {text[:70]}")

# --- 1e. Starting session counts (highest remaining per customer) ---
print("\n--- 1e. Starting session counts (highest 'After today' per customer) ---")
# Combine current and new session counts
all_sess = pd.concat([
    to_numeric_safe(combined[sess_curr_col].dropna().astype(str).str.strip()),
    to_numeric_safe(combined[sess_new_col].dropna().astype(str).str.strip()),
], ignore_index=True).dropna()

sess_dist = Counter(int(x) for x in all_sess if x > 0)
print(f"Distribution of positive session-remaining values:")
for val, cnt in sorted(sess_dist.items()):
    bar = '#' * min(cnt // 2, 60)
    print(f"  {val:4d} sessions remaining: {cnt:5d} occurrences  {bar}")

# Per-customer max (proxy for original package size)
# Use Name column (might be 'Name' or 'Date' in JUL sheet)
name_col = 'Name' if 'Name' in combined.columns else 'Date'
customer_max_sess = combined.groupby(name_col).apply(
    lambda g: max(
        to_numeric_safe(g[sess_curr_col].dropna().astype(str).str.strip()).dropna().max() or 0,
        to_numeric_safe(g[sess_new_col].dropna().astype(str).str.strip()).dropna().max() or 0,
    )
).dropna()
customer_max_sess = customer_max_sess[customer_max_sess > 0]
print(f"\nHighest session count seen per customer (proxy for original package):")
max_sess_dist = Counter(int(x) for x in customer_max_sess)
for val, cnt in sorted(max_sess_dist.items()):
    bar = '#' * min(cnt, 50)
    print(f"  {val:4d} max sessions: {cnt:4d} customers  {bar}")

###############################################################################
# 2. CREDIT ANALYSIS
###############################################################################
print("\n" + "=" * 80)
print("CREDIT ANALYSIS")
print("=" * 80)

payments = combined[payment_col].dropna().astype(str).str.strip()
payments = payments[(payments != '') & (payments != 'nan')]
print(f"\nTotal payment entries: {len(payments)}")

# --- 2a. All payment values containing 'credit' ---
print("\n--- 2a. Unique payment values containing 'credit' ---")
credit_mask = payments.str.lower().str.contains('credit', na=False)
credit_payments = payments[credit_mask]
credit_unique = Counter(credit_payments.str.lower())
print(f"Total credit payment entries: {len(credit_payments)}")
print(f"Distinct credit payment values: {len(credit_unique)}")
for val, cnt in credit_unique.most_common(40):
    print(f"  {cnt:4d}x  {val}")

# --- 2b. Extract dollar amounts from credit entries ---
print("\n--- 2b. Credit dollar amounts ---")
credit_amount_pattern = re.compile(r'credit\s*[-–—]?\s*\$?\s*(\d+\.?\d*)', re.IGNORECASE)
credit_amounts = []
for entry in credit_payments:
    m = credit_amount_pattern.search(entry)
    if m:
        credit_amounts.append(float(m.group(1)))

if credit_amounts:
    amt_counter = Counter(credit_amounts)
    print(f"Total credit entries with extractable amounts: {len(credit_amounts)}")
    print(f"Distinct amounts: {sorted(set(credit_amounts))}")
    print(f"\nAmount distribution:")
    for amt, cnt in sorted(amt_counter.items()):
        bar = '#' * min(cnt, 50)
        print(f"  ${amt:>8.2f}: {cnt:4d}x  {bar}")
    print(f"\n  Min credit amount: ${min(credit_amounts):.2f}")
    print(f"  Max credit amount: ${max(credit_amounts):.2f}")
    print(f"  Mean credit amount: ${sum(credit_amounts)/len(credit_amounts):.2f}")
    print(f"  Median credit amount: ${sorted(credit_amounts)[len(credit_amounts)//2]:.2f}")
else:
    print("No dollar amounts extracted from credit entries.")

# --- 2c. Payment method breakdown ---
print("\n--- 2c. Payment method breakdown ---")
# Categorise payments
def categorise_payment(val):
    v = str(val).lower().strip()
    if 'credit' in v:
        return 'Credit'
    elif 'package' in v:
        return 'Package'
    elif v in ('cc', 'card'):
        return 'Credit Card (one-time)'
    elif 'cash' in v:
        return 'Cash'
    elif 'paynow' in v or 'pay now' in v:
        return 'PayNow'
    elif 'atome' in v:
        return 'Atome (BNPL)'
    elif 'grab' in v:
        return 'GrabPay'
    elif 'nets' in v:
        return 'NETS'
    elif 'foc' in v or 'free' in v or 'complimentary' in v:
        return 'FOC/Free'
    elif 'target' in v:
        return 'Target (header row)'
    elif 'no cc' in v or 'less than' in v:
        return 'Policy note (header row)'
    elif v in ('-', '', 'nan', 'nil'):
        return 'Empty/Nil'
    else:
        return f'Other ({v[:30]})'

payment_cats = payments.apply(categorise_payment)
cat_counter = Counter(payment_cats)
print(f"{'Category':<30}  {'Count':>6}  {'%':>6}")
print(f"{'-'*30}  {'-'*6}  {'-'*6}")
total_real = sum(v for k, v in cat_counter.items() if 'header' not in k.lower() and 'empty' not in k.lower())
for cat, cnt in cat_counter.most_common():
    pct = cnt / len(payments) * 100
    print(f"  {cat:<28}  {cnt:6d}  {pct:5.1f}%")
print(f"\n  Total real payment entries (excl headers/empty): {total_real}")

# Show "Other" details
others = payment_cats[payment_cats.str.startswith('Other')]
if len(others) > 0:
    print(f"\n  'Other' payment values breakdown:")
    for val, cnt in Counter(others).most_common(20):
        print(f"    {cnt:4d}x  {val}")

###############################################################################
# 3. PACKAGE SIZE SUMMARY
###############################################################################
print("\n" + "=" * 80)
print("PACKAGE SIZE SUMMARY")
print("=" * 80)

# Re-parse all package names more carefully to get sizes
all_pkg_texts = pd.concat([pkg_curr, pkg_new], ignore_index=True)

# Build a mapping of normalized package -> (base, bonus, total)
pkg_norm = defaultdict(int)
pkg_size_map = {}

# More thorough regex patterns
patterns = [
    # "10 foc 3" or "10 sessions kira foc 3"
    re.compile(r'(\d+)\s*(?:sessions?\s+\w+\s+)?foc\s+(\d+)', re.I),
    # "10+2" or "10 + 2"  
    re.compile(r'(\d+)\s*\+\s*(\d+)', re.I),
    # "N sessions" (standalone)
    re.compile(r'^(\d+)\s*sessions?', re.I),
]

def extract_package_size(text):
    """Return (base, bonus, total) or None."""
    text = str(text).strip()
    for i, pat in enumerate(patterns):
        m = pat.search(text)
        if m:
            if i < 2:  # foc or + pattern
                base, bonus = int(m.group(1)), int(m.group(2))
                return (base, bonus, base + bonus)
            else:  # sessions only
                total = int(m.group(1))
                return (total, 0, total)
    return None

size_results = []
for text in all_pkg_texts:
    result = extract_package_size(text)
    if result:
        size_results.append(result)

size_counter = Counter(size_results)

print(f"\n--- 3a. All distinct package sizes ---")
print(f"{'Base':>5}  {'Bonus':>5}  {'Total Sessions':>14}  {'Display':>12}  {'Count':>6}")
print(f"{'-'*5}  {'-'*5}  {'-'*14}  {'-'*12}  {'-'*6}")
for (base, bonus, total), cnt in sorted(size_counter.items(), key=lambda x: x[0][2]):
    display = f"{base}+{bonus}" if bonus > 0 else f"{base}"
    print(f"{base:5d}  {bonus:5d}  {total:14d}  {display:>12}  {cnt:6d}")

totals = [t for (b, bo, t), c in size_counter.items() for _ in range(c)]
print(f"\n--- 3b. Summary statistics ---")
if totals:
    print(f"  Smallest package offered: {min(totals)} sessions")
    print(f"  Largest package offered:  {max(totals)} sessions")
    # Most common
    total_counter = Counter(totals)
    most_common_total = total_counter.most_common(1)[0]
    print(f"  Most common total size:   {most_common_total[0]} sessions ({most_common_total[1]} occurrences)")
    print(f"  Average package size:     {sum(totals)/len(totals):.1f} sessions")
    print(f"  Median package size:      {sorted(totals)[len(totals)//2]} sessions")
    
    print(f"\n  Package total session distribution:")
    for val, cnt in sorted(total_counter.items()):
        bar = '#' * min(cnt, 60)
        print(f"    {val:3d} total sessions: {cnt:4d} packages  {bar}")

###############################################################################
# 4. RENEWAL THRESHOLD RECOMMENDATION DATA
###############################################################################
print("\n" + "=" * 80)
print("RENEWAL ALERT THRESHOLD ANALYSIS")
print("=" * 80)

# Key question: At what session count should we alert for renewal?
# Look at the distribution of remaining sessions
print("\n--- 4a. Sessions remaining when customers renew (buy new package) ---")
# Rows where there's a new package = renewal event
renewal_mask = combined[pkg_new_col].notna() & (combined[pkg_new_col].astype(str).str.strip() != '') & (combined[pkg_new_col].astype(str).str.strip() != '-') & (combined[pkg_new_col].astype(str).str.strip() != 'nan')
renewal_rows = combined[renewal_mask].copy()
# Get their current sessions at time of renewal
renewal_curr_sess = to_numeric_safe(renewal_rows[sess_curr_col].astype(str).str.strip()).dropna()
print(f"Total renewal events found: {len(renewal_rows)}")
print(f"Renewal events with numeric current-sessions: {len(renewal_curr_sess)}")

if len(renewal_curr_sess) > 0:
    renew_dist = Counter(int(x) for x in renewal_curr_sess)
    print(f"\nSessions remaining at time of renewal:")
    for val, cnt in sorted(renew_dist.items()):
        bar = '#' * min(cnt, 50)
        print(f"  {val:4d} sessions left: {cnt:4d} renewals  {bar}")
    
    positive_renewals = [x for x in renewal_curr_sess if x > 0]
    if positive_renewals:
        print(f"\n  (Considering only positive values)")
        print(f"  Min sessions at renewal:    {min(positive_renewals):.0f}")
        print(f"  Max sessions at renewal:    {max(positive_renewals):.0f}")
        print(f"  Mean sessions at renewal:   {sum(positive_renewals)/len(positive_renewals):.1f}")
        print(f"  Median sessions at renewal: {sorted(positive_renewals)[len(positive_renewals)//2]:.0f}")
        
        # Percentiles
        import numpy as np
        arr = np.array(positive_renewals)
        for p in [25, 50, 75, 90]:
            print(f"  {p}th percentile:             {np.percentile(arr, p):.0f}")

# --- 4b. Sessions remaining on last visit (didn't renew yet) ---
print("\n--- 4b. Customers with low session counts (potential renewal targets) ---")
# Get the last entry per customer
name_col_actual = 'Name' if 'Name' in combined.columns else combined.columns[0]
last_entries = combined.dropna(subset=[name_col_actual]).copy()
# Filter out header/date rows
last_entries = last_entries[~last_entries[name_col_actual].astype(str).str.contains(r'^\d{4}-', na=False)]
last_entries = last_entries[last_entries[name_col_actual].astype(str).str.strip() != '']

# For each customer, get their most recent session count
latest = last_entries.groupby(name_col_actual).last()
latest_sess = to_numeric_safe(latest[sess_curr_col].astype(str).str.strip()).dropna()
latest_sess = latest_sess[latest_sess >= 0]

if len(latest_sess) > 0:
    low_sess = Counter(int(x) for x in latest_sess if x <= 5)
    print(f"Customers with 0-5 sessions remaining (most recent record):")
    for val, cnt in sorted(low_sess.items()):
        bar = '#' * min(cnt, 50)
        print(f"  {val:4d} sessions left: {cnt:4d} customers  {bar}")
    
    print(f"\n  Total customers with <= 3 sessions: {sum(v for k, v in low_sess.items() if k <= 3)}")
    print(f"  Total customers with <= 2 sessions: {sum(v for k, v in low_sess.items() if k <= 2)}")
    print(f"  Total customers with <= 1 session:  {sum(v for k, v in low_sess.items() if k <= 1)}")
    print(f"  Total customers with 0 sessions:    {low_sess.get(0, 0)}")

print("\n" + "=" * 80)
print("DONE")
print("=" * 80)
