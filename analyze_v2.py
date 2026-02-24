import pandas as pd
import re
import numpy as np
from collections import Counter, defaultdict

FILES = [
    '/home/user/kirame/Plaza Sing Dec 2023-2024.xlsx',
    '/home/user/kirame/Plaza Sing 2025.xlsx',
]
SKIP_SHEETS = {'do not delete', 'eyemask', 'sheet2'}

# Load all sheets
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
print(f"Total rows loaded: {len(combined)} from {len(all_dfs)} sheets")

# Column references
SESS_CURR = 'After today (Current)'
PKG_CURR = 'Current Package'
SESS_NEW = 'After today (New)'
PKG_NEW = 'New Package'
PAYMENT = 'Payment '
NAME = 'Name'

def clean_str(series):
    s = series.dropna().astype(str).str.strip()
    return s[(s != '') & (s != '-') & (s != 'nan')]

def to_num(series):
    return pd.to_numeric(series, errors='coerce')

print("\n" + "="*70)
print("1. PACKAGE ANALYSIS")
print("="*70)

# 1a. Sessions Remaining values
print("\n--- Sessions Remaining (numeric values in 'After today (Current)') ---")
sess_vals = to_num(clean_str(combined[SESS_CURR])).dropna()
sess_ints = sorted(set(int(x) for x in sess_vals if x == int(x)))
print(f"Integer session values seen: {sess_ints}")
print(f"Total entries: {len(sess_vals)}")

# Distribution of sessions remaining
print("\nDistribution (integer values only, top occurrences):")
sess_int_counter = Counter(int(x) for x in sess_vals if x >= 0 and x == int(x))
for val, cnt in sorted(sess_int_counter.items()):
    bar = '#' * min(cnt // 5, 50)
    print(f"  {val:3d} sessions: {cnt:5d}  {bar}")

# 1b. Package names - extract structured info
print("\n--- Package Names (all unique, categorized) ---")
all_pkg = pd.concat([clean_str(combined[PKG_CURR]), clean_str(combined[PKG_NEW])], ignore_index=True)
print(f"Total package entries: {len(all_pkg)}")

# Extract (base, bonus) from package text
def parse_pkg(text):
    t = str(text).lower().strip()
    # "N foc M" or "N sessions X foc M"  
    m = re.search(r'(\d+)\s*(?:sessions?\s+\w+\s+)?foc\s+(\d+)', t)
    if m: return (int(m.group(1)), int(m.group(2)))
    m = re.search(r'(\d+)\s*\+\s*(\d+)', t)
    if m: return (int(m.group(1)), int(m.group(2)))
    m = re.search(r'^(\d+)\s*sessions?', t)
    if m: return (int(m.group(1)), 0)
    return None

pkg_sizes = []
for text in all_pkg:
    r = parse_pkg(text)
    if r: pkg_sizes.append(r)

size_counter = Counter(pkg_sizes)
print(f"\nPackage size distribution (base + bonus = total):")
print(f"{'Package':>10}  {'Total':>5}  {'Count':>6}")
print(f"{'-'*10}  {'-'*5}  {'-'*6}")
for (base, bonus), cnt in sorted(size_counter.items(), key=lambda x: (-x[1])):
    disp = f"{base}+{bonus}" if bonus else str(base)
    print(f"{disp:>10}  {base+bonus:5d}  {cnt:6d}")

# Package totals summary
totals_list = [base+bonus for (base, bonus), cnt in size_counter.items() for _ in range(cnt)]
if totals_list:
    total_counter = Counter(totals_list)
    print(f"\nBy total session count:")
    for t, c in sorted(total_counter.items(), key=lambda x: -x[1]):
        bar = '#' * min(c // 2, 50)
        print(f"  {t:3d} sessions: {c:5d} packages  {bar}")
    print(f"\n  Smallest package: {min(totals_list)} sessions")
    print(f"  Largest package:  {max(totals_list)} sessions")
    print(f"  Most common:      {total_counter.most_common(1)[0][0]} sessions ({total_counter.most_common(1)[0][1]} times)")
    print(f"  Average:          {np.mean(totals_list):.1f} sessions")
    print(f"  Median:           {np.median(totals_list):.1f} sessions")

# 1c. Popular package names (show top 25 with truncation)
print("\n--- Top 25 most common package descriptions ---")
pkg_counter = Counter(all_pkg.str.lower().str[:60])
for i, (name, cnt) in enumerate(pkg_counter.most_common(25)):
    print(f"  {cnt:4d}x  {name}")

# 1d. Starting session counts per customer
print("\n--- Starting session counts (max 'After today' per customer) ---")
# Filter out date/header rows
real = combined[~combined[NAME].astype(str).str.match(r'^\d{4}-', na=True)].copy()
real = real[real[NAME].notna() & (real[NAME].astype(str).str.strip() != '')]
cust_max = real.groupby(NAME).apply(
    lambda g: max(
        to_num(clean_str(g[SESS_CURR])).max() if len(to_num(clean_str(g[SESS_CURR])).dropna()) > 0 else 0,
        to_num(clean_str(g[SESS_NEW])).max() if len(to_num(clean_str(g[SESS_NEW])).dropna()) > 0 else 0,
    )
).dropna()
cust_max = cust_max[cust_max > 0]
max_dist = Counter(int(x) for x in cust_max)
print(f"Customers with identifiable max sessions: {len(cust_max)}")
for val, cnt in sorted(max_dist.items()):
    bar = '#' * min(cnt, 40)
    print(f"  {val:3d} max sessions: {cnt:4d} customers  {bar}")

print("\n" + "="*70)
print("2. CREDIT ANALYSIS")
print("="*70)

payments = clean_str(combined[PAYMENT])
print(f"\nTotal payment entries: {len(payments)}")

# 2a. Credit entries
credit_mask = payments.str.lower().str.contains('credit', na=False)
credit_payments = payments[credit_mask]
print(f"\n--- Credit payment entries: {len(credit_payments)} ---")
credit_unique = Counter(credit_payments.str.lower())
print(f"Top 20 credit payment values:")
for val, cnt in credit_unique.most_common(20):
    print(f"  {cnt:4d}x  {val}")

# 2b. Credit dollar amounts
print(f"\n--- Credit dollar amounts ---")
amounts = []
for entry in credit_payments:
    m = re.search(r'credit\s*[-–—]?\s*\$?\s*(\d+\.?\d*)', entry, re.I)
    if m: amounts.append(float(m.group(1)))

if amounts:
    amt_counter = Counter(amounts)
    print(f"Entries with extractable amounts: {len(amounts)}")
    for amt, cnt in sorted(amt_counter.items()):
        bar = '#' * min(cnt, 40)
        print(f"  ${amt:>8.2f}: {cnt:4d}x  {bar}")
    print(f"\n  Min: ${min(amounts):.2f}  Max: ${max(amounts):.2f}  Mean: ${np.mean(amounts):.2f}  Median: ${np.median(amounts):.2f}")

# 2c. Payment method breakdown
print(f"\n--- Payment method breakdown ---")
def cat_pay(v):
    v = str(v).lower().strip()
    if 'credit' in v: return 'Credit'
    if 'package' in v: return 'Package'
    if v == 'cc' or v == 'card': return 'Credit Card'
    if 'cash' in v: return 'Cash'
    if 'paynow' in v or 'pay now' in v: return 'PayNow'
    if 'atome' in v: return 'Atome'
    if 'grab' in v: return 'GrabPay'
    if 'nets' in v: return 'NETS'
    if 'foc' in v or 'free' in v or 'complimentary' in v: return 'FOC/Free'
    if 'target' in v or 'no cc' in v: return '[Header/Note]'
    return 'Other'

cats = payments.apply(cat_pay)
for cat, cnt in Counter(cats).most_common():
    pct = cnt/len(payments)*100
    print(f"  {cat:<20} {cnt:6d}  ({pct:5.1f}%)")

print("\n" + "="*70)
print("3. PACKAGE SIZE SUMMARY")
print("="*70)

# Already computed above, but let's make it clearer
print(f"\n  Distinct package formulas: {len(size_counter)}")
print(f"  Smallest package: {min(totals_list)} sessions")
print(f"  Largest package:  {max(totals_list)} sessions")
mc = Counter(totals_list).most_common(1)[0]
print(f"  Most common:      {mc[0]} sessions ({mc[1]} times)")
print(f"  Average size:     {np.mean(totals_list):.1f} sessions")
print(f"  Median size:      {np.median(totals_list):.1f} sessions")

# Percentiles
for p in [10, 25, 50, 75, 90]:
    print(f"  {p}th percentile:   {np.percentile(totals_list, p):.0f} sessions")

print("\n" + "="*70)
print("4. RENEWAL ALERT THRESHOLD ANALYSIS")
print("="*70)

# 4a. At what session count do customers renew?
print("\n--- Sessions remaining when customers purchase a NEW package ---")
renewal_mask = combined[PKG_NEW].notna()
renewal_mask = renewal_mask & (combined[PKG_NEW].astype(str).str.strip() != '')
renewal_mask = renewal_mask & (combined[PKG_NEW].astype(str).str.strip() != '-')
renewal_mask = renewal_mask & (combined[PKG_NEW].astype(str).str.strip() != 'nan')

renewals = combined[renewal_mask].copy()
renew_sess = to_num(renewals[SESS_CURR].astype(str).str.strip()).dropna()
print(f"Total renewal events: {len(renewals)}")
print(f"With numeric session count: {len(renew_sess)}")

if len(renew_sess) > 0:
    # Only positive (pre-renewal remaining sessions)
    pos_renew = renew_sess[renew_sess > 0]
    renew_dist = Counter(int(x) for x in pos_renew)
    print(f"\nSessions remaining at renewal (positive only, n={len(pos_renew)}):")
    for val, cnt in sorted(renew_dist.items()):
        bar = '#' * min(cnt, 40)
        print(f"  {val:3d} sessions left: {cnt:4d} renewals  {bar}")
    
    print(f"\n  Min: {pos_renew.min():.0f}  Max: {pos_renew.max():.0f}")
    print(f"  Mean: {pos_renew.mean():.1f}  Median: {pos_renew.median():.0f}")
    for p in [25, 50, 75, 90]:
        print(f"  {p}th percentile: {np.percentile(pos_renew, p):.0f}")
    
    # How many renewed with <=3 sessions
    for threshold in [1, 2, 3, 4, 5]:
        n = len(pos_renew[pos_renew <= threshold])
        pct = n / len(pos_renew) * 100
        print(f"  Renewed with <= {threshold} sessions: {n} ({pct:.1f}%)")

# 4b. Credit balance patterns (non-session, dollar amounts)
print("\n--- Credit balance values in 'After today (Current)' ---")
# Some entries have large numbers (100+) which look like dollar credit balances, not sessions
high_vals = sess_vals[sess_vals > 30]
print(f"Entries with > 30 in 'After today': {len(high_vals)}")
if len(high_vals) > 0:
    hv_dist = Counter(int(x) for x in high_vals)
    print("These likely represent DOLLAR CREDIT balances, not session counts.")
    print(f"  Range: {high_vals.min():.0f} - {high_vals.max():.0f}")
    print(f"  Mean: {high_vals.mean():.0f}  Median: {high_vals.median():.0f}")

# Separate session-based from credit-based
print("\n--- Session-based vs Credit-based customers ---")
# Session customers have integer values typically 1-30
# Credit customers have values like $500, $1000, etc.
session_entries = sess_vals[(sess_vals >= 0) & (sess_vals <= 30)]
credit_entries = sess_vals[sess_vals > 30]
print(f"  Session-count entries (0-30): {len(session_entries)}")
print(f"  Credit-balance entries (>30): {len(credit_entries)}")

print("\n" + "="*70)
print("THRESHOLD RECOMMENDATION DATA POINTS")
print("="*70)
print(f"""
KEY FINDINGS:
- Most common package sizes: {Counter(totals_list).most_common(3)}
- Average package: {np.mean(totals_list):.1f} sessions, median: {np.median(totals_list):.1f}
- Smallest package: {min(totals_list)} sessions

RENEWAL BEHAVIOR (when customers buy new packages):""")
if len(pos_renew) > 0:
    print(f"- Customers typically renew with {pos_renew.median():.0f} sessions left (median)")
    print(f"- 75% of renewals happen with <= {np.percentile(pos_renew, 75):.0f} sessions remaining")
    print(f"- 50% of renewals happen with <= {np.percentile(pos_renew, 50):.0f} sessions remaining")
    print(f"- 25% of renewals happen with <= {np.percentile(pos_renew, 25):.0f} sessions remaining")

print(f"""
PAYMENT BREAKDOWN:
- Package (pre-paid sessions): {Counter(cats)['Package']} entries
- Credit (stored value): {Counter(cats)['Credit']} entries
- One-time (CC/Cash/etc): {Counter(cats).get('Credit Card',0) + Counter(cats).get('Cash',0) + Counter(cats).get('PayNow',0) + Counter(cats).get('Atome',0) + Counter(cats).get('GrabPay',0) + Counter(cats).get('NETS',0)} entries
""")
print("="*70)
print("DONE")
print("="*70)
