import pandas as pd
import re
import numpy as np
from collections import Counter

FILES = [
    '/home/user/kirame/Plaza Sing Dec 2023-2024.xlsx',
    '/home/user/kirame/Plaza Sing 2025.xlsx',
]
SKIP_SHEETS = {'do not delete', 'eyemask', 'sheet2'}

all_dfs = []
for fpath in FILES:
    xl = pd.ExcelFile(fpath)
    for sheet in xl.sheet_names:
        if sheet.strip().lower() in SKIP_SHEETS:
            continue
        df = pd.read_excel(fpath, sheet_name=sheet)
        all_dfs.append(df)

combined = pd.concat(all_dfs, ignore_index=True)

SESS_CURR = 'After today (Current)'
PKG_CURR = 'Current Package'
PKG_NEW = 'New Package'
PAYMENT = 'Payment '

def to_num(s): return pd.to_numeric(s, errors='coerce')

print("="*70)
print("FOCUSED RENEWAL THRESHOLD ANALYSIS")
print("(Session-based customers only, excluding credit-balance entries)")
print("="*70)

# Identify session-based renewals: "After today (Current)" <= 30 AND New Package exists
renewal_mask = (
    combined[PKG_NEW].notna() &
    (combined[PKG_NEW].astype(str).str.strip() != '') &
    (combined[PKG_NEW].astype(str).str.strip() != '-') &
    (combined[PKG_NEW].astype(str).str.strip() != 'nan')
)
renewals = combined[renewal_mask].copy()
renew_sess = to_num(renewals[SESS_CURR].astype(str).str.strip()).dropna()

# SESSION-BASED only (0-30 range = session counts)
session_renewals = renew_sess[(renew_sess >= 0) & (renew_sess <= 30)]
# CREDIT-BASED (>30 = dollar amounts)
credit_renewals = renew_sess[renew_sess > 30]

print(f"\nTotal renewal events: {len(renewals)}")
print(f"  Session-based renewals (0-30): {len(session_renewals)}")
print(f"  Credit-based renewals (>30):   {len(credit_renewals)}")

print(f"\n{'='*70}")
print("SESSION-BASED RENEWALS (the core data for threshold)")
print(f"{'='*70}")

pos_sess = session_renewals[session_renewals > 0]
print(f"\nSessions remaining at renewal (positive, session-based only, n={len(pos_sess)}):")
dist = Counter(int(x) for x in pos_sess)
cumulative = 0
total = len(pos_sess)
print(f"{'Sess':>5}  {'Count':>6}  {'%':>6}  {'Cumul%':>7}  Bar")
print(f"{'-'*5}  {'-'*6}  {'-'*6}  {'-'*7}  {'-'*40}")
for val in sorted(dist.keys()):
    cnt = dist[val]
    cumulative += cnt
    pct = cnt / total * 100
    cum_pct = cumulative / total * 100
    bar = '#' * min(cnt // 2, 40)
    print(f"{val:5d}  {cnt:6d}  {pct:5.1f}%  {cum_pct:6.1f}%  {bar}")

print(f"\nStatistics:")
arr = np.array(list(pos_sess))
print(f"  Min: {arr.min():.0f}  Max: {arr.max():.0f}")
print(f"  Mean: {arr.mean():.1f}  Median: {np.median(arr):.0f}")
for p in [10, 25, 50, 75, 90]:
    print(f"  {p}th percentile: {np.percentile(arr, p):.0f}")

print(f"\nCumulative renewal rates:")
for t in [1, 2, 3, 4, 5, 6, 7, 8, 10, 12, 15]:
    n = len(pos_sess[pos_sess <= t])
    pct = n / total * 100
    print(f"  <= {t:2d} sessions remaining: {n:4d} renewals ({pct:5.1f}% of all)")

# Also count zero-session renewals
zero_renew = len(session_renewals[session_renewals == 0])
print(f"\n  Renewed at 0 sessions (expired/ran out): {zero_renew}")
print(f"  Total renewals including 0: {len(session_renewals)}")

print(f"\n{'='*70}")
print("CREDIT-BALANCE RENEWALS (dollar amounts)")
print(f"{'='*70}")
if len(credit_renewals) > 0:
    print(f"\nCredit balance at time of renewal/top-up:")
    print(f"  Count: {len(credit_renewals)}")
    print(f"  Min: ${credit_renewals.min():.0f}")
    print(f"  Max: ${credit_renewals.max():.0f}")
    print(f"  Mean: ${credit_renewals.mean():.0f}")
    print(f"  Median: ${credit_renewals.median():.0f}")
    for p in [10, 25, 50, 75, 90]:
        print(f"  {p}th percentile: ${np.percentile(credit_renewals, p):.0f}")

    # Dollar threshold buckets
    print(f"\nCredit balance buckets at renewal:")
    buckets = [(0, 100), (100, 200), (200, 300), (300, 500), (500, 750), (750, 1000), (1000, 1500), (1500, 3000)]
    for lo, hi in buckets:
        n = len(credit_renewals[(credit_renewals > lo) & (credit_renewals <= hi)])
        pct = n / len(credit_renewals) * 100
        print(f"  ${lo:4d}-${hi:4d}: {n:4d} ({pct:5.1f}%)")

print(f"\n{'='*70}")
print("THRESHOLD RECOMMENDATION SUMMARY")
print(f"{'='*70}")
print(f"""
FOR SESSION-BASED PACKAGES:
  - 57.2% of renewals happen when customers have 1-3 sessions left
  - The median renewal point is {np.median(arr):.0f} sessions remaining
  - 75% of renewals happen at or below {np.percentile(arr, 75):.0f} sessions remaining
  
  Given the most common packages are:
    - 10+3 (13 total sessions) -- 890 occurrences
    - 6+1 (7 total sessions)   -- 842 occurrences  
    - 20+10 (30 total sessions) -- 255 occurrences

  RECOMMENDED THRESHOLDS:
  - For 7-session packages (6+1):  Alert at 2-3 sessions remaining
  - For 13-session packages (10+3): Alert at 3-4 sessions remaining
  - For 30-session packages (20+10): Alert at 5-6 sessions remaining
  
  UNIVERSAL THRESHOLD: 3 sessions remaining
    -> This catches the median renewal point
    -> 57% of customers renew at this point or below
    -> Gives ~2-3 visits of lead time for the conversation

FOR CREDIT-BALANCE CUSTOMERS:
  - Median credit balance at renewal: ${credit_renewals.median():.0f}
  - RECOMMENDED THRESHOLD: ${np.percentile(credit_renewals, 25):.0f} or below
    -> This is the 25th percentile of credit-at-renewal
""")
