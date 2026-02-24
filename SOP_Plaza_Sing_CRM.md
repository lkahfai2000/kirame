# Standard Operating Procedure
# Plaza Sing Customer Relationship Management (CRM) System

**Outlet:** Plaza Singapura
**Version:** 1.0
**Effective Date:** 24 February 2026
**Last Updated:** 24 February 2026

---

## Table of Contents

1. [Purpose](#1-purpose)
2. [Overview](#2-overview)
3. [For Manager: Monthly CRM Update](#3-for-manager-monthly-crm-update)
4. [Understanding the CRM File](#4-understanding-the-crm-file)
5. [For Staff: Daily Actions](#5-for-staff-daily-actions)
6. [Health Status Definitions](#6-health-status-definitions)
7. [Renewal Conversation Guide](#7-renewal-conversation-guide)
8. [Escalation & Outreach](#8-escalation--outreach)
9. [Frequently Asked Questions](#9-frequently-asked-questions)

---

## 1. Purpose

This SOP describes how to maintain and use the Plaza Sing CRM system to:
- Track all customers and their package status
- Identify customers who are due for renewal
- Reduce customer churn through timely outreach
- Ensure consistent follow-up across all staff

---

## 2. Overview

The CRM is an Excel file (`Plaza_Sing_CRM.xlsx`) containing three sheets:

| Sheet | What It Contains | Who Uses It |
|---|---|---|
| **Customer Summary** | All 1,568 customers, color-coded by health status | Manager |
| **Renewal Due** | Customers running low on sessions or credit — your action list | Manager + Staff |
| **Transaction Log** | Every transaction, cleaned and searchable | Manager (reference) |

The CRM is regenerated monthly from the raw booking data in `Plaza Sing 2025.xlsx`.

---

## 3. For Manager: Monthly CRM Update

### When to Update
- **First week of each month**, after the previous month's tab is complete in the booking Excel file.

### Step-by-Step

1. **Ensure the monthly data is complete**
   - Open `Plaza Sing 2025.xlsx`
   - Confirm the latest month's tab (e.g. `FEB`, `MAR`) is filled in with all bookings

2. **Regenerate the CRM**
   - Open a Claude Code session at https://claude.ai/code
   - Say: **"Regenerate the CRM"**
   - Claude will run the script and produce an updated `Plaza_Sing_CRM.xlsx`

3. **Download the updated file**
   - The file will be pushed to GitHub at: `github.com/lkahfai2000/kirame`
   - Download `Plaza_Sing_CRM.xlsx` from the repository

4. **Review the Renewal Due list**
   - Open the **Renewal Due** sheet
   - Note any customers with an estimated next visit in the coming 1-2 weeks
   - Brief the relevant staff (see Section 5)

5. **Review At Risk and Churned customers**
   - Filter the **Customer Summary** sheet by Health Status
   - Decide on outreach actions (see Section 8)

### When 2026 Starts
- Create a new file `Plaza Sing 2026.xlsx` with monthly tabs (`JAN`, `FEB`, etc.)
- Tell Claude Code to add the new file to the script — this is a one-time config update

---

## 4. Understanding the CRM File

### Customer Summary Columns

| Column | Description |
|---|---|
| Customer Name | Customer's name (title case) |
| Mobile | Primary mobile number |
| Customer Type | **Session Package**, **Credit Package**, or **Walk-in** |
| Package Name | Name of their current/last package |
| Total Visits | Total visits across all time |
| First Visit Date | Date of their very first visit |
| Last Visit Date | Date of their most recent visit |
| Days Since Last Visit | Number of days since they last came in |
| Avg Visit Gap (days) | Average number of days between visits |
| Last Visit Gap (days) | Days between their last two visits |
| Balance | Sessions remaining (e.g. "3 sessions") or credit remaining (e.g. "$135.00") |
| Active Package | Yes/No — whether they have remaining sessions or credit |
| Total Spend | Total amount spent across all visits |
| Preferred Service | Their most frequently booked service |
| Preferred Staff | The staff member they see most often |
| Last Remark | Most recent remark from the booking sheet |
| Health Status | Color-coded status (see Section 6) |

### Renewal Due Columns

| Column | Description |
|---|---|
| Customer Name | Customer's name |
| Mobile | Contact number |
| Customer Type | Session Package or Credit Package |
| Package Name | Current package |
| Balance | Remaining sessions or credit |
| Days Since Last Visit | How long since they were last here |
| Avg Visit Gap (days) | Their usual visit frequency |
| Last Visit Date | When they last came in |
| Preferred Service | What they usually book |
| Preferred Staff | Who they usually see |
| Est. Next Visit | Predicted date of their next visit based on their pattern |

---

## 5. For Staff: Daily Actions

### At the Start of Each Week

1. **Check the Renewal Due list** (printed or on screen at the front desk)
2. Look at the **Est. Next Visit** column — focus on customers expected this week
3. Note down:
   - Their **name** and **mobile**
   - How many **sessions/credit** they have left
   - Their **preferred service** and **preferred staff**

### When a Renewal Due Customer Walks In

1. **Greet them warmly by name**
2. **During or after their session**, mention their remaining balance:
   - *"Hi [Name], just to let you know you have [X] sessions left on your package."*
3. **Offer the renewal** — see Section 7 for conversation scripts
4. If they renew → record the new package in the booking sheet as usual
5. If they decline → note it in the Remark column (e.g. "offered renewal, considering")

### When a Renewal Due Customer Does NOT Walk In

- If their **Est. Next Visit** date has passed by more than 7 days, escalate to the manager for outreach (see Section 8)

---

## 6. Health Status Definitions

The CRM assigns every customer a color-coded health status:

### Color Guide (as seen in the Excel file)

| Color | Status | What It Means |
|---|---|---|
| 🟢 Green | **Loyal** | Visited within 45 days AND has 4+ sessions or $300+ credit |
| 🔵 Blue | **Active** | Visiting regularly, healthy balance |
| 🟡 Yellow | **Renewal Due** | Running low — 1-3 sessions remaining or credit under $300 |
| 🟠 Orange | **At Risk** | Haven't visited in 90-180 days, or balance depleted |
| 🔴 Red | **Churned** | Haven't visited in over 180 days |
| ⚪ Grey | **Unknown** | Insufficient data |

### How Health Status Is Calculated

**Step 1 — Recency (days since last visit):**

| Days Since Last Visit | Base Level |
|---|---|
| 0–45 days | Recent |
| 46–90 days | Drifting |
| 91–180 days | At Risk |
| 181+ days | Churned (final — no override) |

**Step 2 — Balance modifier (for package/credit customers):**

| Balance | Effect |
|---|---|
| **Session customers:** 4+ sessions remaining | Boost ↑ (e.g. Recent → Loyal) |
| **Session customers:** 1-3 sessions remaining | Renewal Due flag |
| **Session customers:** 0 sessions | Downgrade ↓ |
| **Credit customers:** $300+ remaining | Boost ↑ |
| **Credit customers:** $1-$299 remaining | Renewal Due flag |
| **Credit customers:** $0 remaining | Downgrade ↓ |

---

## 7. Renewal Conversation Guide

### For Session Package Customers (1-3 sessions left)

> *"[Name], you've got [X] sessions left on your current package. A lot of our regulars find it easier to top up now so there's no gap in their routine. Would you like me to show you the package options?"*

If they hesitate:
> *"No pressure at all! Just wanted to give you a heads up so you can plan ahead."*

### For Credit Package Customers (under $300 remaining)

> *"[Name], your credit balance is at $[X]. Just a heads up — at your usual visit frequency, that's roughly [Y] more sessions. Would you like to top up today?"*

### Key Tips for Staff
- **Don't push too hard** — the goal is to inform, not pressure
- **Mention it once per visit**, ideally after the service when they're happy with the result
- **Use their visit pattern**: *"You usually come every [X] weeks, so this would last you about [Y] months"*
- **If they say no**, respect it and note in Remark. Try again next visit only if appropriate

---

## 8. Escalation & Outreach

### At Risk Customers (Orange — 90-180 days absent)

**Action:** Manager sends a WhatsApp/SMS within the first week of identifying them.

**Template:**
> *Hi [Name]! It's been a while since your last visit at Kirame Plaza Sing. We'd love to see you again 😊 Your [preferred service] slot is always open with [preferred staff]. Would you like to book a session this week?*

**Timing:** Send mid-week (Tue-Thu), between 10am-12pm or 6pm-8pm for best response rates.

### Churned Customers (Red — 180+ days absent)

**Action:** Monthly win-back campaign targeting churned customers.

**Options to consider:**
- Offer a trial/touchup session at a promotional rate
- Bundle with a new package deal
- Birthday or seasonal promotions

**Template:**
> *Hi [Name], we miss you at Kirame! We have a special offer this month — [describe offer]. Would you like to book a session? 😊*

### Tracking Outreach Results

When you reach out to a customer, update the **Remark** column in the booking sheet with:
- Date of outreach
- Method (WhatsApp/SMS/Call)
- Outcome (booked / considering / no reply / declined)

This will carry over into the next CRM refresh.

---

## 9. Frequently Asked Questions

**Q: How often should the CRM be updated?**
A: Once a month, after the previous month's data is finalized. More frequent updates are possible but usually not necessary.

**Q: A customer's status looks wrong — what do I do?**
A: Check their data in the booking Excel file. The CRM is only as accurate as the source data. Common issues: missing visit dates, sessions remaining not updated, or mobile number entered differently across months.

**Q: Can I add new columns or data to the CRM?**
A: Yes — tell Claude Code what you need (e.g. "add a birthday column", "add last outreach date") and the script will be updated.

**Q: What if a customer has two mobile numbers?**
A: The system uses the first mobile number. Ensure the primary number is listed first in the booking sheet (before any "/" separator).

**Q: A customer renewed but still shows as Renewal Due — why?**
A: The CRM reflects data up to the last monthly refresh. Their new package will appear after the next CRM update.

**Q: How do I change the renewal alert threshold?**
A: Tell Claude Code, e.g. "change renewal alert to 4 sessions" or "change credit alert to $200". The script will be updated accordingly.

---

*End of SOP — Plaza Sing CRM System v1.0*
