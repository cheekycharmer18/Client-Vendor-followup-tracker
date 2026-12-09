# Client and Vendor Follow-Up Tracker (CRM-Style)

A Google Sheets & Excel-compatible CRM-style tracker for managing client, vendor, and partner relationships—featuring a structured contact database, linked interaction history, automated follow-up health alerts, summary charts, and a built-in team SOP.

## Files

- `Client_Vendor_FollowUp_Tracker.xlsx` — Ready-to-use CRM workbook (upload to Google Drive and open with Google Sheets, or open directly in Excel).
- `SOP.md` — Standalone Standard Operating Procedure for team-wide record updates (also included inside the workbook's `SOP` tab).
- `build_crm_tracker.py` — Python (`openpyxl`) script to regenerate or customize the workbook.

## Workbook Tabs

1. **Overview**
   - Live KPI cards: Total Contacts, Clients, Vendors, Follow-Ups Overdue, and Due Within 3 Days.
   - Summary tables and 3 charts: Contacts by Type, Relationship Status Breakdown, and Outreach Volume by Channel.
2. **Contact Database**
   - 16 sample client, vendor, and partner records with `Account Owner`, `Status`, `Last Contact Date`, and `Next Follow-Up Date`.
   - Dynamic formulas for `Days to Follow-Up`, `Follow-Up Health` (`Overdue`, `Due Soon`, `Scheduled`, `Inactive`), and `Interactions` count.
   - Dropdown validations and color-coded conditional formatting.
3. **Interaction History**
   - 16 sample interaction logs linked to `Contact Database` via `Contact ID` dropdown and `INDEX/MATCH` auto-lookup for `Company Name`.
4. **SOP**
   - Built-in step-by-step guide explaining how to add contacts, log interactions, apply status definitions, and run weekly reviews.
5. **Lists**
   - Central reference lists powering all dropdown validations.

## Using in Google Sheets

1. Upload `Client_Vendor_FollowUp_Tracker.xlsx` to Google Drive.
2. Click **Open with Google Sheets**.
3. All formulas (`COUNTIF`, `INDEX/MATCH`, `TODAY`, `IFERROR`), dropdowns, and conditional formatting rules work natively.

## Regenerating the Workbook

```bash
python build_crm_tracker.py
```
