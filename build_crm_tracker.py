"""
Client and Vendor Follow-Up Tracker (CRM-Style) Generator
Builds a Google Sheets & Excel compatible CRM workbook (.xlsx) with:
- Overview dashboard (KPIs, summary tables, charts)
- Contact Database (clients, vendors, partners with dynamic follow-up health)
- Interaction History (linked by Contact ID with INDEX/MATCH company lookup)
- SOP tab (step-by-step team update guide)
- Lists tab (dropdown data validations)
"""

from datetime import date, timedelta
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Color Palette (Teal & Slate CRM Theme)
# ---------------------------------------------------------------------------
TEAL_DARK = "0F3D3E"
TEAL_MID = "17595B"
SLATE_BG = "F3F6F8"
CARD_BG = "FFFFFF"
BORDER_GRAY = "D5DFE5"
TEXT_DARK = "1E293B"
TEXT_MUTED = "64748B"

ACCENT_BLUE = "2563EB"
ACCENT_GREEN = "16A34A"
ACCENT_AMBER = "D97706"
ACCENT_RED = "DC2626"
ACCENT_TEAL = "0D9488"

FILL_GREEN_SOFT = "DCFCE7"
FILL_BLUE_SOFT = "DBEAFE"
FILL_AMBER_SOFT = "FEF3C7"
FILL_RED_SOFT = "FEE2E2"
FILL_GRAY_SOFT = "F1F5F9"
FILL_ZEBRA = "F8FAFC"

THIN_SIDE = Side(border_style="thin", color=BORDER_GRAY)
MED_TEAL_SIDE = Side(border_style="medium", color=TEAL_DARK)
CARD_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_BORDER = Border(bottom=MED_TEAL_SIDE, left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE)

FONT_FAMILY = "Calibri"


def style_range(ws, cell_range, font=None, fill=None, border=None, alignment=None, num_format=None):
    for row in ws[cell_range]:
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if border:
                cell.border = border
            if alignment:
                cell.alignment = alignment
            if num_format:
                cell.number_format = num_format


def build_crm_workbook(output_path: Path) -> None:
    wb = openpyxl.Workbook()
    default_ws = wb.active

    ws_over = wb.create_sheet("Overview")
    ws_contacts = wb.create_sheet("Contact Database")
    ws_history = wb.create_sheet("Interaction History")
    ws_sop = wb.create_sheet("SOP")
    ws_lists = wb.create_sheet("Lists")

    wb.remove(default_ws)

    ws_over.sheet_properties.tabColor = TEAL_DARK
    ws_contacts.sheet_properties.tabColor = ACCENT_TEAL
    ws_history.sheet_properties.tabColor = ACCENT_BLUE
    ws_sop.sheet_properties.tabColor = ACCENT_AMBER
    ws_lists.sheet_properties.tabColor = TEXT_MUTED

    today = date(2026, 12, 9)

    # =========================================================================
    # 1. LISTS TAB
    # =========================================================================
    contact_types = ["Client", "Vendor", "Partner"]
    statuses = ["Active", "Follow-Up Needed", "Waiting on Reply", "Onboarding", "Inactive"]
    owners = ["Ayan Chatterjee", "Maya Lin", "Marcus Vance", "Elena Rostova", "David Kim"]
    channels = ["Email", "Phone Call", "Video Meeting", "In-Person", "Slack/Chat"]

    list_headers = ["Contact Type", "Status", "Account Owner", "Channel"]
    list_cols = [contact_types, statuses, owners, channels]

    for col_idx, (hdr, items) in enumerate(zip(list_headers, list_cols), start=1):
        c = ws_lists.cell(row=1, column=col_idx, value=hdr)
        c.font = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL_DARK)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws_lists.column_dimensions[get_column_letter(col_idx)].width = 24
        for row_idx, val in enumerate(items, start=2):
            cell = ws_lists.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            cell.border = CARD_BORDER
    ws_lists.row_dimensions[1].height = 26

    # =========================================================================
    # 2. CONTACT DATABASE TAB
    # =========================================================================
    ws_contacts.views.sheetView[0].showGridLines = True

    ws_contacts.merge_cells("A1:O1")
    ws_contacts["A1"] = "CLIENT & VENDOR CONTACT DATABASE (CRM)"
    ws_contacts["A1"].font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    ws_contacts["A1"].fill = PatternFill("solid", fgColor=TEAL_DARK)
    ws_contacts["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_contacts.row_dimensions[1].height = 32

    ws_contacts.merge_cells("A2:O2")
    ws_contacts["A2"] = "Master database of clients, vendors, and partners. Update Last Contact Date, Next Follow-Up Date, and Status after every interaction (see SOP tab)."
    ws_contacts["A2"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=TEXT_MUTED)
    ws_contacts["A2"].fill = PatternFill("solid", fgColor=SLATE_BG)
    ws_contacts["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_contacts.row_dimensions[2].height = 22

    contact_headers = [
        "Contact ID",           # A
        "Type",                 # B
        "Company Name",         # C
        "Contact Person",       # D
        "Role / Title",         # E
        "Email",                # F
        "Phone",                # G
        "Account Owner",        # H
        "Status",               # I
        "Last Contact Date",    # J
        "Next Follow-Up Date",  # K
        "Days to Follow-Up",    # L (Formula)
        "Follow-Up Health",     # M (Formula)
        "Interactions",         # N (Formula)
        "Notes / Context",      # O
    ]
    for col_idx, hdr in enumerate(contact_headers, start=1):
        c = ws_contacts.cell(row=4, column=col_idx, value=hdr)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL_MID)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = HEADER_BORDER
    ws_contacts.row_dimensions[4].height = 28

    sample_contacts = [
        ("CNT-001", "Client", "Northstar Retail Group", "Claire Bennett", "VP Operations", "c.bennett@northstarretail.com", "+1-415-555-0142", owners[0], "Active", -6, 4, "Q4 fulfillment expansion; happy with SLA"),
        ("CNT-002", "Client", "Vanguard MedTech", "Rajesh Patel", "Director of Supply", "r.patel@vanguardmed.io", "+1-650-555-0198", owners[1], "Follow-Up Needed", -12, -2, "Need to confirm Q1 order volume forecast"),
        ("CNT-003", "Client", "Crestline Foods", "Hannah Brooks", "Procurement Lead", "hbrooks@crestlinefoods.com", "+1-312-555-0114", owners[2], "Waiting on Reply", -8, 1, "Sent revised pricing proposal on Dec 1"),
        ("CNT-004", "Client", "Solstice Apparel", "Liam O'Connor", "Head of E-Commerce", "liam@solsticeapparel.co", "+1-212-555-0167", owners[0], "Onboarding", -3, 2, "Integrating EDI order feed; go-live next week"),
        ("CNT-005", "Client", "BluePeak Logistics", "Sofia Alvarez", "Operations Manager", "sofia@bluepeaklog.com", "+1-512-555-0183", owners[3], "Active", -4, 10, "Monthly check-in scheduled"),
        ("CNT-006", "Client", "Harborview Hospitality", "Daniel Cho", "Purchasing Director", "dcho@harborview.com", "+1-206-555-0129", owners[4], "Inactive", -45, -15, "Paused seasonal contract until Q2"),
        ("CNT-007", "Vendor", "Apex Freight Carriers", "Tomás Rivera", "Account Executive", "trivera@apexfreight.com", "+1-305-555-0155", owners[2], "Follow-Up Needed", -10, -1, "QBR remediation call pending confirmation"),
        ("CNT-008", "Vendor", "CloudScale ERP Systems", "Nadia Kowalski", "Customer Success Mgr", "nadia@cloudscaleerp.com", "+1-408-555-0171", owners[1], "Active", -2, 3, "Escalated webhook latency ticket #441"),
        ("CNT-009", "Vendor", "PackRight Corrugated", "Greg Dawson", "Regional Sales Mgr", "gdawson@packright.com", "+1-614-555-0136", owners[3], "Waiting on Reply", -7, 2, "Awaiting updated COI & Q1 volume rebate"),
        ("CNT-010", "Vendor", "SecureGate IT Services", "Kevin Wu", "Security Lead", "kwu@securegate.net", "+1-415-555-0190", owners[4], "Follow-Up Needed", -9, -2, "Pending SAML SSO metadata XML for CRM"),
        ("CNT-011", "Vendor", "Metro Cold Chain", "Angela Foster", "Dispatch Supervisor", "afoster@metrocold.com", "+1-713-555-0148", owners[2], "Active", -5, 7, "On-time rate improved to 98.4%"),
        ("CNT-012", "Vendor", "SwiftPrint Labeling", "Oscar Mendez", "Production Coord.", "omendez@swiftprint.co", "+1-602-555-0122", owners[3], "Onboarding", -3, 5, "Sample barcode labels approved"),
        ("CNT-013", "Partner", "Nexus 3PL Network", "Priya Nair", "Partnership Director", "pnair@nexus3pl.com", "+1-646-555-0188", owners[0], "Active", -6, 6, "Backup Midwest warehouse capacity agreed"),
        ("CNT-014", "Partner", "FinEdge Advisory", "Rachel Green", "Principal Consultant", "rgreen@finedge.com", "+1-617-555-0109", owners[1], "Waiting on Reply", -11, 0, "Reviewing freight cost benchmark report"),
        ("CNT-015", "Client", "Summit Outdoor Gear", "Ethan Park", "Supply Chain Lead", "epark@summitoutdoor.com", "+1-303-555-0174", owners[4], "Active", -1, 12, "Holiday peak shipping running smoothly"),
        ("CNT-016", "Vendor", "ClearView Analytics", "Megan Scott", "Solutions Architect", "mscott@clearview.ai", "+1-206-555-0163", owners[0], "Inactive", -60, -30, "Evaluated tool; deferred to next fiscal year"),
    ]

    max_row = 100
    for idx, c in enumerate(sample_contacts):
        r = 5 + idx
        cid, ctype, comp, person, role, email, phone, own, stat, l_off, f_off, notes = c
        l_date = today + timedelta(days=l_off)
        f_date = today + timedelta(days=f_off)

        vals = [
            cid, ctype, comp, person, role, email, phone, own, stat, l_date, f_date,
            f'=IF(I{r}="Inactive","",K{r}-TODAY())',
            f'=IF(I{r}="Inactive","Inactive",IF(K{r}<TODAY(),"Overdue",IF(K{r}-TODAY()<=3,"Due Soon","Scheduled")))',
            f'=COUNTIF(\'Interaction History\'!$B$5:$B$200,A{r})',
            notes,
        ]
        fill = PatternFill("solid", fgColor=FILL_ZEBRA if idx % 2 == 1 else CARD_BG)
        for col_i, val in enumerate(vals, start=1):
            cell = ws_contacts.cell(row=r, column=col_i, value=val)
            cell.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            cell.fill = fill
            cell.border = CARD_BORDER
            if col_i in (1, 2, 9, 10, 11, 12, 13, 14):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if col_i in (10, 11):
                cell.number_format = "yyyy-mm-dd"
            elif col_i in (12, 14):
                cell.number_format = "0"
        ws_contacts.row_dimensions[r].height = 24

    # Data Validation
    dv_type = DataValidation(type="list", formula1="=Lists!$A$2:$A$4", allow_blank=True)
    dv_stat = DataValidation(type="list", formula1="=Lists!$B$2:$B$6", allow_blank=True)
    dv_own = DataValidation(type="list", formula1="=Lists!$C$2:$C$6", allow_blank=True)
    for dv, col in [(dv_type, "B"), (dv_own, "H"), (dv_stat, "I")]:
        ws_contacts.add_data_validation(dv)
        dv.add(f"{col}5:{col}{max_row}")

    # Conditional Formatting
    ws_contacts.conditional_formatting.add(f"I5:I{max_row}", CellIsRule(operator="equal", formula=['"Active"'], fill=PatternFill("solid", fgColor=FILL_GREEN_SOFT), font=Font(color=ACCENT_GREEN, bold=True)))
    ws_contacts.conditional_formatting.add(f"I5:I{max_row}", CellIsRule(operator="equal", formula=['"Follow-Up Needed"'], fill=PatternFill("solid", fgColor=FILL_RED_SOFT), font=Font(color=ACCENT_RED, bold=True)))
    ws_contacts.conditional_formatting.add(f"I5:I{max_row}", CellIsRule(operator="equal", formula=['"Waiting on Reply"'], fill=PatternFill("solid", fgColor=FILL_AMBER_SOFT), font=Font(color=ACCENT_AMBER, bold=True)))
    ws_contacts.conditional_formatting.add(f"I5:I{max_row}", CellIsRule(operator="equal", formula=['"Onboarding"'], fill=PatternFill("solid", fgColor=FILL_BLUE_SOFT), font=Font(color=ACCENT_BLUE, bold=True)))
    ws_contacts.conditional_formatting.add(f"I5:I{max_row}", CellIsRule(operator="equal", formula=['"Inactive"'], fill=PatternFill("solid", fgColor=FILL_GRAY_SOFT), font=Font(color=TEXT_MUTED, bold=True)))

    ws_contacts.conditional_formatting.add(f"M5:M{max_row}", CellIsRule(operator="equal", formula=['"Overdue"'], fill=PatternFill("solid", fgColor=FILL_RED_SOFT), font=Font(color=ACCENT_RED, bold=True)))
    ws_contacts.conditional_formatting.add(f"M5:M{max_row}", CellIsRule(operator="equal", formula=['"Due Soon"'], fill=PatternFill("solid", fgColor=FILL_AMBER_SOFT), font=Font(color=ACCENT_AMBER, bold=True)))
    ws_contacts.conditional_formatting.add(f"M5:M{max_row}", CellIsRule(operator="equal", formula=['"Scheduled"'], fill=PatternFill("solid", fgColor=FILL_GREEN_SOFT), font=Font(color=ACCENT_GREEN, bold=True)))

    ws_contacts.freeze_panes = "A5"
    ws_contacts.auto_filter.ref = f"A4:O{4 + len(sample_contacts)}"

    c_widths = [11, 10, 24, 18, 20, 26, 16, 18, 18, 16, 17, 16, 16, 12, 34]
    for i, w in enumerate(c_widths, start=1):
        ws_contacts.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # 3. INTERACTION HISTORY TAB
    # =========================================================================
    ws_history.views.sheetView[0].showGridLines = True

    ws_history.merge_cells("A1:I1")
    ws_history["A1"] = "INTERACTION HISTORY LOG"
    ws_history["A1"].font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    ws_history["A1"].fill = PatternFill("solid", fgColor=TEAL_DARK)
    ws_history["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_history.row_dimensions[1].height = 32

    ws_history.merge_cells("A2:I2")
    ws_history["A2"] = "Log every call, email, and meeting here. Select Contact ID from the dropdown to auto-populate Company Name."
    ws_history["A2"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=TEXT_MUTED)
    ws_history["A2"].fill = PatternFill("solid", fgColor=SLATE_BG)
    ws_history["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_history.row_dimensions[2].height = 22

    hist_headers = [
        "Log ID",               # A
        "Contact ID",           # B
        "Company Name",         # C (Formula INDEX/MATCH)
        "Interaction Date",     # D
        "Channel",              # E
        "Logged By",            # F
        "Discussion Summary",   # G
        "Next Step / Action",   # H
        "Next Follow-Up Set",   # I
    ]
    for col_idx, hdr in enumerate(hist_headers, start=1):
        c = ws_history.cell(row=4, column=col_idx, value=hdr)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL_MID)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = HEADER_BORDER
    ws_history.row_dimensions[4].height = 28

    sample_history = [
        ("INT-001", "CNT-001", -20, "Video Meeting", owners[0], "Reviewed Q4 peak fulfillment KPIs; 99.1% on-time.", "Share Dec capacity forecast", -6),
        ("INT-002", "CNT-001", -6, "Email", owners[0], "Sent December warehouse capacity allocation sheet.", "Confirm mid-month check-in", 4),
        ("INT-003", "CNT-002", -12, "Phone Call", owners[1], "Discussed Q1 medical kit demand spike.", "Follow up for signed Q1 PO", -2),
        ("INT-004", "CNT-003", -8, "Email", owners[2], "Delivered revised tiered freight pricing proposal.", "Await procurement sign-off", 1),
        ("INT-005", "CNT-004", -10, "Video Meeting", owners[0], "Kickoff call for EDI order integration.", "Complete sandbox test", -3),
        ("INT-006", "CNT-004", -3, "Slack/Chat", owners[0], "Confirmed sandbox EDI 850/856 test passed.", "Schedule production cutover", 2),
        ("INT-007", "CNT-005", -4, "Phone Call", owners[3], "Routine ops sync; no open shipping issues.", "Next monthly sync", 10),
        ("INT-008", "CNT-007", -10, "Email", owners[2], "Shared QBR scorecard noting 3 late deliveries.", "Book remediation call", -1),
        ("INT-009", "CNT-008", -2, "Video Meeting", owners[1], "Debugged ERP webhook 504 timeout with engineering.", "Verify patch in staging", 3),
        ("INT-010", "CNT-009", -7, "Email", owners[3], "Requested updated COI certificate and Q1 rebate.", "Follow up if no reply", 2),
        ("INT-011", "CNT-010", -9, "Email", owners[4], "Requested SAML SSO metadata XML for CRM.", "Escalate ticket #SEC-4821", -2),
        ("INT-012", "CNT-011", -5, "Phone Call", owners[2], "Reviewed Nov cold-chain temperature logs.", "Continue weekly monitoring", 7),
        ("INT-013", "CNT-012", -3, "In-Person", owners[3], "Inspected sample barcode pallet labels.", "Approve first production batch", 5),
        ("INT-014", "CNT-013", -6, "Video Meeting", owners[0], "Agreed on contingency Midwest overflow terms.", "Finalize MSA addendum", 6),
        ("INT-015", "CNT-014", -11, "Email", owners[1], "Sent Q4 freight benchmark deck for review.", "Collect feedback", 0),
        ("INT-016", "CNT-015", -1, "Phone Call", owners[4], "Confirmed holiday carrier pickup windows.", "Post-holiday review", 12),
    ]

    max_hist_row = 200
    for idx, h in enumerate(sample_history):
        r = 5 + idx
        lid, cid, d_off, chan, by, summ, nxt, nf_off = h
        i_date = today + timedelta(days=d_off)
        nf_date = today + timedelta(days=nf_off)

        vals = [
            lid, cid,
            f'=IFERROR(INDEX(\'Contact Database\'!$C$5:$C$100,MATCH(B{r},\'Contact Database\'!$A$5:$A$100,0)),"")',
            i_date, chan, by, summ, nxt, nf_date,
        ]
        fill = PatternFill("solid", fgColor=FILL_ZEBRA if idx % 2 == 1 else CARD_BG)
        for col_i, val in enumerate(vals, start=1):
            cell = ws_history.cell(row=r, column=col_i, value=val)
            cell.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            cell.fill = fill
            cell.border = CARD_BORDER
            if col_i in (1, 2, 4, 5, 9):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if col_i in (4, 9):
                cell.number_format = "yyyy-mm-dd"
        ws_history.row_dimensions[r].height = 24

    dv_cid = DataValidation(type="list", formula1="='Contact Database'!$A$5:$A$100", allow_blank=True)
    dv_chan = DataValidation(type="list", formula1="=Lists!$D$2:$D$6", allow_blank=True)
    dv_by = DataValidation(type="list", formula1="=Lists!$C$2:$C$6", allow_blank=True)
    for dv, col in [(dv_cid, "B"), (dv_chan, "E"), (dv_by, "F")]:
        ws_history.add_data_validation(dv)
        dv.add(f"{col}5:{col}{max_hist_row}")

    ws_history.freeze_panes = "A5"
    ws_history.auto_filter.ref = f"A4:I{4 + len(sample_history)}"

    h_widths = [11, 13, 24, 16, 15, 18, 38, 30, 17]
    for i, w in enumerate(h_widths, start=1):
        ws_history.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # 4. OVERVIEW TAB (KPIs + Summary Tables + Charts)
    # =========================================================================
    ws_over.views.sheetView[0].showGridLines = False
    over_widths = {
        "A": 3, "B": 20, "C": 13, "D": 13, "E": 3,
        "F": 20, "G": 13, "H": 13, "I": 3,
        "J": 18, "K": 13,
    }
    for col_l, w in over_widths.items():
        ws_over.column_dimensions[col_l].width = w

    for r in range(1, 42):
        ws_over.row_dimensions[r].height = 20

    ws_over.merge_cells("B2:I2")
    ws_over["B2"] = "CLIENT & VENDOR FOLLOW-UP TRACKER — CRM OVERVIEW"
    ws_over["B2"].font = Font(name=FONT_FAMILY, size=15, bold=True, color="FFFFFF")
    ws_over["B2"].fill = PatternFill("solid", fgColor=TEAL_DARK)
    ws_over["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws_over.merge_cells("J2:K2")
    ws_over["J2"] = '=TEXT(TODAY(),"mmm dd, yyyy")'
    ws_over["J2"].font = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
    ws_over["J2"].fill = PatternFill("solid", fgColor=TEAL_DARK)
    ws_over["J2"].alignment = Alignment(horizontal="right", vertical="center", indent=1)
    ws_over.row_dimensions[2].height = 34

    ws_over.merge_cells("B3:K3")
    ws_over["B3"] = "Live CRM summary of client, vendor, and partner relationships — automatically synced with Contact Database & Interaction History"
    ws_over["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=TEXT_MUTED)
    ws_over["B3"].fill = PatternFill("solid", fgColor=SLATE_BG)
    ws_over["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_over.row_dimensions[3].height = 22

    # KPI Cards (Rows 5-6)
    kpi_specs = [
        ("B5:C5", "B6:C6", "TOTAL CONTACTS", "=COUNTA('Contact Database'!A5:A100)", TEAL_DARK),
        ("D5:D5", "D6:D6", "CLIENTS", '=COUNTIF(\'Contact Database\'!B5:B100,"Client")', ACCENT_TEAL),
        ("F5:F5", "F6:F6", "VENDORS", '=COUNTIF(\'Contact Database\'!B5:B100,"Vendor")', ACCENT_BLUE),
        ("G5:H5", "G6:H6", "FOLLOW-UPS OVERDUE", '=COUNTIF(\'Contact Database\'!M5:M100,"Overdue")', ACCENT_RED),
        ("J5:K5", "J6:K6", "DUE WITHIN 3 DAYS", '=COUNTIF(\'Contact Database\'!M5:M100,"Due Soon")', ACCENT_AMBER),
    ]
    ws_over.row_dimensions[5].height = 20
    ws_over.row_dimensions[6].height = 34

    for lbl_rng, val_rng, title, formula, accent in kpi_specs:
        if ":" in lbl_rng and lbl_rng.split(":")[0] != lbl_rng.split(":")[1]:
            ws_over.merge_cells(lbl_rng)
            ws_over.merge_cells(val_rng)
        tl_l = lbl_rng.split(":")[0]
        tl_v = val_rng.split(":")[0]
        ws_over[tl_l] = title
        style_range(ws_over, lbl_rng, font=Font(name=FONT_FAMILY, size=9, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=accent), border=CARD_BORDER, alignment=Alignment(horizontal="center", vertical="center"))
        ws_over[tl_v] = formula
        style_range(ws_over, val_rng, font=Font(name=FONT_FAMILY, size=18, bold=True, color=accent), fill=PatternFill("solid", fgColor=CARD_BG), border=CARD_BORDER, alignment=Alignment(horizontal="center", vertical="center"), num_format="0")

    # Table 1: Contacts by Type (B8:D12)
    ws_over.merge_cells("B8:D8")
    ws_over["B8"] = "CONTACTS BY TYPE"
    style_range(ws_over, "B8:D8", font=Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=TEAL_MID), alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws_over.row_dimensions[8].height = 24

    for idx, h in enumerate(["Type", "Count", "% Share"], start=2):
        c = ws_over.cell(row=9, column=idx, value=h)
        c.font = Font(name=FONT_FAMILY, size=9, bold=True, color=TEXT_DARK)
        c.fill = PatternFill("solid", fgColor=SLATE_BG)
        c.border = HEADER_BORDER
        c.alignment = Alignment(horizontal="center" if idx > 2 else "left", vertical="center")

    for i, ct in enumerate(contact_types):
        r = 10 + i
        c1 = ws_over.cell(row=r, column=2, value=ct)
        c2 = ws_over.cell(row=r, column=3, value=f'=COUNTIF(\'Contact Database\'!$B$5:$B$100,B{r})')
        c3 = ws_over.cell(row=r, column=4, value=f'=IFERROR(C{r}/SUM($C$10:$C$12),0)')
        for c in (c1, c2, c3):
            c.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            c.border = CARD_BORDER
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c3.number_format = "0.0%"

    # Table 2: Relationship Status Breakdown (F8:H14)
    ws_over.merge_cells("F8:H8")
    ws_over["F8"] = "RELATIONSHIP STATUS"
    style_range(ws_over, "F8:H8", font=Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=TEAL_MID), alignment=Alignment(horizontal="left", vertical="center", indent=1))

    for idx, h in enumerate(["Status", "Contacts", "% Share"], start=6):
        c = ws_over.cell(row=9, column=idx, value=h)
        c.font = Font(name=FONT_FAMILY, size=9, bold=True, color=TEXT_DARK)
        c.fill = PatternFill("solid", fgColor=SLATE_BG)
        c.border = HEADER_BORDER
        c.alignment = Alignment(horizontal="center" if idx > 6 else "left", vertical="center")

    for i, st in enumerate(statuses):
        r = 10 + i
        c1 = ws_over.cell(row=r, column=6, value=st)
        c2 = ws_over.cell(row=r, column=7, value=f'=COUNTIF(\'Contact Database\'!$I$5:$I$100,F{r})')
        c3 = ws_over.cell(row=r, column=8, value=f'=IFERROR(G{r}/SUM($G$10:$G$14),0)')
        for c in (c1, c2, c3):
            c.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            c.border = CARD_BORDER
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c3.number_format = "0.0%"

    # Table 3: Interactions by Channel (J8:K14)
    ws_over.merge_cells("J8:K8")
    ws_over["J8"] = "INTERACTIONS BY CHANNEL"
    style_range(ws_over, "J8:K8", font=Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=TEAL_MID), alignment=Alignment(horizontal="left", vertical="center", indent=1))

    for idx, h in enumerate(["Channel", "Logged"], start=10):
        c = ws_over.cell(row=9, column=idx, value=h)
        c.font = Font(name=FONT_FAMILY, size=9, bold=True, color=TEXT_DARK)
        c.fill = PatternFill("solid", fgColor=SLATE_BG)
        c.border = HEADER_BORDER
        c.alignment = Alignment(horizontal="center" if idx > 10 else "left", vertical="center")

    for i, ch in enumerate(channels):
        r = 10 + i
        c1 = ws_over.cell(row=r, column=10, value=ch)
        c2 = ws_over.cell(row=r, column=11, value=f'=COUNTIF(\'Interaction History\'!$E$5:$E$200,J{r})')
        for c in (c1, c2):
            c.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            c.border = CARD_BORDER
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")

    # Charts on Overview (Row 17+)
    ch_type = DoughnutChart()
    ch_type.title = "Contacts by Type"
    ch_type.style = 10
    ch_type.add_data(Reference(ws_over, min_col=3, min_row=9, max_row=12), titles_from_data=True)
    ch_type.set_categories(Reference(ws_over, min_col=2, min_row=10, max_row=12))
    ch_type.dataLabels = DataLabelList()
    ch_type.dataLabels.showPercent = True
    ch_type.width = 12.5
    ch_type.height = 7.5
    ws_over.add_chart(ch_type, "B17")

    ch_stat = BarChart()
    ch_stat.type = "bar"
    ch_stat.title = "Contacts by Relationship Status"
    ch_stat.style = 10
    ch_stat.legend = None
    ch_stat.add_data(Reference(ws_over, min_col=7, min_row=9, max_row=14), titles_from_data=True)
    ch_stat.set_categories(Reference(ws_over, min_col=6, min_row=10, max_row=14))
    ch_stat.width = 14.0
    ch_stat.height = 7.5
    ws_over.add_chart(ch_stat, "F17")

    ch_chan = BarChart()
    ch_chan.type = "col"
    ch_chan.title = "Outreach Volume by Channel"
    ch_chan.style = 10
    ch_chan.legend = None
    ch_chan.add_data(Reference(ws_over, min_col=11, min_row=9, max_row=14), titles_from_data=True)
    ch_chan.set_categories(Reference(ws_over, min_col=10, min_row=10, max_row=14))
    ch_chan.width = 11.5
    ch_chan.height = 7.5
    ws_over.add_chart(ch_chan, "J17")

    # =========================================================================
    # 5. SOP TAB (Standard Operating Procedure)
    # =========================================================================
    ws_sop.views.sheetView[0].showGridLines = False
    sop_widths = {"A": 3, "B": 26, "C": 78}
    for col_l, w in sop_widths.items():
        ws_sop.column_dimensions[col_l].width = w

    ws_sop.merge_cells("B2:C2")
    ws_sop["B2"] = "STANDARD OPERATING PROCEDURE (SOP): UPDATING THE CRM TRACKER"
    ws_sop["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    ws_sop["B2"].fill = PatternFill("solid", fgColor=TEAL_DARK)
    ws_sop["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sop.row_dimensions[2].height = 32

    ws_sop.merge_cells("B3:C3")
    ws_sop["B3"] = "Follow these guidelines so client and vendor records stay accurate, consistent, and actionable for every team member."
    ws_sop["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color=TEXT_MUTED)
    ws_sop["B3"].fill = PatternFill("solid", fgColor=SLATE_BG)
    ws_sop["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sop.row_dimensions[3].height = 22

    sop_sections = [
        ("1. Adding a New Contact", [
            ("Assign Unique Contact ID", "Use the next sequential ID in 'Contact Database' (e.g., CNT-017). Never reuse or delete existing IDs."),
            ("Use Dropdown Fields", "Always select Type (Client/Vendor/Partner), Account Owner, and Status from the dropdowns—do not type custom labels."),
            ("Set Initial Follow-Up Date", "Every active or onboarding contact must have a Next Follow-Up Date in YYYY-MM-DD format."),
        ]),
        ("2. Logging an Interaction", [
            ("Log Immediately", "After every call, email, or meeting, add a new row in 'Interaction History' with the next Log ID (e.g., INT-017)."),
            ("Link by Contact ID", "Select the Contact ID from the dropdown; Company Name will auto-populate via formula."),
            ("Update Master Record", "Return to 'Contact Database' and update Last Contact Date, Next Follow-Up Date, and Status for that contact."),
        ]),
        ("3. Status Definitions", [
            ("Active", "Ongoing relationship with scheduled check-ins and no urgent blockers."),
            ("Follow-Up Needed", "Action or outreach is required from our team (or follow-up date is approaching/overdue)."),
            ("Waiting on Reply", "We sent a proposal, quote, or request and are awaiting the external contact's response."),
            ("Onboarding", "New client or vendor currently in setup, integration, or contract onboarding."),
            ("Inactive", "Paused, archived, or non-renewed relationship (excluded from overdue follow-up alerts)."),
        ]),
        ("4. Weekly Review Cadence", [
            ("Monday & Thursday Check", "Filter 'Contact Database' by Follow-Up Health = 'Overdue' or 'Due Soon' and clear all pending outreach."),
            ("Data Hygiene", "Do not overwrite formula columns (Days to Follow-Up, Follow-Up Health, Interactions, or Company Name in History)."),
        ]),
    ]

    cur_r = 5
    for sec_title, rows in sop_sections:
        ws_sop.merge_cells(f"B{cur_r}:C{cur_r}")
        ws_sop[f"B{cur_r}"] = sec_title
        style_range(ws_sop, f"B{cur_r}:C{cur_r}", font=Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=TEAL_MID), alignment=Alignment(horizontal="left", vertical="center", indent=1))
        ws_sop.row_dimensions[cur_r].height = 24
        cur_r += 1

        for step_name, step_desc in rows:
            c_step = ws_sop.cell(row=cur_r, column=2, value=step_name)
            c_desc = ws_sop.cell(row=cur_r, column=3, value=step_desc)
            c_step.font = Font(name=FONT_FAMILY, size=10, bold=True, color=TEAL_DARK)
            c_desc.font = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
            style_range(ws_sop, f"B{cur_r}:C{cur_r}", fill=PatternFill("solid", fgColor=CARD_BG), border=CARD_BORDER, alignment=Alignment(horizontal="left", vertical="center", wrap_text=True))
            ws_sop.row_dimensions[cur_r].height = 28
            cur_r += 1
        cur_r += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Successfully generated: {output_path}")


if __name__ == "__main__":
    out = Path(__file__).parent / "Client_Vendor_FollowUp_Tracker.xlsx"
    build_crm_workbook(out)
