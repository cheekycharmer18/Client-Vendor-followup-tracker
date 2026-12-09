# Standard Operating Procedure (SOP): Client & Vendor Follow-Up Tracker

This SOP ensures that every team member updates the **Client & Vendor Follow-Up Tracker** consistently so contact records, interaction logs, and follow-up reminders remain accurate.

---

## 1. Adding a New Client, Vendor, or Partner
1. Open the **`Contact Database`** tab.
2. Assign the next sequential **`Contact ID`** (e.g., `CNT-017`). Never reuse or delete existing IDs.
3. Fill in Company Name, Contact Person, Role/Title, Email, and Phone.
4. Select **`Type`** (`Client`, `Vendor`, `Partner`), **`Account Owner`**, and **`Status`** using the built-in dropdowns—do not type custom labels.
5. Set an initial **`Next Follow-Up Date`** in `YYYY-MM-DD` format for all non-inactive contacts.

## 2. Logging an Interaction
1. After every call, email, meeting, or chat, open the **`Interaction History`** tab.
2. Add a new row with the next **`Log ID`** (e.g., `INT-017`).
3. Select the **`Contact ID`** from the dropdown—**`Company Name`** auto-populates via formula.
4. Enter the Interaction Date, Channel, Logged By, Discussion Summary, Next Step / Action, and Next Follow-Up Set.
5. Return to **`Contact Database`** and update **`Last Contact Date`**, **`Next Follow-Up Date`**, and **`Status`** for that contact.

## 3. Status Field Definitions
| Status | When to Use |
| :--- | :--- |
| **Active** | Ongoing relationship with scheduled check-ins and no urgent blockers. |
| **Follow-Up Needed** | Outreach or action is required from our team (or follow-up date is overdue/approaching). |
| **Waiting on Reply** | We sent a proposal, quote, or request and are awaiting the external contact's response. |
| **Onboarding** | New client or vendor currently in setup, integration, or contract onboarding. |
| **Inactive** | Paused, archived, or non-renewed relationship (excluded from overdue alerts). |

## 4. Weekly Review Cadence & Data Hygiene
- **Twice-Weekly Check (Monday & Thursday):** Filter **`Contact Database`** by **`Follow-Up Health`** = `Overdue` or `Due Soon` and complete pending outreach.
- **Protect Formula Columns:** Never overwrite **`Days to Follow-Up`**, **`Follow-Up Health`**, **`Interactions`**, or **`Company Name`** in `Interaction History`.
