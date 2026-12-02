# AstriCloud Tracker Automation System

## Overview

A Google Apps Script automation system that manages customer contract tracking for WORQ's virtual landline (AstriCloud) service. The system automates the full lifecycle of customer contracts: intake from a Google Form, payment tracking on a monthly grid, renewal reminders via email, renewal processing, archival of terminated customers, and restoration of archived customers who renew at the last minute.

## Google Workspace Links

| Resource | Testing | Production |
|----------|---------|------------|
| Google Sheet | [Testing Sheet (Shuk-Testing)](https://docs.google.com/spreadsheets/d/1CV6_BGhpISWgCxwAICuRi6ePmVb-KqOxgTnRs_PkzvE) | [Production Sheet](https://docs.google.com/spreadsheets/d/1t_-C-TZjd7dN6uweYG3wdZkToVAG4pxfEKInIG-TolE/edit?pli=1&gid=266634575#gid=266634575) |
| Apps Script | [Testing Script](https://script.google.com/u/0/home/projects/11ALID35r_Yk8GKoVbMevWCfBOPmhftR52lYktgicqDSNJ7E64t4_2tl4/) | [Production Script](https://script.google.com/u/0/home/projects/1RCLJ-hDSe_9ESl4LpHEfaYhaM5BhD8MpOEJ0XgLYDIx9ZSVxO9n_EQvH/) |
| Registration Form | [Testing Form](https://docs.google.com/forms/d/1SHLd02pJIEZcr1wcgEIslmT-1mthZQfOC--kWyTN7b4/edit) | [Production Form](https://docs.google.com/forms/d/1UAEJlLobYMUNB5JJFadbjHIEs1TmA90k6-1plIgERhs/preview) |
| Termination Request Form | [Testing Form](https://docs.google.com/forms/d/1A7TxeyFz8QotG107PWon4GVZCV1MkWkChXgVG3zRA6Y/edit) | [Production Form (client link)](https://docs.google.com/forms/d/e/1FAIpQLSccX6orbIQLcSI4-VQOC2Mv9Ij6h2zRGosD7prkXhTZa3rGSw/viewform) |

> The previous testing sheet/script (`1USIQ…` / `1T-z8…`) is superseded by Shuk-Testing (Nov 2026), which has the termination form and `TEST_EMAIL_OVERRIDE` set.

---

## Sheet Structure

The spreadsheet contains 7 active sheets:

### 1. TRACKER (Main sheet)
The central tracking sheet with a monthly payment grid. It has **two header rows**:
- **Row 1**: Year group labels (2024, 2025, 2026, ...) spanning the month columns
- **Row 2**: Month column names (Feb-2024, Mar-2024, ...)
- **Row 3+**: Customer data

| Column | Field | Description |
|--------|-------|-------------|
| A | NO | Auto-incremented row number via SEQUENCE formula in A3 — never written to directly by scripts |
| B | Company Name | Customer company name |
| C | WORQ Location | Which WORQ outlet the customer belongs to |
| D | Company Email | Contact email for the customer |
| E | Pilot Number | Virtual landline number (triggers auto-population when entered) |
| F | Renewal Status | Tracks renewal lifecycle: `1st/2nd/3rd/Last Reminder Sent`, `Renew`, `Renewed`, `Not Renewing`, `Terminated` |
| G | Contract Start | Auto-set to 1st of the current month when pilot number is entered |
| H | Contract End | Auto-set to last day of the 12th month from contract start |
| I+ | Monthly columns (Feb-2024, ...) | Payment status: `paid`, `renew`, `terminate`, `not proceed` |

### 2. Form Responses 1
Auto-populated by the linked Google Form.

| Column | Field | Used? |
|--------|-------|-------|
| A | Timestamp | Ignored |
| B | Email | Copied to TRACKER col D |
| C | Company Name | Copied to TRACKER col B |
| D | Registration Number | Ignored |
| E | WORQ Location | Copied to TRACKER col C |
| F-X | Other fields | Ignored |

### 3. ARCHIVED
Storage for terminated customer records. Same column structure as TRACKER (col A = SEQUENCE formula, col B onwards = customer data). Terminated companies are never re-added to TRACKER by the copy function. Archived companies can be restored back to TRACKER via `[06] Restore Archived Customer`.

### 4. Archived Form Responses
Storage for duplicate form submissions. When the `onFormSubmit` trigger detects that an incoming submission's email already exists in a prior row of Form Responses 1, the row is moved here automatically. Same column structure as Form Responses 1 (Timestamp, Email, Company Name, Registration Number, WORQ Location, ...). Created automatically on first duplicate detection if the sheet does not exist.

### 5. Addresses
Lookup table mapping WORQ location names to their location-specific email addresses. Used by `getLocationEmail()` to CC the correct location inbox on customer emails.

| Column | Field | Description |
|--------|-------|-------------|
| A | Site | WORQ location name (must match exactly what appears in TRACKER col C) |
| B | Address | Full address of the location (informational only) |
| C | Emails | Location-specific email address (e.g. `ttdi@worq.space`) |

### 6. Config
Runtime Key/Value settings sheet. Lets admins change vendor email recipients **without a code deploy** — the scripts read these values at send time via `getConfigValue()`, falling back to the hardcoded `CONFIG` values in `01 code.gs` if the sheet or a key is missing/blank. Created and seeded on demand via the **Setup / Refresh Config Sheet (Vendor Emails)** menu item (`setupConfigSheet()`).

| Column | Field | Description |
|--------|-------|-------------|
| A | Key | Setting name (must match exactly, case-insensitive). Row 1 is the header. |
| B | Value | Setting value |

**Recognised keys:**
| Key | Used by | Meaning |
|-----|---------|---------|
| `VENDOR_EMAIL` | `getVendorEmail()` | Main "To" recipient for vendor notification emails (AstriCloud) |
| `VENDOR_CC` | `getVendorCc()` | Comma-separated CC list for vendor notification emails |
| `TERMINATION_NOTIFY_EMAIL` | `sendTerminationRequestOpsEmail_()` | Recipient of the termination-request notification (production: `it@worq.space`; fallback `CONFIG.ALERT_EMAIL`). The client's outlet email is CC'd automatically. Seeded by `createTerminationForm()` **only if the Config sheet already exists** — on a sheet without one, run `setupConfigSheet()` first or add the row by hand. |
| `TEST_EMAIL_OVERRIDE` | `sendMail_()` | **Testing copies only — never on production.** When set, every email the script sends goes only to this address (subject prefixed `[TEST]`, original recipients shown in a banner). |

> Edit column B to add/remove recipients — changes apply on the next email, no `clasp push` required. The Config sheet is the source of truth; the `CONFIG.VENDOR_EMAIL` / `CONFIG.VENDOR_CC` values in code are only a fallback used when the sheet or key is absent.

### 7. Termination Requests
Auto-populated by the **Termination Request Form** (created by `createTerminationForm()`, Nov 2026). The tab name must stay exactly `Termination Requests` — `handleFormSubmit_()` routes submissions by tab name.

| Column | Field | Notes |
|--------|-------|-------|
| A | Timestamp | |
| B | Company Name | Reference only — not used for matching |
| C | Pilot Number (Virtual Landline Number) | Matched against TRACKER col E (any format: `03-3015008`, `+60 3…`, missing leading 0) |
| D | Registered Company Email | Must equal TRACKER col D of the matched row |
| E | Reason for Termination | Copied into the AstriCloud email's Reason column once verified |
| F | Acknowledgement | Required checkbox (service runs to contract end, no refund) |
| G–J | Processing Status, Matched TRACKER Company, Contract End Date, Processed At | Written by the script. `NEEDS REVIEW …` rows are highlighted red. Setting Processing Status to e.g. `Approved by Ops` lets the reason reach AstriCloud. |

> Question titles are read by name (`TERMINATION.Q` in `11 TerminationForm.gs`) — renaming a question in the form breaks matching.

---

## File Structure & Functions

### 01 code.gs — Configuration & Triggers
The main entry point. Contains the global `CONFIG` object (declared with `var` for cross-file accessibility in Apps Script V8) and menu/trigger management.

**CONFIG.TRACKER_COLS:**
| Key | Column | Description |
|-----|--------|-------------|
| NO | A (1) | Row number |
| COMPANY_NAME | B (2) | Company name |
| WORQ_LOCATION | C (3) | WORQ outlet |
| COMPANY_EMAIL | D (4) | Contact email |
| PILOT_NUMBER | E (5) | Virtual landline number |
| RENEWAL_STATUS | F (6) | Renewal lifecycle status |
| CONTRACT_START | G (7) | Contract start date |
| CONTRACT_END | H (8) | Contract end date |
| FIRST_MONTH | I (9) | First month column (Feb-2024) |

**CONFIG.ARCHIVED_FORM_RESPONSES_SHEET:** Sheet name for duplicate form submissions (`'Archived Form Responses'`).

**CONFIG.CONFIG_SHEET:** Sheet name for the runtime Key/Value config sheet (`'Config'`).

**CONFIG.VENDOR_EMAIL:** *Fallback* main recipient for vendor notification emails (AstriCloud). At runtime the value is read from the **Config** sheet via `getVendorEmail()`; this hardcoded value is used only if the sheet/key is missing.

**CONFIG.VENDOR_CC:** *Fallback* comma-separated CC list for vendor notification emails (AstriCloud team + WORQ internal recipients). At runtime the value is read from the **Config** sheet via `getVendorCc()`; this hardcoded value is used only if the sheet/key is missing.

**CONFIG.REMINDER_MONTHS:** `[3, 2, 1, 0]` — the months-before-expiry thresholds at which reminders fire (0 = the expiry month itself).

**CONFIG.REMINDER_STAGES:** Maps months-to-expiry → the status written to TRACKER col F. This is the escalation ladder the monthly job walks:

| Months left | Status set | Email sent |
|---|---|---|
| 3 | `1st Reminder Sent` | Standard countdown reminder |
| 2 | `2nd Reminder Sent` | Standard countdown reminder |
| 1 | `3rd Reminder Sent` | Standard countdown reminder |
| 0 | `Last Reminder Sent` | **Final notice** — distinct urgent wording |

**CONFIG.RENEWAL_STATUS_VALUES:** The full dropdown list for col F — the four reminder stages above plus `Renew`, `Renewed`, `Not Renewing`.

**REMINDER_STAGE_ORDER** (module-level, not in CONFIG): the four reminder stages ordered weakest → strongest. Used to guarantee a company's status is only ever *advanced*, never downgraded or re-sent.

**CONFIG.ALERT_EMAIL:** Recipient for automated failure alerts (`it@worq.space`). See `notifyError_()`.

**CONFIG.REMINDER_SUMMARY_EMAIL:** Recipient for the monthly reminder run summary (`it@worq.space`).

| Function | Type | Description |
|----------|------|-------------|
| `onOpen()` | Auto-trigger | Creates the custom menu when the spreadsheet is opened |
| `setupAutoReminderTrigger()` | Editor | Installs the monthly trigger — runs `monthlyRenewalReminders()` on the **1st of every month (~8 AM)**. Idempotent; also removes the legacy daily `checkAndSendReminders` trigger. |
| `removeAutoReminderTrigger()` | Editor | Removes the reminder trigger (monthly + any legacy daily). |
| `removeReminderTriggers_()` | Internal | Deletes reminder triggers; returns the count removed. |
| `notifyError_(context, error)` | Internal | Emails an error alert (function name, time, message, stack) to `CONFIG.ALERT_EMAIL`. Called from the catch blocks of unattended triggered functions so silent failures become visible. |
| `checkTriggerHealth()` | Editor | Lists installed triggers and warns if `monthlyRenewalReminders` or `onFormSubmit` is missing. **Worth running periodically** — a dropped trigger silently stops reminders or vendor signup emails with no other warning. |
| `columnLetter_(col)` | Internal | Converts a 1-based column number to its A1 letter (8 → H). Lives in `03 MonthHighlighter.gs`. |

**Menu items (in order):**
| # | Label | Function |
|---|-------|----------|
| [01] | Copy New Entries from Form | `copyNewEntriesToTracker()` |
| [02] | Check & Send Renewal Reminders | `checkAndSendReminders()` |
| [03] | Backfill Missing Paid Status | `backfillMissingPaidStatus()` |
| [04] | Sync Renewals from Renewal Status | `syncRenewals()` |
| [05] | Archive Terminated Customers | `archiveTerminated()` |
| [06] | Restore Archived Customer | `showRestoreArchivedDialog()` |
| — | *(separator)* | — |
| | Sort by Contract Start Date | `sortByContractStartDate()` |
| | Highlight Renewal Urgency | `highlightRenewalUrgency()` |
| | Clear Renewal Highlights | `clearRenewalHighlights()` |
| | Find Lapsed Contracts | `findLapsedContracts()` |

#### Editor-only functions (not in the menu)

One-time setup and maintenance functions are deliberately kept **out of the menu** to reduce clutter. Run them from the [Apps Script editor](https://script.google.com/u/0/home/projects/1RCLJ-hDSe_9ESl4LpHEfaYhaM5BhD8MpOEJ0XgLYDIx9ZSVxO9n_EQvH/): select the function in the dropdown at the top, then click **Run**. A matching list is kept in a comment block at the bottom of `onOpen()` in `01 code.gs`.

| Function | When to run |
|----------|-------------|
| `checkTriggerHealth()` | Periodically — verifies the automation triggers are still installed |
| `setupConfigSheet()` | Once — creates/seeds the **Config** sheet (vendor emails) |
| `setupAutoReminderTrigger()` | Once — installs the monthly reminder trigger |
| `setupFormSubmitTrigger()` | Once — installs the `onFormSubmit` trigger |
| `setupUrgencyFormatting()` | Once, or after changing the urgency colors — rebuilds conditional formatting on Contract End Date |
| `setupRenewalStatusDropdown()` | Once, or after changing `RENEWAL_STATUS_VALUES` — applies the col F dropdown to all rows |
| `migrateReminderStages()` | Rarely — realigns reminder stages to months-to-expiry. **Sends no emails.** |
| `removeAutoReminderTrigger()` | Only to disable automated reminders |
| `removeFormSubmitTrigger()` | Only to disable automated form handling |
| `removeArchivedDuplicatesFromTracker()` | One-time cleanup |

---

### 02 FormToTracker.gs — Form Data Processing
Handles new customer intake and pilot number activation.

| Function | Type | Description |
|----------|------|-------------|
| `copyNewEntriesToTracker()` | Manual ([01] menu) | Catch-up: copies any form responses not yet in TRACKER. New registrations are normally added automatically on submit. Deduplicates by company name (case and surrounding spaces ignored) against both TRACKER and ARCHIVED to prevent re-adding terminated companies. |
| `addRegistrationToTracker_(companyName, location, email)` | Internal (via `onFormSubmit`) | Adds one new registration to TRACKER right after the AstriCloud signup email, using the same skip rule as [01]. |
| `onPilotNumberEdit(e)` | Installable trigger | When a pilot number is entered in col E, validates for duplicates, then auto-sets contract dates and 12 months of "paid" |
| `populate12MonthsPaid(sheet, rowNumber)` | Internal | Populates 12 monthly columns with "paid" + dropdown validation from the contract start date |
| `backfillMissingPaidStatus()` | Manual | Scans all TRACKER rows with a contract start date but no monthly data, and backfills with "paid". Rows that already have monthly data are skipped. |

> **Trigger setup**: In the Apps Script Triggers UI, create an installable **On edit** trigger pointing to `onPilotNumberEdit` (not the built-in `onEdit`). Using a non-reserved function name prevents double-firing.

**Workflow:**
1. Customer fills out Google Form
2. On submit, the company (Company Name, Company Email, Location) is added to TRACKER automatically with empty pilot/contract fields (`[01] Copy New Entries` is only a manual catch-up)
   - Skips companies already present in TRACKER **or** ARCHIVED
3. Admin manually enters a Pilot Number in column E
4. `onPilotNumberEdit()` fires:
   - Checks for duplicate pilot numbers across all TRACKER rows — shows error modal and clears the cell if duplicate found
   - Sets Contract Start = **1st of the current month**
   - Sets Contract End = **last day of the 12th month** (e.g. 1 Feb 2026 → 31 Jan 2027)
5. `populate12MonthsPaid()` fills the next 12 month columns with "paid" and adds dropdown validation
   - Reads month headers from **row 2** (handles both string and Date-formatted header cells)

---

### 03 MonthHighlighter.gs — Visual Highlighting
Highlights the current month column, and colors rows/dates by renewal urgency.

| Function | Type | Description |
|----------|------|-------------|
| `highlightCurrentMonth()` | Scheduled / Manual | Clears all month column backgrounds, then highlights the current month column in cyan (#00FFFF) |
| `setupUrgencyFormatting()` | Editor | Rebuilds **conditional formatting** on the Contract End Date column (col H) so the color reflects months-to-expiry. **Self-updating — no need to re-run.** |
| `highlightRenewalUrgency()` | Manual / Menu | Applies **static** urgency colors to cols B–H. Must be re-run as dates change. |
| `clearRenewalHighlights()` | Manual / Menu | Clears the static urgency colors from cols B–H |
| `urgencyMonthsDiff_(today, endDate)` | Internal | Whole-month difference; positive if endDate is in the future |
| `columnLetter_(col)` | Internal | Converts a 1-based column number to its A1 letter (8 → H) |

- `highlightCurrentMonth()` reads month headers from **row 2** (handles both string and Date-formatted header cells) and clears backgrounds from column I (FIRST_MONTH = 9) across all rows

**Urgency color scheme** — shared by both functions, and aligned to the reminder stages:

| Months to expiry | Color | Hex | Reminder stage |
|---|---|---|---|
| 3 | 🟩 Light green | `#D9EAD3` | 1st Reminder |
| 2 | 🟨 Light yellow | `#FFF2CC` | 2nd Reminder |
| 1 | 🟧 Light orange | `#FCE5CD` | 3rd Reminder |
| 0 / past | 🟥 Light red | `#F4CCCC` | Last Reminder (final notice) |

Rows with status `Renewed` / `Not Renewing` / `Terminated` are left uncolored by `setupUrgencyFormatting()` — a decided contract isn't urgent. (`highlightRenewalUrgency()` additionally paints `Renewed` rows the same light green, since they're safe.)

> **Which to use:** `setupUrgencyFormatting()` is preferred. It computes the month difference **inside the rule formula** (`YEAR`/`MONTH` against `TODAY()`), so cells roll from green → yellow → orange → red on their own as time passes. `highlightRenewalUrgency()` writes static backgrounds and goes stale until re-run. If you use both, the static one can overwrite the conditional colors.

> **Note:** `setupUrgencyFormatting()` replaces any existing conditional format rules **on col H only** — rules targeting other columns are preserved. It supersedes the legacy rules that keyed off the old `Pending` status, which silently stopped working when the reminder stages replaced `Pending`.

---

### 04 RenewalReminders.gs — Email Reminder System
Sends automated renewal reminder emails at 3, 2, 1 and 0 months (expiry month) before contract end. **Runs automatically on the 1st of every month.** Tracks renewal status directly in TRACKER col F via an escalating stage ladder.

| Function | Type | Description |
|----------|------|-------------|
| `checkAndSendReminders()` | Manual / Menu | Menu entry point — runs the engine and shows a UI alert with the run summary |
| `monthlyRenewalReminders()` | **Scheduled trigger** | Automated entry point (1st of each month). Runs the engine under error alerting and emails a run summary. Installed via `setupAutoReminderTrigger()`. |
| `runRenewalReminders()` | Internal | The core engine — no UI, no side effects beyond sending. Returns a result object. Shared by both entry points above. |
| `sendReminderRunSummary_(summary)` | Internal | Emails a table of who was reminded to `CONFIG.REMINDER_SUMMARY_EMAIL`, so unattended runs leave a visible trace. Also surfaces **lapsed contracts** (see below). |
| `migrateReminderStages()` | Editor | **One-time migration.** Realigns col F reminder stages to each row's current months-to-expiry, **without sending any email**. Shows a preview and asks for confirmation before writing. Only touches rows that are blank, legacy `Pending`, or already at a reminder stage — never `Renew`/`Renewed`/`Not Renewing`/`Terminated`. |
| `setupRenewalStatusDropdown()` | Editor | Applies dropdown validation (`CONFIG.RENEWAL_STATUS_VALUES`) to all rows in TRACKER col F |
| `getMonthsDifference(date1, date2)` | Internal | Calculates the whole-month difference between two dates |
| `sendRenewalReminderEmail(companyName, email, pilotNumber, expiryDate, monthsLeft, worqLocation)` | Internal | Sends the renewal reminder email via `MailApp.sendEmail()`. CC's it@worq.space and the location inbox and sets Reply-To to `it@worq.space`. Company name is normalised to Proper Case before use. |
| `sendRenewalConfirmationEmail(companyName, email, pilotNumber, newStartDate, newEndDate, worqLocation)` | Internal | Sends a thank-you confirmation email when a customer renews, including their new effective tenure. CC's it@worq.space and the location inbox. Company name is normalised to Proper Case. |
| `sendTerminationEmail(companyName, email, pilotNumber, endDate, worqLocation)` | Internal | Sends a termination confirmation email when a customer chooses Not Renewing. CC's it@worq.space and the location inbox. Company name is normalised to Proper Case. |
| `sendVendorNotificationEmail(renewals, terminations)` | Internal | Sends a **single batched HTML table email** to the AstriCloud vendor (Theinosha) listing all renewals and terminations processed in the sync run. Terminations appear first (red), renewals second (green). Subject is `Astricloud Landline Subscription Update - {Month Year}`. Recipients are configured in `CONFIG.VENDOR_EMAIL` and `CONFIG.VENDOR_CC`. |
| `toProperCase(str)` | Internal | Converts a company name string to Title Case (e.g. `"INCOMPLETENESS THEOREM SDN BHD"` → `"Incompleteness Theorem Sdn Bhd"`). Applied in all customer-facing and vendor email functions, and in the Restore Archived dialog. |
| `formatPilotNumber(pilotNumber)` | Internal | Restores the leading zero on pilot numbers that Google Sheets strips when stored as a numeric value (e.g. `327746340` → `0327746340`). |
| `getLocationEmail(worqLocation)` | Internal | Looks up the location-specific email from the **Addresses** sheet by matching col A (Site) to the customer's WORQ Location. Returns the email in col C, or `null` if no match found. |
| `getVendorEmail()` | Internal | Returns the vendor "To" address from the **Config** sheet (`VENDOR_EMAIL` key), falling back to `CONFIG.VENDOR_EMAIL` if the sheet or key is missing/blank. |
| `getVendorCc()` | Internal | Returns the vendor CC list from the **Config** sheet (`VENDOR_CC` key), falling back to `CONFIG.VENDOR_CC` if the sheet or key is missing/blank. |
| `getConfigValue(key)` | Internal | Generic Key/Value lookup in the **Config** sheet (col A = Key, col B = Value, row 1 = header). Returns the trimmed value string, or `null` if the sheet/key is missing or blank. Mirrors the `getLocationEmail()` lookup pattern. |
| `setupConfigSheet()` | Manual / Menu | Creates the **Config** sheet if missing and seeds it with the current `CONFIG.VENDOR_EMAIL` / `VENDOR_CC` values. Non-destructive — existing keys are never overwritten. |

**Reminder escalation (the core model):**

Each run computes `monthsUntilExpiry` and looks up the target stage in `CONFIG.REMINDER_STAGES` (3 → 1st, 2 → 2nd, 1 → 3rd, 0 → Last). It sends **only if the target stage is strictly stronger than the row's current stage**, per `REMINDER_STAGE_ORDER`.

This single rule gives three important properties:
- **Idempotent** — re-running in the same month is a no-op (months-left hasn't changed, so the target stage isn't stronger). Safe to run manually any time.
- **No downgrades** — a company at `3rd Reminder Sent` can never drop back to `1st`.
- **No duplicate sends** — each stage fires at most once per contract cycle.

**Skip logic in `runRenewalReminders()`:**
- Skips rows with no contract end date or no email
- Skips rows already decided — col F is `Renew`, `Renewed`, `Not Renewing`, or `Terminated` (except the `Renewed` clearing case below)
- Skips rows outside the 3/2/1/0-month window (including contracts already past — negative months have no target stage)
- Skips rows whose current stage already ≥ the target stage
- After sending, sets col F to the target stage with dropdown validation

**Auto-clearing the `Renewed` status:**

Each monthly run blanks the status of any `Renewed` row whose contract is **more than 3 months** from expiry, returning the row to a clean white state. It starts a fresh reminder cycle naturally once it comes back within 3 months.

> **The >3-month guard is load-bearing.** `Renewed` is what suppresses reminders — an empty status has stage rank `-1`, so *any* target stage outranks it and sends immediately. Clearing a row still inside the reminder window would instantly re-remind a customer who had just renewed (e.g. a short or backdated renewal). The guard keeps `Renewed` in place until the contract is safely out of range.

Only `Renewed` is cleared. `Not Renewing` and `Terminated` are kept — they mark customers awaiting `[04] Sync` / `[05] Archive`, and clearing them would erase a recorded decision and make the rows look unhandled.

Cleared rows are reported in the run summary email and the UI alert.

> **No auto-termination.** After the final notice (0 months), a non-responding customer stays at `Last Reminder Sent` — the system never auto-sends a termination email or auto-sets `Not Renewing`. Handling stragglers is a deliberate manual step.

**What happens after the final notice:** once the end date passes, months-to-expiry goes negative, no target stage exists, and the row is skipped by every subsequent run — no further emails, no status change. The company becomes a **lapsed contract** and is surfaced two ways:

1. **Automatically** — the monthly run summary email leads with a red "⚠️ N lapsed contracts need a decision" block, and the count appears in the subject line. This is the push mechanism; it needs no one to remember anything.
2. **On demand** — the **Find Lapsed Contracts** menu item.

Both use the same detection helper (`getLapsedContracts_()` in `09 HealthCheck.gs`), so they can never disagree.

**Email Details:**
- Format: HTML (`htmlBody`) — text wraps naturally at the reader's window width
- Sender display name: "WORQ Operations Team" (sent from the script owner's Google account)
- Reply-To: `it@worq.space` — customer replies route to the IT inbox regardless of who the script runs as
- CC: Location-specific email from the Addresses sheet (e.g. `ttdi@worq.space`) — only the matching location is CC'd; omitted if no match is found
- Reminder subject (3/2/1 months): `⏰ Virtual Landline Renewal Reminder - X Month(s) Until Expiry`
- **Final notice subject (0 months):** `⚠️ Virtual Landline Expiring This Month - Action Required` — distinct urgent wording noting the service will be deactivated after the expiry date
- Confirmation subject: `✅ Virtual Landline Renewal Confirmed - Thank You, {Company}!`
- Termination subject: `Virtual Landline Service Termination Confirmation - {Company}`

> **Note on Reply All:** When a customer clicks Reply All, their email client addresses the reply to `it@worq.space` (Reply-To) and CC's the location email. This is the expected behaviour for actual customer accounts. Testing from the same account that sent the email will not reflect Reply-To correctly due to a Gmail self-reply quirk.

---

### 05 RenewalSync.gs — Renewal Processing
Processes renewal decisions from TRACKER col F and updates contract dates and monthly statuses. Also handles Not Renewing customers.

| Function | Type | Description |
|----------|------|-------------|
| `syncRenewals()` | Scheduled / Manual | Reads TRACKER col F — processes `Renew` and `Not Renewing` rows. Also reads `worqLocation` (col C) to pass to email functions for CC routing. |
| `populate12MonthsFromDate(sheet, rowNumber, startDate)` | Internal | Populates 12 monthly columns from a given start date: first month = `renew`, subsequent months = `paid` |
| `extendMonthHeaders(sheet, upToDate)` | Internal | Auto-extends TRACKER month header columns (rows 1 & 2) up to the required date. Called automatically before populating months. No-ops if headers already cover the range. |
| `markMonthCell(sheet, rowNumber, targetDate, value)` | Internal | Sets a single month column cell to a given value by matching the month header |

**Renew workflow (col F = "Renew"):**
1. Reads current Contract End from col H
2. New Contract Start = **1st of the month after current end** (avoids day-overflow issues, e.g. Jan 31 + 1 month ≠ Feb 28)
3. New Contract End = current end date + 1 year
4. Updates col G and col H with new dates
5. **`extendMonthHeaders()`** — automatically adds new month columns if the new end date goes beyond the last existing header (e.g. renewing into 2028 adds Jan-2028 through the required month; year label added in row 1 at each new January)
6. Populates 12 months from new start: first month = `renew`, rest = `paid`
7. Sets col F to `Renewed`
8. Sends renewal confirmation email (if email is present)

**Not Renewing workflow (col F = "Not Renewing"):**
1. Marks the contract end month cell as `terminate`
2. Sets col F to `Terminated`
3. Sends termination confirmation email (if email is present)
4. Admin then runs `archiveTerminated()` manually to move the row to ARCHIVED

---

### 06 ArchiveTerminated.gs — Customer Archival
Moves terminated customers from TRACKER to ARCHIVED.

| Function | Type | Description |
|----------|------|-------------|
| `archiveTerminated()` | Manual | Scans monthly status columns (col I onwards) for `terminate`, copies columns B onwards to ARCHIVED (skipping col A), deletes from TRACKER. Processes bottom-to-top to avoid index shifting. |
| `removeArchivedDuplicatesFromTracker()` | Manual | Scans TRACKER for any company that already exists in ARCHIVED (case-insensitive) and removes it. Use as a one-time cleanup if companies were re-added before the duplicate-check fix. |

- Writes columns B onwards only — column A (SEQUENCE formula) is never overwritten in either sheet
- Once archived, `copyNewEntriesToTracker()` will never re-add the company

---

### 07 SortByContractDate.gs — TRACKER Sorting
Sorts TRACKER data rows by Contract Start Date, oldest to newest.

| Function | Type | Description |
|----------|------|-------------|
| `sortByContractStartDate()` | Manual | Sorts all TRACKER data rows (row 3+) by Contract Start Date ascending. Rows without a contract date are pushed to the bottom. Shows a summary alert on completion. |

- Both header rows (row 1 = year labels, row 2 = month labels) are preserved
- Writes columns B onwards only — column A (SEQUENCE formula) is left untouched
- Rows with no company name are treated as undated and moved to the bottom

---

### 08 RestoreArchived.gs — Restore Archived Customers
Restores archived customers back to TRACKER for last-minute renewals where the contract end date has lapsed but the company decides to renew.

| Function | Type | Description |
|----------|------|-------------|
| `showRestoreArchivedDialog()` | Manual | Opens an HTML modal dialog listing all companies in the ARCHIVED sheet. User selects one or more to restore. Shows an alert if ARCHIVED is empty. |
| `restoreArchivedCompanies(indices)` | Called from dialog | Moves selected rows from ARCHIVED back to TRACKER (columns B onwards, skipping col A), deletes them from ARCHIVED, then re-sorts TRACKER by Contract Start Date. Shows a confirmation alert listing restored companies. |
| `formatDateForDialog_(value)` | Internal | Formats a date value (Date object or string) to `dd MMM yyyy` for display in the HTML dialog. |
| `sortTrackerSilently_()` | Internal | Sorts TRACKER by Contract Start Date without showing an alert — used internally after restore so the caller controls the feedback shown to the user. |

**Restore workflow:**
1. Admin runs `[07] Restore Archived Customer` from the menu
2. HTML modal opens listing all archived companies with their Contract Start and End dates
3. Admin ticks one or more companies (checkbox per row; "Select all" header checkbox available)
4. Admin clicks **Restore Selected**
5. Selected rows are moved from ARCHIVED to TRACKER (columns B onwards, skipping col A)
6. TRACKER is automatically re-sorted by Contract Start Date (oldest → newest)
7. Confirmation alert shows which companies were restored

> After restoring, the admin should update the company's Renewal Status (col F) and run `[04] Sync Renewals` as needed to extend the contract dates and repopulate monthly statuses.

---

### RestoreArchivedDialog.html — Restore Dialog UI
HTML modal rendered by `showRestoreArchivedDialog()` via `HtmlService.createTemplateFromFile()`.

- Checkbox table listing all archived companies (Company Name, Contract Start, Contract End)
- "Select all" header checkbox with indeterminate state support
- Selected count shown in the footer
- **Restore Selected** button (disabled until at least one company is checked)
- Calls `google.script.run.restoreArchivedCompanies(indices)` on submit
- Uses `<?!= companies ?>` (unescaped scriptlet) to inject the JSON array — required to prevent HtmlService from HTML-encoding the double quotes

---

### 09 HealthCheck.gs — Lapsed Contract Detection
Finds customers whose contract ended with no renewal decision recorded — the end of the line for the reminder ladder, since it never auto-terminates.

| Function | Type | Description |
|----------|------|-------------|
| `getLapsedContracts_()` | Internal | Shared detection. Returns structured data for every TRACKER row whose Contract End Date has passed and whose col F is **not** `Renewed` / `Terminated` / `Not Renewing`. Sorted longest-lapsed first. |
| `findLapsedContracts()` | Manual / Menu | Shows the lapsed list in a UI alert (truncated to 20 entries) |

A row lapses when its end date passes without an admin decision — typically sitting at `Last Reminder Sent` after the customer ignored all four reminders, but also any row left blank or mid-ladder.

`getLapsedContracts_()` is the single source of truth, used by both `findLapsedContracts()` (on demand) and `sendReminderRunSummary_()` (the monthly push). Changing the lapse rule in one place changes it everywhere.

---

### 10 FormSubmitHandler.gs — Automatic Form Submit Processing
Handles new Google Form submissions automatically via an installable `onFormSubmit` trigger. On each submission it highlights the new row, detects duplicate emails, routes duplicates to a separate archive sheet, and notifies the AstriCloud vendor for genuine new signups.

| Function | Type | Description |
|----------|------|-------------|
| `onFormSubmit(e)` | Installable trigger | Thin wrapper — runs `handleFormSubmit_(e)` inside a try/catch that routes any error to `notifyError_()`, so a failed submission surfaces instead of failing silently. Re-throws so the error still appears in the execution log. |
| `handleFormSubmit_(e)` | Internal | **Routes by response tab first:** submissions landing in `Termination Requests` go to `handleTerminationSubmit_(e)` (11 TerminationForm); any other tab except Form Responses 1 raises an error alert. Registration submissions then: clear old yellow highlight → highlight new row → check for duplicate company email → move duplicate to Archived Form Responses, or send vendor notification and add the company to TRACKER |
| `clearFormHighlights(formSheet)` | Internal | Scans all data rows in Form Responses 1 and removes yellow (`#FFFF00`) backgrounds only, leaving other cell colours untouched |
| `isEmailDuplicate(formSheet, email, currentRowNum, companyEmailCol)` | Internal | Returns `true` if the submitted company email (the "Company Email" column) already exists in any prior row of Form Responses 1 (case-insensitive). Skips the header row and the current new row. |
| `moveToArchivedFormResponses(formSheet, rowNum, rowData)` | Internal | Appends the full row to the **Archived Form Responses** sheet (same column structure — direct copy), then deletes the row from Form Responses 1 to keep it clean. Creates the archive sheet automatically if it does not exist. |
| `sendNewSignupVendorEmail(companyName, email, worqLocation, timestamp)` | Internal | Sends an HTML new-signup notification to the AstriCloud vendor. **To:** `CONFIG.VENDOR_EMAIL`. **CC:** `CONFIG.VENDOR_CC` + outlet email from `getLocationEmail()` (appended if found). **Subject:** `New Virtual Landline Signup Request - {Company Name}`. **ReplyTo:** `it@worq.space`. |
| `setupFormSubmitTrigger()` | Manual (editor) | Creates an installable `onFormSubmit` trigger for the spreadsheet. Removes any existing trigger with the same handler first (idempotent). |
| `removeFormSubmitTrigger()` | Manual (editor) | Removes all installable `onFormSubmit` triggers pointing to `onFormSubmit`. |

**Reading registration answers:** columns are found by header name (`CONFIG.FORM_HEADERS`: Timestamp, Email Address, Company Name, WORQ Location, Company Email), so questions can be added or reordered in the Registration form. Renaming one of those five questions changes its header — update `CONFIG.FORM_HEADERS` to match, or submissions raise an error alert naming the missing header.

**Duplicate check logic:**
- Company Email (found by header via `getFormCols_()` / `CONFIG.FORM_HEADERS`) is normalised with `.toLowerCase().trim()` — the submitter email (Col B) is not used, since one submitter may register several companies
- All rows in Form Responses 1 are scanned except the header (row 1) and the current new row
- If any prior row has the same company email → duplicate → row is moved to Archived Form Responses; no vendor email is sent

**Yellow highlight logic:**
- On every form submit: all yellow (`#FFFF00`) backgrounds are cleared first, then the new submission row is highlighted yellow
- Ensures only one row is ever highlighted at a time

**Vendor email CC:**
- Base: `CONFIG.VENDOR_CC` (full AstriCloud + WORQ recipient list)
- The outlet email from the Addresses sheet is appended if the submitted WORQ Location matches a row in col A

> **Trigger setup**: Run `setupFormSubmitTrigger()` once from the Apps Script editor (or uncomment its menu item) to install the trigger. Verify in Apps Script > Triggers that an `onFormSubmit` trigger pointing to `onFormSubmit` is present. The same trigger serves both the Registration Form and the Termination Request Form. A submission landing in any other tab (e.g. an un-renamed "Form Responses 2") raises an error alert to it@worq.space rather than being ignored.

---

### 11 TerminationForm.gs — Client Termination Requests
Lets clients tell us they won't renew. Every submission emails it@worq.space (`TERMINATION_NOTIFY_EMAIL`) with the outlet CC'd.

- **Verified** (pilot number + registered email match one TRACKER row): terminated **immediately**, the same way [04] Sync does it — col F → `Terminated`, contract-end month → `terminate`, client termination confirmation and AstriCloud email (with reason) sent at once. Reminders stop, and a later Sync skips the row, so nobody is emailed twice.
- **NEEDS REVIEW** (anything else): nothing changes and nothing goes to the client or AstriCloud. After IT confirms, set col F to `Not Renewing` and run [04] Sync, which sends both emails and updates the request's Processing Status to `Terminated via [04] Sync (approved by Ops) — …` (red highlight cleared unless an email failed).

Terminations always take effect at contract end.

| Function | Type | Description |
|----------|------|-------------|
| `createTerminationForm()` | Manual (editor), once per sheet | Creates the form (Company Name, Pilot Number, Registered Company Email, Reason, Acknowledgement), links it, renames its tab to `Termination Requests`, seeds `TERMINATION_NOTIFY_EMAIL`. No-op if the tab exists. If a form was already created (script property `TERMINATION_FORM_ID`) but its tab wasn't renamed, re-running renames that tab instead of creating a second form. Done on production 14 Nov 2026 (form owned by the department account). |
| `handleTerminationSubmit_(e)` | Internal (via `onFormSubmit`) | Matches the request. When verified: adds a cell note, calls `terminateRow_()` (05 RenewalSync — shared with Sync) and `sendVendorNotificationEmail()`. Writes status columns G–J (`Terminated — …`; rows with a FAILED email are highlighted red), emails Ops. A request with no Contract End Date is flagged `NEEDS REVIEW`. If col F is already `Renew` / `Renewed` it changes nothing and flags `NEEDS REVIEW` (a renewal is never undone automatically). If the Ops email fails, it sends an error alert instead of throwing, so a retry can't overwrite the recorded result. |
| `matchTerminationRequest_(data, req)` | Internal, pure | Auto-approves only when the pilot number matches **exactly one** TRACKER row **and** the email equals one of the addresses in that row's col D (the cell may list several, separated by commas). Otherwise returns a `NEEDS REVIEW …` status and changes nothing. |
| `getTerminationReasons_()` | Internal | `{normalisedPilot: {reason, at}}` from verified rows, plus `NEEDS REVIEW` rows whose pilot number matched a TRACKER company (Ops approves those by setting `Not Renewing` by hand). Rows with no matched company are skipped. When a pilot number has several requests, the one with the newest **Timestamp** wins — not the last row — so sorting the tab can't change the result. |
| `terminationReasonFor_(reasons, pilot, contractEnd)` | Internal | Used by `syncRenewals()` for the AstriCloud email's Reason column. Returns the reason only if it was submitted within the current contract cycle (the 12 months ending on `contractEnd`), so a reason from an earlier cycle is never reused. |
| `markReviewedRequestsTerminated_(terminated, vendorSent)` | Internal | Called by `syncRenewals()` after the AstriCloud email. For each company Sync terminated, rewrites G–J on its `NEEDS REVIEW` requests (matched company, submitted this contract cycle) to `Terminated via [04] Sync (approved by Ops) — …` with the email outcome, and clears the red highlight unless an email failed. Other rows are untouched. Errors are alerted, never thrown, since TRACKER and emails are already done. |
| `sendTerminationRequestOpsEmail_()` | Internal | To `TERMINATION_NOTIFY_EMAIL`, CC outlet (`getLocationEmail()`), sender name **AstriCloud Tracker**. Always shows the **submitted** pilot number and email; company, location and contract end come from the matched TRACKER row. When the submitted company name or email differs from TRACKER, the TRACKER value is shown next to it in red (`form says:` / `registered:`). **Reply-To is the registered TRACKER email** (or it@worq.space if none matched), never the email typed on the form, which is unverified. |
| `normPilot_(v)` / `normEmail_(v)` | Internal | Digits only, leading 0s and `60` country code stripped / trimmed lowercase. |

**Why pilot + email:** pilot numbers are public phone numbers, so the registered email is the proof the request is genuine.

### 12 TestMode.gs — Safe testing on copies
| Function | Description |
|----------|-------------|
| `sendMail_(options)` | Drop-in for `MailApp.sendEmail(options)` (all sends in 01/04/10/11 use it). If Config `TEST_EMAIL_OVERRIDE` is set, sends only to that address, drops CC/BCC, sets Reply-To to the override (so a tester's reply never reaches the client), prefixes `[TEST]` and adds a banner listing the original recipients. Otherwise sends unchanged — **but only on the production spreadsheet** (`CONFIG.PRODUCTION_SPREADSHEET_ID`). On any copy without `TEST_EMAIL_OVERRIDE` (Config tab missing/renamed, key misspelled or blank), client/AstriCloud email is blocked with an error. |
| `getTestEmailOverride_()` | Reads the Config key once per execution (cached); also drives the `🧪 TEST MODE ON` / `⚠️ LIVE MODE` line in the [04] Sync preview. **Fails closed:** if Config can't be read, the error propagates and client/AstriCloud mail is not sent (no silent fallback to live recipients). |
| `sendMail_(options, { internal: true })` | Used by `notifyError_()` and the monthly reminder summary (IT-only, to it@worq.space, no CC). If Config can't be read, these are still sent as-is with a `[CONFIG UNREADABLE]` subject prefix, so the failure is never silent. |

---

## Automation & Reliability

### Installed triggers

| Trigger | Handler | Schedule | Installed by |
|---------|---------|----------|--------------|
| Time-based (CLOCK) | `monthlyRenewalReminders` | **1st of every month, ~8 AM** | `setupAutoReminderTrigger()` |
| On form submit | `onFormSubmit` | On each new form response | `setupFormSubmitTrigger()` |

Both setup functions are **idempotent** — they remove any existing trigger with the same handler before creating a new one, so they can't double-fire. `setupAutoReminderTrigger()` also cleans up the legacy daily `checkAndSendReminders` trigger it replaced.

> Everything else (`syncRenewals`, `archiveTerminated`, …) is **manual by design**. Those mutate contracts or archive customers based on admin-entered decisions, so they keep a human gate.

### Failure alerting

Time-based and form triggers run unattended — without alerting, a failure is invisible until someone notices a customer never got an email. Both automated entry points are wrapped:

| Entry point | On error |
|-------------|----------|
| `monthlyRenewalReminders()` | `notifyError_('monthlyRenewalReminders', e)` → alert email, then re-throws |
| `onFormSubmit(e)` | `notifyError_('onFormSubmit', e)` → alert email, then re-throws |

`notifyError_()` emails `CONFIG.ALERT_EMAIL` (`it@worq.space`) with the function name, timestamp, error message, and stack trace. Errors are re-thrown so they still land in the Apps Script execution log.

The monthly run additionally emails a **success summary** (`sendReminderRunSummary_()`) listing every company reminded and its new stage — so a quiet month is distinguishable from a broken job.

### Trigger health

Run **`checkTriggerHealth()`** from the Apps Script editor periodically. It lists the installed triggers and warns if either expected trigger is missing.

> **Why this matters:** triggers can be silently dropped by a script copy, an owner change, or a manual deletion — with no warning. A missing `monthlyRenewalReminders` means **no renewal reminders go out at all**; a missing `onFormSubmit` means **new signups never reach the vendor and termination requests are never processed**. This check is the only thing that surfaces either condition.

> Production triggers are owned by the **IT department account**. Run `checkTriggerHealth()` as that account; after any push that adds a Google permission (e.g. the Forms scope added in Nov 2026), that account must run it once to re-authorize, or the triggers fail.

### Known gaps

- **Email typos fail silently.** `MailApp.sendEmail` does not throw on a syntactically valid but wrong address (e.g. a misspelled recipient in `VENDOR_CC`) — the mail is sent to the valid recipients and the bounce returns to the sending account, not the script. Blank values are safe (they fall back to `CONFIG`); only outright malformed strings throw. The **Config** sheet is protected to limit who can introduce a typo, but an authorized editor can still make one.
- **No auto-termination.** Deliberate — see the reminder section.

---

## Data Flow Diagram

```
Google Form
    |
    v
[Form Responses 1]  ←── onFormSubmit() fires automatically on each submission
    |   |                 1. Clears old yellow highlight
    |   |                 2. Highlights new row yellow
    |   |                 3. Checks email for duplicates in prior rows
    |   |
    |   |── duplicate email?
    |   |       YES → move row to [Archived Form Responses] (no vendor email)
    |   |       NO  → sendNewSignupVendorEmail() to AstriCloud
    |   |                 (CC: VENDOR_CC + outlet email)
    |   |             → addRegistrationToTracker_() adds the company to TRACKER
    |
    | copyNewEntriesToTracker()  (manual catch-up, [01] menu)
    | (both skip companies already in TRACKER or ARCHIVED)
    v
[TRACKER]
    |--- onPilotNumberEdit()  ← pilot number entry triggers auto-population
    |
    |--- monthlyRenewalReminders()  ← AUTOMATIC, 1st of every month (~8 AM)
    |       |   escalates each awaiting-reply customer by months-to-expiry:
    |       |     3 months → "1st Reminder Sent"   (countdown email)
    |       |     2 months → "2nd Reminder Sent"   (countdown email)
    |       |     1 month  → "3rd Reminder Sent"   (countdown email)
    |       |     0 months → "Last Reminder Sent"  (FINAL NOTICE email)
    |       └── emails a run summary to it@worq.space
    |           (errors → notifyError_() alerts it@worq.space)
    |
    |    Admin updates col F: "Renew" or "Not Renewing"
    |    (no auto-termination — stragglers stay at "Last Reminder Sent")
    |
    |--- syncRenewals()
    |       |── Renew      → extend contract, populate months, col F → "Renewed", send confirmation email
    |       └── Not Renewing → mark month as "terminate", col F → "Terminated", send termination email
    |
    |--- archiveTerminated() ──→ [ARCHIVED]
    |       (manual step after syncRenewals sets "Terminated")
    |                               |
    |                               | showRestoreArchivedDialog()
    |                               | (last-minute renewal — company decides to renew after lapse)
    |                               |
    |◄──────────────────────────────┘
    |    restoreArchivedCompanies() moves row back, re-sorts TRACKER
    |    Admin then updates col F and runs syncRenewals() to extend contract
    |
    |--- sortByContractStartDate() → re-sorts TRACKER rows oldest → newest
    |
    |--- highlightCurrentMonth() → highlights current month column in cyan
    |
    |--- backfillMissingPaidStatus() → fills historical rows with no monthly data
```

---

## Renewal Status Values (TRACKER col F)

| Value | Set by | Meaning |
|-------|--------|---------|
| *(empty)* | — | New entry, no action needed yet |
| `1st Reminder Sent` | Monthly reminder job | Reminder sent at 3 months to expiry — awaiting customer reply |
| `2nd Reminder Sent` | Monthly reminder job | Reminder sent at 2 months to expiry — awaiting customer reply |
| `3rd Reminder Sent` | Monthly reminder job | Reminder sent at 1 month to expiry — awaiting customer reply |
| `Last Reminder Sent` | Monthly reminder job | Final notice sent in the expiry month — awaiting customer reply |
| `Renew` | Admin (manual) | Customer confirmed renewal |
| `Renewed` | `syncRenewals()` | Contract extended, months populated. Auto-cleared to blank by the monthly job once the contract is > 3 months from expiry. |
| `Not Renewing` | Admin (manual) | Customer confirmed termination |
| `Terminated` | `syncRenewals()` | Termination processed, ready to archive |

> The four reminder stages all mean *"awaiting customer reply"* — they're a record of how far the escalation has gone. Only `Renew` and `Not Renewing` (set by the admin) move a company out of the reminder ladder and into `syncRenewals()`. A company sitting at `Last Reminder Sent` past its end date is a **lapsed contract** and appears in **Find Lapsed Contracts**.
>
> `Pending` is the **legacy** value from the pre-escalation system and is no longer used or valid. Run `migrateReminderStages()` to convert any remaining `Pending` rows.

## Monthly Status Values (TRACKER col I onwards)

| Value | Meaning |
|-------|---------|
| `paid` | Customer has paid for this month |
| `renew` | First month of a renewal cycle |
| `terminate` | Customer is terminating (triggers archival) |
| `not proceed` | Customer decided not to proceed |

---

## clasp Setup

Files are synced to Google Apps Script via [clasp](https://github.com/google/clasp).

```bash
# Push local changes to Apps Script
clasp push --force

# Pull latest from Apps Script
clasp pull
```

**Requirements:**
1. Apps Script API must be enabled at [script.google.com/home/usersettings](https://script.google.com/home/usersettings)
2. Run `clasp login` once to authenticate

`.claspignore` excludes: `.clasp.json`, `.claspignore`, `*.md`, `*.claude`, `*.js`

> **Note:** `clasp pull` downloads files with a `.js` extension, creating duplicates alongside the `.gs` files. To avoid this, always make changes locally in `.gs` files and use `clasp push --force` to sync up. If you do run `clasp pull`, manually copy the content from the `.js` files into the corresponding `.gs` files and delete the `.js` files. The `*.js` entry in `.claspignore` prevents any `.js` files from being accidentally pushed back.
