# PROJECT_SPEC.md

# Data Management Project — Sale + Meeting + Task System
## Live Google Sheets / Apps Script CRM-Operations Platform
## Goal: Stabilize current production system and evolve safely into a Web App

---

## 1. Project Overview

This project is a live operational system built on:

- Google Sheets
- Google Apps Script
- Google Forms
- Dashboard / reporting for management

It currently supports three main operational domains:

1. **Sales**
2. **Meetings**
3. **Tasks**

The system is already in production with real data and dashboard dependencies.

### Critical rule
This project must **not** be redesigned from scratch.

The next development phase must:
- preserve current core IDs
- preserve dashboard-linked sheets
- preserve current data model
- stabilize live flows
- gradually evolve into a scalable Web App for PIC/staff usage

---

## 2. Core Principles

### Must preserve
- Current source sheets
- Current master sheets
- Existing ID formats
- Existing dashboard-linked outputs
- Existing live data
- Existing operational logic where stable

### Must improve
- Trigger safety
- Header tolerance / input robustness
- Contact sync reliability
- Report PDF retry handling
- Aggregate layer stability
- Preparation for Web App architecture

### Must avoid
- Breaking current dashboards
- Renaming current source sheets
- Changing ID formats
- Rebuilding from scratch without migration
- High-risk destructive rewrites on live masters

---

## 3. Core Sheets

## 3.1 Customer / Contact / Aggregate

### CUSTOMER
Customer/company master sheet.

Purpose:
- canonical customer/company master
- stores customer identity and company-level fields
- used for customer resolution and dashboard linkage

### CONTACT
Contact master sheet.

Purpose:
- stores contact/person-level records
- one customer can have multiple contacts
- primary contact logic is important

### IMPORT_CONTACT_QUEUE
Staging queue for contacts coming from meeting flow.

Purpose:
- temporary input queue
- should not be treated as master
- CONTACT is the actual master

### CUSTOMER_360
Aggregate customer view.

Purpose:
- convenience view for lookup/dashboard
- may aggregate data from:
  - CUSTOMER
  - CONTACT
  - SALE CLEAN
  - MEETING RECORD

Important:
- CUSTOMER_360 is **not** source of truth
- it should be safe to rebuild
- it should not destabilize form-submit triggers

### CUSTOMER_LOOKUP
Lookup helper sheet.

Purpose:
- customer search / profile display
- operational lookup support
- future UI logic reference for Web App

---

## 3.2 Sales

### SALE WEEKLY INPUT
Raw Google Form response sheet for sales.

This is the sale raw input source.

### SALE CLEAN
Normalized / cleaned sales fact sheet.

This is the main processed sales dataset used by dashboards and downstream logic.

### SALE_MONTHLY_VS_TARGET
Sales reporting / dashboard sheet.

---

## 3.3 Meetings

### MEETING RECORD
Raw Google Form response sheet for meetings.

This is the meeting raw input source.

### MEETING_MONTHLY_VS_TARGET
Meeting reporting / dashboard sheet.

### Report outputs
Meeting reporting currently creates:
- a copied spreadsheet report from template
- a PDF export (when quota allows)

---

## 3.4 Tasks

Current task-related sheets include:

- TASK_LIST_STANDARD
- TASK_DASHBOARD_SOURCE
- TASK_PROGRESS_LOG
- TASK_WORKLOAD_DAILY
- WEEKLY_KPI_PIC
- WEEKLY_KPI_TEAM

Task logic already exists in the broader Data Management project and must be considered in future architecture.

---

## 4. Core IDs

These formats must remain unchanged.

### CUSTOMER_ID
Format:
`CUS-2026-######`

### SALE_ID
Format:
`SAL-2026-######`

### CONTACT_ID
Format:
`CON-2026-######`

---

## 5. Customer Resolution Logic

Customer resolution must remain backward-compatible.

Preferred matching priority:

1. CUSTOMER_ID
2. TAX_CODE exact
3. TAX_CODE loose
4. COMPANY_NAME + LOCATION

### TAX_CODE rules
- TAX_CODE is critical
- TAX_CODE must remain text
- leading zeroes must be preserved
- never allow Sheets numeric auto-conversion to destroy tax code integrity

---

## 6. Current Sales Flow

## 6.1 Raw input
Sales form submits into:

`SALE WEEKLY INPUT`

## 6.2 Trigger
Installed trigger:
- `onSaleFormSubmit`
- Source: Spreadsheet
- Event type: On form submit

## 6.3 Current expected flow
When a sale form row is submitted:

1. Read the new row from `SALE WEEKLY INPUT`
2. Normalize raw values
3. Resolve or create `CUSTOMER_ID`
4. Append normalized row into `SALE CLEAN`
5. Generate `SALE_ID`
6. Mark row as synced / operationally usable

## 6.4 Known live issues
### Header drift
A user accidentally renamed:
- `COMPANY NAME` → `EMART`

Old code depended on exact header matching, which caused sale sync problems.

### Append instability
`SALE CLEAN` append behavior became unstable due to unsafe dependence on sheet lastRow behavior.

### Cleanup instability
Sale cleanup / rebuild helpers could fail if row deletion was too aggressive.

### Silent skips
Trigger logs may show "Completed" even when a business row was skipped.

## 6.5 Required stable behavior
- Accept `EMART` as alias for `COMPANY NAME`
- Append after the last real data row in column A
- Avoid unsafe `appendRow()` dependence
- Rebuild `SALE CLEAN` safely
- Keep current sale-to-customer linkage model intact

---

## 7. Current Meeting Flow

## 7.1 Raw input
Meeting form submits into:

`MEETING RECORD`

## 7.2 Triggers
Installed triggers:
- `ON_FORM_SUBMIT_INCREMENTAL`
- `onMeetingReportSubmit`

Both are currently spreadsheet form-submit triggers.

## 7.3 Expected current flow
### A. Incremental meeting sync
When a meeting row is submitted:
1. Resolve `CUSTOMER_ID`
2. Update `CUSTOMER`
3. Write contact staging data into `IMPORT_CONTACT_QUEUE`
4. Process contact queue into `CONTACT`
5. Optionally refresh downstream aggregate

### B. Meeting report generation
When a meeting row is submitted:
1. Build a report sheet from template
2. Attempt PDF export
3. Write report URL / status back to meeting row

## 7.4 Known live issues
### Missing ContactMaster helper
Live `ContactMaster.gs` drifted and missed `ensureContactMasterSheet_`, causing failures.

### Missing sheet guard
`onMeetingReportSubmit` previously lacked a strict sheet guard, which allowed Sale submits to trigger meeting-report logic incorrectly.

### PDF export quota
Meeting PDF export can fail due to:
- bandwidth quota exceeded
- temporary export errors

In these cases:
- report sheet may still be created
- PDF may fail
- URL/status may be incomplete or wrong

### Link statuses observed
Meeting records may contain statuses such as:
- `LINKED`
- `MEETING_NO_CUSTOMER`
- `PDF_PENDING`
- `ERROR`

## 7.5 Required stable behavior
- `ON_FORM_SUBMIT_INCREMENTAL` must only process `MEETING RECORD`
- `onMeetingReportSubmit` must only process `MEETING RECORD`
- PDF export must retry safely
- If PDF still fails, keep the sheet report and mark `PDF_PENDING`
- CONTACT remains master; queue remains staging only

---

## 8. Current Task Flow

Task logic is part of the broader Data Management project and must be included in future architecture.

## 8.1 Current known task structure
- `TASK_LIST_STANDARD`
- `TASK_DASHBOARD_SOURCE`
- `TASK_PROGRESS_LOG`
- `TASK_WORKLOAD_DAILY`
- `WEEKLY_KPI_PIC`
- `WEEKLY_KPI_TEAM`

## 8.2 Current task rules
- `PROGRESS_PCT` is standardized on a 0–100 scale
- `DONE = 100`
- `PLANNED = 0`
- `IN_PROGRESS` should reflect actual logged progress
- workload and KPI calculations must remain dashboard-compatible

## 8.3 Future task goals
- Task creation/editing via Web App
- Task progress logging via Web App
- PIC workload tracking
- Weekly KPI support
- Maintain compatibility with current dashboard model

---

## 9. Current Code Files

Live code files currently include:

- `Code.gs`
- `SalesSync.gs`
- `OnFormSubmit.gs`
- `ReportCode.gs`
- `ContactMaster.gs`
- `CustomerResolver.gs`
- `Customer360.gs`
- `CustomerLookup.gs`
- `Debug.gs`

Treat these as the live baseline.

---

## 10. Stability Assessment

## 10.1 What is still stable
- Core source sheets still exist
- Core ID formats exist
- Sales and Meeting raw data still enter source sheets
- CUSTOMER / CONTACT / SALE CLEAN / MEETING RECORD model still exists
- Dashboard-linked outputs still exist
- The system is not fully broken at the data-core level

## 10.2 What is unstable
- Trigger safety
- Header drift tolerance
- Contact queue/master sync reliability
- PDF export stability
- Aggregate timing / trigger side effects
- Manual sheet edits remain a major operational risk

---

## 11. Root Causes Identified

### Sales root causes
1. Exact header dependency caused failure after manual rename to `EMART`
2. Unsafe append logic caused last-row problems
3. Cleanup helpers could over-delete or fail

### Meeting root causes
1. `ContactMaster.gs` version drift caused missing helper functions
2. `onMeetingReportSubmit` lacked proper sheet guard
3. PDF export quota failures were not handled gracefully

### Aggregate root causes
1. `CUSTOMER_360` is useful but should not make form-submit triggers heavy or fragile

---

## 12. Immediate Technical Objective

Before expanding features, stabilize the current live system.

### Priority files to refactor first
Only these high-risk files should be refactored first:

- `SalesSync.gs`
- `ContactMaster.gs`
- `ReportCode.gs`

### Files to preserve for now
Do not redesign first:
- `Code.gs`
- `OnFormSubmit.gs`
- `CustomerResolver.gs`
- `Customer360.gs`
- `CustomerLookup.gs`
- `Debug.gs`

---

## 13. Phase Plan

## Phase 1 — Stabilization
Refactor the operationally risky files:

### `SalesSync.gs`
Requirements:
- tolerate header alias `EMART` for `COMPANY NAME`
- append safely using last real data row
- rebuild safely
- avoid unsafe destructive cleanup
- preserve current customer resolution logic

### `ContactMaster.gs`
Requirements:
- restore `ensureContactMasterSheet_`
- restore `ensureContactInputSheet_`
- stabilize queue-to-master processing
- keep CONTACT as master
- preserve primary contact logic carefully

### `ReportCode.gs`
Requirements:
- add strict sheet guard
- only process `MEETING RECORD`
- add PDF export retry
- mark `PDF_PENDING` on quota failure instead of hard failure

---

## Phase 2 — Service Layer
Create a scalable service layer for future Web App:

- `CustomerService.gs`
- `ContactService.gs`
- `SaleService.gs`
- `MeetingService.gs`
- `ReportService.gs`
- `TaskService.gs`
- `AggregateService.gs`

### Service responsibilities
#### Customer
- createCustomer
- updateCustomer
- searchCustomer
- getCustomerById

#### Contact
- createContact
- updateContact
- setPrimaryContact
- listContactsByCustomer

#### Sale
- createSale
- rebuildSaleClean
- syncSaleRawRow
- listSalesByCustomer

#### Meeting
- createMeeting
- buildMeetingReport
- retryMeetingPdf
- listMeetingsByCustomer

#### Task
- createTask
- updateTask
- logTaskProgress
- computeTaskWorkload
- computeWeeklyKPI

#### Aggregate
- refreshCustomer360
- getCustomerProfile

---

## Phase 3 — Web App
Build a scalable Web App for PIC/staff to operate directly without manual sheet editing.

## Web App goals
### Authentication / access
- Google account-based access
- role separation if needed

### Customer module
- customer list
- customer detail
- create/edit customer
- contact tab
- sales tab
- meetings tab

### Sale module
- direct sale entry via Web App
- validation before write
- customer resolution / creation
- safe sync to current backend sheets

### Meeting module
- direct meeting entry via Web App
- contact handling
- report generation
- PDF retry support

### Task module
- task creation/editing
- progress logging
- workload tracking
- KPI view

### Admin module
- rerun pending PDF
- process contact queue
- refresh aggregates
- rebuild clean sheets safely

---

## 14. Non-Negotiable Preservation Rules

Do NOT break:
- `CUSTOMER_ID` format
- `SALE_ID` format
- `CONTACT_ID` format
- dashboard-linked sheet structures
- current source sheet names
- live production data
- current customer matching principles

Do NOT:
- redesign from scratch
- force destructive rebuilds on masters
- depend on users manually maintaining exact raw headers forever

---

## 15. Delivery Expectations for Codex

When continuing this project:

1. Read current live files first
2. Explain what is broken and why
3. Propose the safest path
4. Output updated files in full
5. Keep changes backward-compatible
6. Include deployment notes
7. Include rollback notes
8. Avoid unnecessary clarifying questions unless a required file is missing

---

## 16. Practical Note on Current Input Files

The current code files may be stored as `.txt` files even though they contain Google Apps Script code.

Treat them as source files.

Examples:
- `SalesSync.gs.txt` should be treated as `SalesSync.gs`
- `ReportCode.gs.txt` should be treated as `ReportCode.gs`

---

## 17. Final Objective

The final objective is to transform the current live Google Sheets / Apps Script system into a robust, scalable Web App-backed operational platform while preserving:

- current live data
- dashboard compatibility
- customer linkage
- Sale + Meeting + Task operational logic
- safe production continuity
