# Otipaymsowin Reintegration Centre — Data Collection System
## Phase 1 Planning Proposal

**Prepared for:** Madeleine, Native Counselling Services of Alberta  
**Program:** Otipaymsowin Reintegration Centre  
**Date:** June 23, 2026  
**Contractor deliverable:** Phase 1 — Planning (due June 24, 2026)

---

## 1. Executive Summary

This proposal outlines a data collection system that automates the referral-to-case-management workflow for the Otipaymsowin Reintegration Centre while remaining **visually intuitive** for staff and **simple to run** day to day.

The system is built around three connected views that mirror how the program already works on paper:

| View | Primary user | Purpose |
|------|--------------|---------|
| **Referral Queue** | Admin Assistant → Support Workers | Track incoming referrals, assign workers, schedule intake |
| **Participant Record** | Support Workers | Living intake file, updated at every meeting |
| **Report Back** | Support Workers → Referring agencies | Summarized, shareable update for Parole/Probation/Community programs |

**Recommended platform:** Six options in `PHASE-1-IMPLEMENTATION-PLAN.html` — **A** Power Apps + Automate (recommended), **B** Automate + SharePoint lists, **C** Excel + Automate, **D** Excel only, **E** custom web app; plus not-recommended (macros, scripts-only).

---

## 2. Current Workflow (As-Is)

```mermaid
flowchart TD
    A[Referral + agreement emailed to<br/>OtipaymsowinReintegration@ncsa.ca] --> B[Admin Assistant reads email / attachment]
    B --> C[Manually creates participant file]
    C --> D[Manually enters data into spreadsheet]
    D --> E[Relays referral info to Support Workers]
    E --> F[Support Worker reviews spreadsheet]
    F --> G[Schedules intake appointment]
    G --> H[Meets participant — completes Intake Form]
    H --> I[Updates participant info at each subsequent meeting]
    I --> J[When requested: prepares Report Back for referrer]
```

**Pain points this system addresses:**

- Duplicate data entry between referral form and intake form
- No single source of truth for participant status
- Referral queue visibility is unclear (who is assigned, who is waiting)
- Report Back is assembled manually from scattered notes
- Sensitive fields (SIN, health care, criminal history) need controlled access

---

## 3. Proposed Workflow (To-Be)

```mermaid
flowchart TD
    A[Referral email arrives] --> B{Automation: flag new referral<br/>+ save attachment to folder}
    B --> C[Admin Assistant opens Referral Queue tab]
    C --> D[Enters / confirms referral fields<br/>Status → New Referral]
    D --> E[Assign Support Worker<br/>Status → Assigned]
    E --> F[Support Worker opens Participant Record<br/>Status → Intake Scheduled]
    F --> G[Intake meeting — fill Intake tab<br/>Status → Active]
    G --> H[Each meeting — add Meeting Notes row<br/>update domain priorities]
    H --> I{Referrer requests update?}
    I -->|Yes| J[Generate Report Back from current record]
    I -->|No| H
    J --> K[Export / send to referring officer]
```

**Design principle:** One participant = one row in the master registry, linked to detailed intake data and meeting history. Staff never re-type applicant name, referrer contact, or release status.

---

## 4. System Layout

### 4.1 Workbook Structure (5 tabs)

```
📁 Otipaymsowin-Data-System.xlsx
├── 🏠 Dashboard          ← landing page; counts, filters, quick actions
├── 📥 Referral Queue     ← Admin + Support Worker view of incoming referrals
├── 👤 Participants       ← master registry (one row per participant)
├── 📋 Intake Record      ← detailed per-domain assessment (linked by Participant ID)
├── 📝 Meeting Log        ← timestamped notes from each contact
└── 📤 Report Back        ← pre-filled summary for referring agencies
```

### 4.2 Tab: Dashboard

Visual landing page for all roles. No data entry — navigation and status at a glance.

| Widget | Content |
|--------|---------|
| New referrals (unassigned) | Count + link to filtered Referral Queue |
| Intakes scheduled this week | List with date, worker, participant name |
| Active participants | Total count |
| Report backs pending | Referrals flagged "update requested" |
| Quick actions | "Add referral manually" · "Open participant" · "Create report back" |

Color-coded status chips: **New** (blue) · **Assigned** (yellow) · **Intake Scheduled** (orange) · **Active** (green) · **Closed** (gray)

### 4.3 Tab: Referral Queue

What Support Workers review to set up appointments. One row per incoming referral.

**Columns (admin enters from email/form):**

| Column | Source | Notes |
|--------|--------|-------|
| Referral ID | Auto-generated | e.g. `ORC-2026-0042` |
| Date Received | Auto / manual | Email arrival date |
| Status | Dropdown | New → Assigned → Intake Scheduled → Active → Closed → Declined |
| Assigned Worker | Dropdown | Staff list (configurable) |
| Intake Date | Date | Scheduled appointment |
| Legal First Name | Referral Form | |
| Legal Last Name | Referral Form | |
| Preferred Name | Referral Form | |
| Primary Phone | Referral Form | |
| Email | Referral Form | |
| Release Status | Referral Form | Day Parole / Full Parole / Other |
| Release Date | Referral Form | |
| WEB Date | Referral Form | Warrant expiry — eligibility check |
| Priority Services (summary) | Referral Form | Multi-select tags: Housing, Income, Employment, etc. |
| Referrer Name | Referral Form | Parole/Probation/Program Worker |
| Referrer Phone | Referral Form | |
| Referrer Email | Referral Form | |
| Referrer Preferred Contact | Referral Form | Phone / Email |
| Release Conditions (summary) | Referral Form | Free text — impacts service planning |
| Ongoing Court Dates | Referral Form | Yes/No + notes |
| Client Charges/Conditions | Referral Form | Free text — referral screening |
| Attachment Link | Auto / manual | Link to saved PDF/DOCX in SharePoint folder |
| Admin Notes | Manual | Internal only |

**Hidden/detail columns** (collapsed by default, expand for full record): middle name, pronouns, marital status, DOB, birthplace, Alberta Health Care, SIN, Treaty #, FPS/ORCA, full address, emergency contacts, signatures, disclosure acknowledgment.

> Sensitive identifiers (SIN, health care number) are stored in hidden columns with sheet protection — visible only to authorized roles.

### 4.4 Tab: Participants (Master Registry)

Created automatically when a referral moves to **Assigned**. Carries forward all referral data; becomes the permanent participant record.

Additional fields added at intake and updated over time:

| Field group | Fields |
|-------------|--------|
| Program status | Enrollment date · Expected end date · Closure date · Closure reason |
| Incarceration history | Activities while incarcerated (from Intake Form) |
| Current worker | Assigned Support Worker |
| Last contact date | Auto from Meeting Log |
| Next appointment | Date |
| Report back requested | Yes/No · Date requested · Date sent |

### 4.5 Tab: Intake Record

Structured assessment aligned with `2026-06-01 New Intake Form.docx`. One **section per service domain**, repeated pattern for consistency.

**Domains (8 core + cultural + life skills):**

1. Safe Resource Connection / Housing  
2. Income  
3. Employment  
4. Basic Needs (food, clothing, personal care, birth control)  
5. Mental Health *(includes Suicide Check flag)*  
6. Physical Health  
7. Substance Use  
8. Education / Training  

**Per domain — same field pattern:**

| Field | Type | Options |
|-------|------|---------|
| Priority level | Single select | Urgent · Important but not Urgent · Not Important · Other |
| What have you tried? | Long text | |
| What has worked in the past? | Long text | |
| What obstacles/barriers? | Long text | |
| Safe resource connected | Yes/No + notes | |
| Last updated | Date | Auto on edit |
| Updated by | Text | Worker name |

**Cultural Connections** — multi-select interest checkboxes:
Circles with Elders/Knowledge Keepers · Cultural Teachings · Ceremonies (Sweat) · Indigenous Perspectives on Roles & Responsibilities · Cooking · Language Learning · Land Based Learnings · Inspirational Indigenous Presenters · ART

**Life Skills** — multi-select interest checkboxes:
Money Management · Budgeting · Cooking · Household Cleaning & Repair · Shopping · Personal Hygiene · Appearance · Mindfulness · Anxiety & Sensory Coping · Partner · Children · Family · Safety in Relationships · Safety Planning

**Layout recommendation:** Use Excel **grouped rows** or a **form-style sidebar** (via a simple companion HTML form or Power Apps, Phase 2) so workers see one domain at a time rather than 40+ columns across.

### 4.6 Tab: Meeting Log

Append-only log — one row per contact.

| Column | Description |
|--------|-------------|
| Participant ID | Link to registry |
| Meeting Date | |
| Worker | |
| Meeting Type | Intake · Follow-up · Check-in · Closure |
| Summary Notes | Free text |
| Domains Updated | Multi-select tags |
| Suicide Check Completed | Yes/No (required if Mental Health domain touched) |
| Next Steps | Free text |
| Next Appointment | Date |

This replaces scattered notes and feeds the Report Back tab.

### 4.7 Tab: Report Back

Pre-populated summary for referring agencies. Support Worker reviews, edits narrative fields, exports to PDF.

**Proposed fields** *(Report Back template not yet in repo — proposed from workflow)*:

| Section | Fields |
|---------|--------|
| Header | Participant name · Referral ID · Report date · Reporting worker · Referrer name/agency |
| Program engagement | Enrollment date · Number of contacts · Last contact date · Current status (Active/Closed) |
| Services addressed | Checklist of domains worked on since last report |
| Progress summary | Narrative — what has improved, goals met |
| Current priorities | Top 3 active domains with priority level |
| Referrals made | External services connected (housing, health, employment, etc.) |
| Barriers | Ongoing obstacles |
| Safety | Any safety concerns to note (general — no unnecessary detail) |
| Recommendations | Suggested next steps for referrer |
| Follow-up requested | Yes/No · Details |

**Export:** One-click "Print to PDF" from a formatted print area, branded with NCSA / Otipaymsowin header.

---

## 5. Complete Field Inventory

### 5.1 Referral Form → Referral Queue + Participants

| # | Field | Type | Required |
|---|-------|------|----------|
| 1 | Legal First Name | Text | Yes |
| 2 | Legal Last Name | Text | Yes |
| 3 | Middle Name | Text | No |
| 4 | Preferred Name | Text | No |
| 5 | Preferred Pronouns | Select: He/Him, She/Her, They/Them, Other | No |
| 6 | Marital Status | Select: Single, Married, Divorced, Common Law, Other | No |
| 7 | Date of Birth | Date | Yes |
| 8 | Birthplace | Text | No |
| 9 | Alberta Health Care # | Text (protected) | No |
| 10 | SIN | Text (protected) | No |
| 11 | Treaty # | Text | No |
| 12 | FPS/ORCA | Text | No |
| 13 | Release Status | Select: Day Parole, Full Parole, Other | Yes |
| 14 | Release Date | Date | Yes |
| 15 | WEB (Warrant Expiry) | Date | Yes |
| 16 | Release Conditions | Long text | No |
| 17 | Ongoing Court Dates | Yes/No + text | No |
| 18 | Priority: Housing | Checkbox | No |
| 19 | Priority: Income | Checkbox | No |
| 20 | Priority: Basic Needs | Checkbox | No |
| 21 | Priority: Employment | Checkbox | No |
| 22 | Priority: Education | Checkbox | No |
| 23 | Priority: Professional Training | Checkbox | No |
| 24 | Priority: Physical Health | Checkbox | No |
| 25 | Priority: Mental Health | Checkbox | No |
| 26 | Priority: Substance Use | Checkbox | No |
| 27 | Priority: Applications/ID Assistance | Checkbox | No |
| 28 | Interest: Cultural Connection (9 sub-items) | Checkboxes | No |
| 29 | Interest: Life Skills (6 sub-items) | Checkboxes | No |
| 30 | Street Address | Text | No |
| 31 | City | Text | No |
| 32 | Province | Text | No |
| 33 | Postal Code | Text | No |
| 34 | No Fixed Address | Checkbox | No |
| 35 | Primary Phone | Text | Yes |
| 36 | Email | Text | No |
| 37 | Preferred Contact Method | Select: Phone, Email | No |
| 38 | Emergency Contact 1 (name, relationship, phones, address) | Group | No |
| 39 | Emergency Contact 2 (name, relationship, phones, address) | Group | No |
| 40 | Client Charges/Court Orders/Conditions | Long text | No |
| 41 | Referrer Name | Text | Yes |
| 42 | Referrer Phone | Text | Yes |
| 43 | Referrer Email | Text | Yes |
| 44 | Referrer Preferred Contact | Select: Phone, Email | No |
| 45 | Date of Completion | Date | Yes |
| 46 | Completed By | Text | Yes |
| 47 | Applicant Signature | Attestation Yes/No | Yes |
| 48 | Disclosure Acknowledged | Checkbox | Yes |

### 5.2 Intake Form → Intake Record + Meeting Log

| # | Field | Type |
|---|-------|------|
| 1 | Activities while incarcerated | Long text |
| 2–9 | Per-domain block (×8 domains) | Priority + 3 text fields + safe resource |
| 10 | Cultural connection interests | Multi-select (9 options) |
| 11 | Life skills interests | Multi-select (14 options) |
| 12 | Healthy relationships — Partner/Children/Family/Other | Checkboxes + notes |
| 13 | Safety in Relationships / Safety Planning | Long text |
| 14 | Suicide Check (Mental Health) | Yes/No — flagged if Urgent |

---

## 6. Roles & Access

| Role | Dashboard | Referral Queue | Participants | Intake Record | Meeting Log | Report Back |
|------|-----------|----------------|--------------|---------------|-------------|-------------|
| Admin Assistant | View | **Create / Edit** | View | No access | No access | No access |
| Support Worker | View | View + assign self | **Edit** | **Edit** | **Create / Edit** | **Create / Export** |
| Supervisor (Madeleine) | View | View all | View all | View all | View all | View all |
| Sensitive fields (SIN, health #) | — | Admin + Supervisor only | Admin + Supervisor only | — | — | — |

Sheet protection and SharePoint folder permissions enforce this. Referring agencies never access the workbook — they receive PDF Report Backs only.

---

## 7. Automation Plan (Phase 2)

| Trigger | Action | Time saved |
|---------|--------|------------|
| Email arrives at `OtipaymsowinReintegration@ncsa.ca` | Save attachment to SharePoint `/Referrals/YYYY/` · Add row to Referral Queue with status **New** · Notify Admin Assistant | ~10 min/referral |
| Referral status → **Assigned** | Create Participant Record row · Copy referral fields · Notify assigned worker | ~5 min/referral |
| Meeting Log entry added | Update "Last Contact Date" on Participant · Refresh Dashboard counts | Manual tracking eliminated |
| Report Back tab opened | Pre-fill from Participant + Intake + recent Meeting Log | ~20 min/report |

**Manual steps that remain intentional** (human judgment required):
- Admin verifies email data before marking referral complete
- Worker conducts intake conversation and enters priority assessments
- Worker writes progress narrative on Report Back before sending

---

## 8. Visual Design Principles

1. **Status colors everywhere** — staff instantly see where each referral sits  
2. **One participant, one ID** — searchable from any tab  
3. **Collapsed detail** — queue view shows 15 columns; full record expands on click  
4. **Dropdowns over free text** — pronouns, status, priority levels, domains  
5. **Required field highlighting** — empty required cells turn light red  
6. **Print-ready Report Back** — formatted area matches a professional letter layout  
7. **No training manual needed** — Dashboard labels say what to do next ("3 new referrals — click to assign")

Optional Phase 2 enhancement: a lightweight **web form** (or Power Apps canvas app) for Support Workers to complete intake on a tablet during meetings, writing directly to the workbook.

---

## 9. Implementation Schedule

| Phase | Dates | Deliverables |
|-------|-------|--------------|
| **Phase 1 — Planning** | By **June 24, 2026** | This document · Field inventory · Layout approval from Madeleine |
| **Phase 2 — Development** | June 25 – **June 30, 2026** | Built workbook · Dashboard · Validation rules · Email automation (if M365 confirmed) · Walkthrough with Madeleine |
| **Phase 3 — Revision** | July 1 – **July 3, 2026** | Incorporate feedback · Final polish · Brief staff guide (1 page) · Handoff |

---

## 10. Open Questions for Madeleine

### Confirmed (June 23, 2026)

| # | Question | Answer |
|---|----------|--------|
| 1 | **Platform** | **Microsoft 365** — Outlook email, SharePoint/OneDrive for file storage. Power Automate viable for email-triggered intake. |
| 3 | **Report Back template** | **No existing template** — this is a new program. Proceed with proposed layout in §4.7. |
| 7 | **Consent / disclosure** | **Signed PDFs must be stored alongside the record** — SharePoint folder per participant linked from workbook. |
| 8 | **Branding** | **Consistent NCSA / Otipaymsowin branding required** on Dashboard, Report Back exports, and print layouts. |
| 9 | **Existing spreadsheets** | **None** — greenfield build, no migration needed. |

### Still open (non-blocking for mock demo — defaults assumed)

| # | Question | Mock demo assumption |
|---|----------|---------------------|
| 2 | Staff list for dropdowns | Placeholder names: Admin Assistant, Support Worker A/B, Supervisor |
| 4 | Referral volume | Low volume (~5–10/month) for new program |
| 5 | Declined referrals | Yes — track with reason: Ineligible (WEB), Declined by participant, Duplicate, Other |
| 6 | Closure criteria | Completed program · Transferred · Lost contact · Withdrawn · Ineligible |

---

## 11. Success Criteria

The system is complete when:

- [ ] Admin Assistant can process a new email referral into the queue in under 5 minutes  
- [ ] Support Worker can find assigned referrals, schedule intake, and open the participant record without instruction  
- [ ] Intake data persists and is updatable across multiple meetings  
- [ ] Report Back can be generated and exported to PDF in under 10 minutes  
- [ ] Sensitive fields are protected from unauthorized access  
- [ ] Madeleine approves the layout and workflow

---

## 12. Appendix: Source Documents

| File | Role in system |
|------|----------------|
| `2026-05-29 Final Referral Form.docx` | Field source for Referral Queue + Participants tabs |
| `2026-06-01 New Intake Form.docx` | Field source for Intake Record + Meeting Log tabs |
| Report Back Form *(pending)* | Field source for Report Back tab — proposed fields in §4.7 |

## 13. Demo Deliverables

| File | Purpose |
|------|---------|
| `PHASE-1-IMPLEMENTATION-PLAN.html` | **Full implementation plan** — architecture, setup, staff workflows, automation (submit to Madeleine) |
| `Otipaymsowin-Data-System-DEMO.xlsx` | Excel mock for SharePoint / M365 walkthrough |
| `Otipaymsowin-Data-System-DEMO.html` | Interactive UI mock — visual reference for Power App screens |
| `build_demo_workbook.py` | Regenerates the Excel demo from source |

Open the HTML demo by double-clicking the file or dragging it into any browser.

---

*End of Phase 1 Planning Proposal*
