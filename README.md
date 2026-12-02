# AI Operations — Recurring Task Tracking, Pending Reports & Escalation Automation

A Google Sheets and Google Apps Script operational system for **AI Operations** that tracks recurring tasks across Daily, 7-day, 15-day, and 30-day cycles with single-point employee updates, automated cycle rollovers, same-day manager alerts, manager acknowledgement tracking, and SLA-based leadership escalation.

---

## 1. System Architecture & Live Interface

The system combines a **Google Sheets primary interface** with a **Google Apps Script Web App**:

- **Live Google Spreadsheet (AI Operations):** https://docs.google.com/spreadsheets/d/1C8QN3DF_iWp6PXLkh34hG9OX5WsZskxxbLP7dZDJfGc/edit
- **Bound Apps Script:** https://script.google.com/d/1QrmGgg1MKYADk7HhAT3pfVYMRLHKbN6CiTlYGnKM9N69Af0NQ9Q5vJ8e/edit
- **Deployed Web App:**
  - **Command Center Dashboard:** https://script.google.com/macros/s/AKfycbwUMppAATR9Jwk6jQ2eQGryRv3iZ9qcNtxxhByEdc339EQL64s290vbWIiXCgeY3kuIFg/exec?action=dashboard
  - **1-Click Daily Check-In:** https://script.google.com/macros/s/AKfycbwUMppAATR9Jwk6jQ2eQGryRv3iZ9qcNtxxhByEdc339EQL64s290vbWIiXCgeY3kuIFg/exec?action=checkin
  - **1-Click Manager Ack (Email Link):** `https://script.google.com/macros/s/AKfycbwUMppAATR9Jwk6jQ2eQGryRv3iZ9qcNtxxhByEdc339EQL64s290vbWIiXCgeY3kuIFg/exec?action=ack&cycleId=<CYCLE_ID>&token=<HMAC_TOKEN>`
- **Google Sheets (`Pending Tasks` & `Manager Dashboard`):** Employees view and close assigned items in one place; managers monitor team-wide SLA health, cadence compliance, and overdue queues.
- **Web App Endpoints (via `WebAppHandler.gs`):**
  - **Command Center Dashboard:** `<WEB_APP_URL>?action=dashboard` — Multi-view operational dashboard (`Command Overview`, `Employee Pending View`, `Manager & SLA Center`, `Task Master`, `Audit & Escalation Logs`).
  - **1-Click Daily Check-In:** `<WEB_APP_URL>?action=checkin` — Mobile-friendly WhatsApp update confirmation form for Daily tasks.
  - **1-Click Manager Acknowledgement:** `<WEB_APP_URL>?action=ack&cycleId=<CYCLE_ID>&token=<HMAC_TOKEN>` — Signed link embedded inside Manager Alert emails.

---

## 2. Project Structure

```text
.
├── .clasp.json                  # Bound Google Apps Script & Spreadsheet project IDs
├── package.json                 # Local test script (`npm test`)
├── README.md                    # System architecture, SLA design, sheet layout & test guide
├── src/
│   ├── appsscript.json          # Apps Script V8 manifest (Asia/Kolkata timezone, Web App config)
│   ├── Config.gs                # Sheet names, schemas, statuses, task catalog, settings, theme
│   ├── DateUtils.gs             # Timezone-safe date math, working-day snap, Cycle ID builder
│   ├── SheetRepository.gs       # Header-mapped Google Sheets I/O with LockService concurrency guard
│   ├── CycleService.gs          # Recurring cycle generation, status updates, and auto-rollover
│   ├── TaskService.gs           # Single-point completion, Ticket ID validation, verification status
│   ├── EscalationService.gs     # Same-day Manager Alerts, HMAC Ack, Leadership Escalations
│   ├── NotificationService.gs   # Consolidated HTML email builder and MailApp dispatch
│   ├── SetupService.gs          # Workbook initializer (tabs, KPIs, cadence table, chart, protections)
│   ├── WebAppHandler.gs         # HTTP doGet & dashboard/check-in/ack backend APIs
│   ├── Dashboard.html           # AI Operations Command Center Web App UI
│   ├── DailyCheckIn.html        # Mobile-friendly 1-Click Daily WhatsApp Check-In UI
│   ├── AckPage.html             # Manager email acknowledgement confirmation UI
│   ├── TestSuite.gs             # Automated 12-test verification suite (`Test Report` sheet)
│   └── Main.gs                  # `onOpen` menu, `onEdit` single-point router, trigger installer
└── tests/
    ├── gas-mock.js              # In-memory Google Apps Script runtime mock for offline testing
    └── run-local-tests.js       # Node.js verification runner (`npm test`)
```

---

## 3. Recurring Task Dataset (4 Team Members, 8 Tasks)

| Task ID | Task Name | Category | Priority | Assigned To | Frequency | Working Days Only | Cutoff | Required Proof | Alert / Esc SLA |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `OPS-101` | Morning Shift Handoff Update | Daily Ops | P1 - High | Aarav Mehta | Daily | Yes | 10:30 | WhatsApp Update | 1h / 4h |
| `OPS-102` | Incident Triage & Support Queue Sync | Support Ops | P1 - High | Diya Nair | Every 7 Days | No | 17:00 | Ticket ID | 1h / 24h |
| `OPS-103` | API Quota & GPU Billing Reconciliation | Infra & FinOps | P1 - High | Kabir Verma | Every 15 Days | No | 17:00 | Ticket ID | 1h / 24h |
| `OPS-104` | Access Control & Key Rotation Audit | Security & Gov | P1 - High | Meera Krishnan | Every 30 Days | No | 17:30 | Ticket ID | 2h / 24h |
| `OPS-105` | Weekly Model Drift & Prompt Ticket Review | ML Quality | P2 - Normal | Aarav Mehta | Every 7 Days | No | 16:30 | Ticket ID | 1h / 24h |
| `OPS-106` | Evening SLA Summary in Ops Group | Daily Ops | P2 - Normal | Diya Nair | Daily | Yes | 18:00 | WhatsApp Update | 1h / 4h |
| `OPS-107` | Vector Index Health & Latency Ticket | Infra & FinOps | P2 - Normal | Kabir Verma | Every 15 Days | Yes | 16:00 | Ticket ID | 1h / 24h |
| `OPS-108` | Monthly Cloud Cost Governance Review | Infra & FinOps | P2 - Normal | Meera Krishnan | Every 30 Days | Yes | 15:00 | Ticket ID | 1h / 24h |

---

## 4. Google Sheet Tabs & Redesigned Dashboard Structure

1. **`Pending Tasks`** *(Employee Single-Point Operating View)*
   - Employees isolate their own queue in one click via the **`M5:N5` Employee Filter dropdown** (or row 7 AutoFilter) and can launch **`O5` (`Open 1-Click Check-In`)** or **`P5` (`Open Live Dashboard`)**.
   - Top KPI strip shows **Active Items**, **Pending / Due**, **Overdue / Escalated**, and **Completed (In View)**.
   - Employees update completion **once** in the blue input columns (`Ticket ID / Proof` or `Mark Done`). `onEdit` validates required Ticket IDs, stamps `Completed By`, `Completed At`, and `Verification Status`, appends to `Completion Log`, computes `Next Due Date` in `Task Master`, and refreshes `Manager Dashboard`.
   - Internal SLA columns (`Q:T`) are hidden on the employee view and system columns are protected with warning-only locks.

2. **`Manager Dashboard`** *(Redesigned Monitoring & Escalation Center)*
   - **7 Executive KPI Cards (Rows 4–5):** `ACTIVE TASKS`, `PENDING / DUE`, `OVERDUE`, `ESCALATED`, `PENDING MGR ACK`, `COMPLETED`, and `ON-TIME SLA %`.
   - **Team Member Workload & SLA Matrix (Rows 7–11):** Dynamically aggregates across all tasks per unique team member (`Active Tasks`, `Pending / Due`, `Overdue`, `Escalated`, `Manager Ack'd`, `Completed`, `On-Time %`, `Health Status`).
   - **Cadence & Proof Breakdown (Rows 14–18):** Compares SLA health across `Daily`, `Every 7 Days`, `Every 15 Days`, and `Every 30 Days` schedules.
   - **Embedded Chart (`K7`):** `Employee-Wise Workload & SLA Status` column chart.
   - **Attention & Escalation Queue (Row 21+):** Lists overdue, alerted, and escalated items with `Hours Overdue`, `SLA Stage`, editable `Manager Ack` checkboxes, persistent `Manager Notes`, and `Ack Timestamp`.

3. **`Task Master`** — Configures cadence, working-day constraints, due cutoffs, proof types, per-task alert/escalation delays, and auto-updated `Next Due Date`.
4. **`Completion Log`** — Immutable audit record capturing `Cycle ID`, `Completed By`, `Completed At`, `Ticket ID / Proof`, `Completion Channel`, `Verification Status`, `SLA Status`, `Manager Alerted`, and `Manager Acknowledged`.
5. **`Escalation Log`** — Audit trail of `Manager Alert`, `Manager Acknowledged`, `Leadership Escalation`, and `Resolved After Alert` events.
6. **`Settings`** — Configures `MANAGER_NAME`, `MANAGER_EMAIL`, `LEADERSHIP_NAME`, `LEADERSHIP_EMAIL`, `WORKING_DAYS`, SLA delays, `EMAIL_NOTIFICATIONS_ENABLED`, `ARCHIVE_COMPLETED_AFTER_DAYS`, `WEB_APP_URL`, and `TIMEZONE` (`Asia/Kolkata`).
7. **`Test Report`** — Live execution results (`PASS`/`FAIL` and evidence) for all 12 verification tests.

---

## 5. Daily Task Completion & Verification Design

Daily WhatsApp tasks (`OPS-101`, `OPS-106`) do not produce a portal Ticket ID, so the system minimizes friction while distinguishing confidence levels:

1. **Minimum-Effort Completion:** After posting the update in the WhatsApp group, the employee either checks `Mark Done` in `Pending Tasks` or taps `Confirm WhatsApp Update & Complete` in the **1-Click Daily Check-In** web page (`?action=checkin`).
2. **Two-Tier Verification Status:**
   - Checking `Mark Done` or submitting a short text summary records **`Employee-Confirmed (Unverified)`**.
   - Pasting a WhatsApp message permalink (`https://wa.me/...`, `https://chat.whatsapp.com/...`, `wa-msg:`, or `[verified]`) records **`Independently Verified (WhatsApp Proof)`**.
   - Portal tasks record **`Portal Ticket ID Provided`** and reject empty/missing Ticket IDs.

---

## 6. SLA & Escalation Timing Logic

| Stage | Timing | Condition | Action & Duplicate Prevention |
| :--- | :--- | :--- | :--- |
| **Due Cutoff** | Task `Due Time` (`10:30`–`18:00`) | Cycle still open past cutoff | Status transitions from `Due Today` to `Overdue`. |
| **Stage 1: Same-Day Manager Alert** | `Due Time + Alert Delay` (`+1h` default, `+2h` on `OPS-104`) | Open & `Manager Alert Sent At` blank | Batches all newly breached tasks into **1 consolidated HTML email** to Manager with signed **Acknowledge** buttons; stamps `Manager Alert Sent At`. |
| **Manager Review** | Within `4 hours` (`MANAGER_ACK_SLA_HOURS`) | Manager clicks email button, Dashboard `Acknowledge`, or Sheet `Manager Ack` | Stamps `Manager Ack At`, preserves `Manager Notes`, and logs `Manager Acknowledged`. |
| **Stage 2A: Unack Escalation** | `Alert Sent At + 4 hours` | Unacknowledged & still open | Escalates to Leadership once; stamps `Escalated At`. |
| **Stage 2B: Unresolved Escalation** | `Alert Sent At + 4h` (Daily) / `+24h` (Portal) | Still unresolved even if acknowledged | Escalates to Leadership once; stamps `Escalated At`. |

**Why this timing & anti-spam design works:**
- The 1-hour buffer absorbs minor portal/WhatsApp delays before alerting the manager on the **same working day**.
- Consolidating breaches into **one email per evaluation run** prevents inbox flooding when multiple tasks slip together.
- Deterministic `Cycle ID`s (`<TaskID>_<YYYY-MM-DD>`), `LockService.getScriptLock()`, and timestamp/log guards guarantee zero duplicate cycles, completion records, or repeat alert emails across re-runs.

---

## 7. Automated Verification Suite (Tests 1–12)

Run inside Google Sheets via **`AI Operations Tracker` → `Run All 12 Verification Tests`**, or offline via Node.js (`npm test`):

1. **Test 1 — Recurring Cycle Logic (7d / 15d / 30d):** Closes `OPS-102`, `OPS-103`, `OPS-104` and verifies automatic next due dates (`+7d`, `+15d`, `+30d`), archiving, and next-cycle spawning.
2. **Test 2 — Single-Point Completion (In-Sheet):** Verifies single Ticket ID edit in `Pending Tasks` logs completion and updates `Task Master`, while missing Ticket ID on `Mark Done` is rejected.
3. **Test 3 — Daily Task (1-Click Check-In & Working Days):** Verifies `Employee-Confirmed` vs `Independently Verified` WhatsApp proofs and Saturday working-day skipping.
4. **Test 4 — Same-Day Manager Alert:** Confirms same-day alert fires past `Due + 1h` and populates `Manager Dashboard` with `Stage 1: Manager Alerted`.
5. **Test 5 — Manager Acknowledgement & Resolution:** Verifies HMAC token check, manager ack logging, and subsequent completion recording `Resolved After Alert`.
6. **Test 6 — Leadership Escalation:** Verifies escalation on both unacknowledged manager alerts (4h) and acknowledged-but-unresolved tasks (24h).
7. **Test 7 — SLA Timing Boundaries & Custom Delay:** Tests exact minute boundaries (`11:25`→`11:30`, `15:25`→`15:30`) and `OPS-104` custom 2h alert delay (`19:25`→`19:30`).
8. **Test 8 — Idempotency:** Confirms repeated `syncCycles`, `evaluateSLAs`, and `completeTaskByCycleId` calls create zero duplicate rows or emails.
9. **Test 9 — Multi-Task Team & Cadence Dashboard Aggregation:** Verifies 4 deduplicated team members across 8 tasks plus `cadenceSummary` and `verificationSummary` metrics.
10. **Test 10 — Periodic Working-Day Snap:** Confirms 15-day and 30-day tasks with `Working Days Only = TRUE` snap weekend due dates forward to Monday.
11. **Test 11 — Inactive Task Exclusion & Batched Alert Dispatch:** Confirms `Active = FALSE` tasks do not spawn and multiple simultaneous breaches batch into 1 consolidated manager email.
12. **Test 12 — Dashboard & WebApp End-to-End Flow:** Verifies Dashboard `acknowledgeFromDashboard` with persistent `Manager Notes`, `completeTaskFromDashboard`, and invalid HMAC token rejection.

---

## 8. Setup, Local Testing & Google Sheets Deployment

1. **Run Offline Verification (`npm test`):**
   ```bash
   npm test
   ```
2. **Connect & Push to Your Google Sheet (`clasp`):**
   - Install clasp globally (`npm install -g @google/clasp`) and authenticate (`clasp login`).
   - Update `.clasp.json` with your target Google Apps Script `scriptId` and Spreadsheet `parentId` (or create a bound script via `Extensions -> Apps Script` in a new Google Sheet).
   - Push the `src/` files:
     ```bash
     clasp push -f
     ```
3. **Initialize & Deploy Inside Google Sheets:**
   - Reload the spreadsheet and run **`AI Operations Tracker` → `Initialize / Reset Workbook`**.
   - Update `MANAGER_EMAIL` and `LEADERSHIP_EMAIL` in the **`Settings`** tab.
   - Deploy as a Web App (`Deploy -> New deployment -> Web app`, Execute as `Me`), paste the `/exec` URL into `WEB_APP_URL` in **`Settings`**, and click **`AI Operations Tracker` → `Install Automatic Triggers`** (runs every 30 minutes).
   - Run **`AI Operations Tracker` → `Run All 12 Verification Tests`** to populate the live **`Test Report`** tab.
