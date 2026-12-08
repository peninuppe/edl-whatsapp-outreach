# Exposys Data Labs — Multi-Seat WhatsApp Outreach & Tracking System

Automated, multi-seat WhatsApp Web outreach and live telemetry system built with **Python**, **Playwright**, **SQLite**, and **Google Apps Script**. Designed to dispatch personalized internship invitation messages across multiple WhatsApp accounts (`Penin` and `Raja`), prevent duplicate messaging, enforce daily sending caps, and synchronize live logs to Google Sheets (`TRACKER_INTERN`).

---

## Key Features

- **Multi-Seat Parallel Dispatch (`Penin` & `Raja`)**: Splits unsent leads evenly (50/50) across persistent Chromium browser profiles (`chrome_profile_Penin`, `chrome_profile_Raja`) so WhatsApp sessions stay logged in across runs.
- **Triple-Layer Duplicate Protection**: Checks **Google Sheets (`Outreach_Log`)**, **Local Excel Audit Ledger (`EDL_Outreach_Audit_Ledger.xlsx`)**, and **SQLite (`state.db`)** before queuing any number—automatically skipping contacts that have already been messaged.
- **Dynamic Personalization & Next-Day Deadlines**:
  - Randomizes salutations (`Hii`, `Hello`, `Dear`) paired with the candidate's `Name` from `input_leads.xlsx`.
  - Automatically sets the registration deadline to **tomorrow's date** (`today + 1 day`) at the time of dispatch.
- **Human-Like Pacing & Safety Controls**:
  - Randomized Gaussian delays between messages (`45s – 150s`), realistic keystroke delays, and `Shift+Enter` multiline formatting so the entire message sends as a single bubble.
  - Active-hours window enforcement (`09:30 – 20:30 IST`) and per-seat daily sending caps (`30/day` default).
  - Automatic detection and logging of invalid/unregistered WhatsApp numbers.
- **Live Terminal & Google Sheets Telemetry**:
  - Real-time `rich` terminal dashboard showing profile status, daily cap usage, remaining queue, and latest actions.
  - Pushes live events (`OUTREACH_DISPATCH`, `SEAT_STATUS`, `ANOMALY_ALERT`) to `Outreach_Log` and `TL_Dashboard` in Google Sheets.

---

## Project Structure

```text
INTERN_AUTOMATION/
├── edl_outreach_system.py          # Main multi-seat Playwright automation & orchestrator
├── Code.gs                         # Google Apps Script webhook (doGet & doPost) for TRACKER_INTERN
├── .gitignore                      # Excludes .env, state.db, venv, Excel files, and browser profiles
├── README.md                       # Project documentation
│
│   # Local-Only Files (Ignored by Git)
├── .env                            # Webhook URL, auth token, and timezone
├── input_leads.xlsx                # Candidate input sheet (auto-generated sample if missing)
├── EDL_Outreach_Audit_Ledger.xlsx  # Local Excel backup ledger (Audit_Ledger, Seat_Daily_Caps, Anomaly_Log)
├── state.db                        # Local SQLite state database
└── chrome_profile_<SeatName>/      # Persistent WhatsApp Web browser sessions
