r"""
================================================================================
Exposys Data Labs — Multi-Seat WhatsApp Outreach & Tracking System
================================================================================
ENVIRONMENT & INSTALLATION GUIDE (Run in VS Code PowerShell Terminal):

1. Create Virtual Environment (One-time setup):
   python -m venv venv

2. Activate Virtual Environment (Run every time you open a new terminal):
   .\venv\Scripts\Activate.ps1
   (If PowerShell blocks script execution, run: Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass)

3. Install Required Python Packages:
   pip install playwright openpyxl pandas httpx python-dotenv rich

4. Install Playwright Chromium Browser (One-time setup):
   playwright install chromium

5. Run the System:
   python edl_outreach_system.py
================================================================================
"""

import asyncio
import os
import random
import re
import sqlite3
import uuid
from datetime import datetime, time, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional
from urllib.parse import quote
from zoneinfo import ZoneInfo

import httpx
import openpyxl
import pandas as pd
from dotenv import load_dotenv
from openpyxl import Workbook
from playwright.async_api import BrowserContext, Page, async_playwright
from rich.console import Console
from rich.live import Live
from rich.table import Table

load_dotenv()

CONFIG = {
    "gas_webhook_url": os.getenv("GAS_WEBHOOK_URL", "").strip(),
    "gas_auth_token": os.getenv("GAS_AUTH_TOKEN", "EDL_SECRET_TOKEN_2026").strip(),
    "timezone": os.getenv("TIMEZONE", "Asia/Kolkata").strip(),

    "seat_count": 2,
    "seat_names": ["Penin", "Raja"],
    "daily_cap_per_seat": 32,
    "stagger_launch_seconds": 4,
    "headless": False,

    "active_hours_start": "00:00",
    "active_hours_end": "23:59",

    "min_delay_seconds": 15,
    "max_delay_seconds": 30,
    "mean_delay_seconds": 50,
    "std_delay_seconds": 10,

    "input_excel_path": "input_leads.xlsx",
    "audit_excel_path": "EDL_Outreach_Audit_Ledger.xlsx",
    "sqlite_db_path": "state.db",
    "chrome_profile_prefix": "chrome_profile_",
}

GREETINGS = ["Hii", "Hello", "Dear"]

MESSAGE_TEMPLATE = (
    "{greeting} {name},\n"
    "Greetings from Exposys Data Labs!\n"
    "We are pleased to inform you that your profile has been shortlisted for our One-Month Internship Program based on the eligibility criteria.\n"
    "This internship is designed to provide practical industry exposure through project-based learning, technical guidance, and hands-on experience.\n"
    "Internship Program Details\n\n"
    "- Duration: One Month\n"
    "- Mode: Flexible Work Schedule\n"
    "- Project: Practical, Industry-Oriented Project\n"
    "- Registration Fee: ₹999 (One-Time)\n"
    "- Registration Deadline: {last_date}\n"
    "Program Highlights\n\n"
    "- Hands-on Project Experience\n"
    "- Technical Mentorship and Guidance\n"
    "- Practical Industry Exposure\n"
    "- Resume-Building Support\n"
    "- Internship Completion E-Certificate (subject to successful completion)\n"
    "Confirm Your Participation\n"
    "Candidates interested in joining the program are requested to complete their registration using the official link below:\n"
    "Registration Link: http://exposysdata.in/registration.php\n"
    "Please complete your registration on or before {last_date} to confirm your participation.\n"
    "For registration assistance or further clarification, feel free to contact our team.\n"
    "We look forward to welcoming you to Exposys Data Labs and supporting your professional development.\n"
    "Warm regards,\n\n"
    "Talent Acquisition Team\n"
    "Exposys Data Labs\n\n"
    "Website: www.exposysdata.com | www.exposysdata.in\n"
    "Contact: +91 77952 07065 | +91 78920 53145 | +91 9398304522"
)


class TelemetryDispatcher:
    def __init__(self, webhook_url: str, auth_token: str) -> None:
        self.webhook_url = webhook_url
        self.auth_token = auth_token
        self.enabled = bool(webhook_url and webhook_url.startswith("http"))

    async def send_event(self, payload: Dict[str, Any]) -> bool:
        if not self.enabled:
            return False
        body = {
            "auth_token": self.auth_token,
            "timestamp": datetime.now(ZoneInfo(CONFIG["timezone"])).isoformat(),
            **payload,
        }
        try:
            async with httpx.AsyncClient(timeout=30.0, follow_redirects=True) as client:
                resp = await client.post(self.webhook_url, json=body)
                return resp.status_code == 200
        except Exception:
            return False

    async def fetch_already_sent_phones(self) -> set[str]:
        """Fetches phone numbers already marked SENT in TRACKER_INTERN so they are skipped."""
        if not self.enabled:
            return set()
        try:
            async with httpx.AsyncClient(timeout=30.0, follow_redirects=True) as client:
                resp = await client.get(self.webhook_url, params={"auth_token": self.auth_token})
                if resp.status_code == 200:
                    data = resp.json()
                    if data.get("status") == "ok":
                        raw_sent = data.get("sent_map") or {}
                        return {
                            StorageLedger.normalize_phone(k)
                            for k in raw_sent.keys()
                            if StorageLedger.normalize_phone(k)
                        }
        except Exception:
            pass
        return set()


class StorageLedger:
    def __init__(self, db_path: str, input_excel: str, audit_excel: str, tz_name: str) -> None:
        self.db_path = db_path
        self.input_excel = input_excel
        self.audit_excel = audit_excel
        self.tz = ZoneInfo(tz_name)
        self._init_db()
        self._init_audit_excel()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def today_str(self) -> str:
        return datetime.now(self.tz).strftime("%Y-%m-%d")

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS leads (
                    candidate_id TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    phone TEXT UNIQUE NOT NULL,
                    domain TEXT,
                    college TEXT,
                    status TEXT DEFAULT 'PENDING',
                    assigned_seat TEXT,
                    dispatched_at TEXT,
                    notes TEXT
                );

                CREATE TABLE IF NOT EXISTS seat_daily_counts (
                    seat_id TEXT NOT NULL,
                    date_str TEXT NOT NULL,
                    sent_count INTEGER DEFAULT 0,
                    PRIMARY KEY (seat_id, date_str)
                );
                """
            )

    def _init_audit_excel(self) -> None:
        if Path(self.audit_excel).exists():
            return
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Audit_Ledger"
        ws1.append([
            "Timestamp", "Event_ID", "Seat_ID", "Candidate_ID", "Name",
            "Phone", "Domain", "College", "Status", "Notes"
        ])
        ws2 = wb.create_sheet("Seat_Daily_Caps")
        ws2.append(["Date", "Seat_ID", "Sent_Count", "Daily_Cap"])
        ws3 = wb.create_sheet("Anomaly_Log")
        ws3.append(["Timestamp", "Seat_ID", "Detail"])
        wb.save(self.audit_excel)

    def append_audit_row(self, row: List[Any]) -> None:
        wb = openpyxl.load_workbook(self.audit_excel)
        wb["Audit_Ledger"].append(row)
        wb.save(self.audit_excel)

    def append_anomaly_row(self, seat_id: str, detail: str) -> None:
        wb = openpyxl.load_workbook(self.audit_excel)
        wb["Anomaly_Log"].append([datetime.now(self.tz).isoformat(), seat_id, detail])
        wb.save(self.audit_excel)

    def ensure_sample_input_excel(self) -> None:
        if Path(self.input_excel).exists():
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Leads"
        ws.append(["Candidate_ID", "Name", "Phone", "Domain", "College"])
        ws.append(["EDL-2026-001", "Aarav Sharma", "+919876543210", "Data Science & AI", "RV College of Engineering"])
        ws.append(["EDL-2026-002", "Priya Nair", "+919876543211", "Full Stack Development", "BMS College of Engineering"])
        wb.save(self.input_excel)

    @staticmethod
    def normalize_phone(raw_phone: Any) -> str:
        digits = re.sub(r"\D", "", str(raw_phone or ""))
        if not digits:
            return ""
        if len(digits) == 10:
            return f"+91{digits}"
        if not digits.startswith("+"):
            return f"+{digits}"
        return digits

    def _get_already_sent_phones_from_audit(self) -> set[str]:
        sent_phones: set[str] = set()
        if not Path(self.audit_excel).exists():
            return sent_phones
        try:
            df_audit = pd.read_excel(self.audit_excel, sheet_name="Audit_Ledger", dtype=str)
            df_audit.columns = [str(c).strip().lower() for c in df_audit.columns]
            if "status" in df_audit.columns and "phone" in df_audit.columns:
                sent_rows = df_audit[df_audit["status"].str.strip().str.upper().isin(["SENT", "INVALID_NUMBER"])]
                for raw_phone in sent_rows["phone"].dropna():
                    norm = self.normalize_phone(raw_phone)
                    if norm:
                        sent_phones.add(norm)
        except Exception:
            pass
        return sent_phones

    def ingest_input_excel(self, tracker_sent_phones: set[str]) -> int:
        self.ensure_sample_input_excel()
        already_sent = self._get_already_sent_phones_from_audit() | tracker_sent_phones

        df = pd.read_excel(self.input_excel, dtype=str)
        df.columns = [str(c).strip().lower() for c in df.columns]
        inserted = 0

        with self._connect() as conn:
            for idx, row in df.iterrows():
                phone = self.normalize_phone(row.get("phone", ""))
                if not phone:
                    continue

                if phone in already_sent:
                    conn.execute("UPDATE leads SET status = 'SENT' WHERE phone = ?", (phone,))
                    continue

                raw_id = row.get("candidate_id")
                cand_id = str(raw_id).strip() if pd.notna(raw_id) and str(raw_id).strip() else f"EDL-{1000 + idx}"

                raw_name = row.get("name")
                name = str(raw_name).strip() if pd.notna(raw_name) and str(raw_name).strip() else "Aspirant"

                raw_domain = row.get("domain")
                domain = str(raw_domain).strip() if pd.notna(raw_domain) and str(raw_domain).strip() else "Software Development"

                raw_college = row.get("college")
                college = str(raw_college).strip() if pd.notna(raw_college) and str(raw_college).strip() else "your institution"

                cur = conn.execute(
                    """
                    INSERT OR IGNORE INTO leads
                    (candidate_id, name, phone, domain, college, status)
                    VALUES (?, ?, ?, ?, ?, 'PENDING')
                    """,
                    (cand_id, name, phone, domain, college),
                )
                inserted += cur.rowcount
        return inserted

    def get_pending_leads(self) -> List[Dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute("SELECT * FROM leads WHERE status = 'PENDING'").fetchall()
            return [dict(r) for r in rows]

    def get_seat_daily_count(self, seat_id: str) -> int:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT sent_count FROM seat_daily_counts WHERE seat_id = ? AND date_str = ?",
                (seat_id, self.today_str()),
            ).fetchone()
            return row["sent_count"] if row else 0

    def get_progress_counts(self) -> tuple[int, int]:
        with self._connect() as conn:
            total = conn.execute("SELECT COUNT(*) FROM leads").fetchone()[0]
            pending = conn.execute("SELECT COUNT(*) FROM leads WHERE status = 'PENDING'").fetchone()[0]
            return total - pending, total

    def record_dispatch(
        self,
        seat_id: str,
        candidate_id: str,
        status: str,
        notes: str = "",
    ) -> int:
        now_iso = datetime.now(self.tz).isoformat()
        today = self.today_str()
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE leads
                SET status = ?, assigned_seat = ?, dispatched_at = ?, notes = ?
                WHERE candidate_id = ?
                """,
                (status, seat_id, now_iso, notes, candidate_id),
            )
            if status == "SENT":
                conn.execute(
                    """
                    INSERT INTO seat_daily_counts (seat_id, date_str, sent_count)
                    VALUES (?, ?, 1)
                    ON CONFLICT(seat_id, date_str)
                    DO UPDATE SET sent_count = sent_count + 1
                    """,
                    (seat_id, today),
                )
            row = conn.execute(
                "SELECT sent_count FROM seat_daily_counts WHERE seat_id = ? AND date_str = ?",
                (seat_id, today),
            ).fetchone()
            return row["sent_count"] if row else 0


class SeatWorker:
    def __init__(
        self,
        seat_id: str,
        profile_dir: str,
        shared_queue: asyncio.Queue,
        ledger: StorageLedger,
        telemetry: TelemetryDispatcher,
        config: Dict[str, Any],
    ) -> None:
        self.seat_id = seat_id
        self.profile_dir = profile_dir
        self.shared_queue = shared_queue
        self.ledger = ledger
        self.telemetry = telemetry
        self.config = config
        self.tz = ZoneInfo(config["timezone"])

        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None
        self.status = "INITIALIZING"
        self.last_action = "Starting browser..."
        self.sent_in_session = 0

    def _within_active_hours(self) -> bool:
        now_t = datetime.now(self.tz).time()
        sh, sm = map(int, self.config["active_hours_start"].split(":"))
        eh, em = map(int, self.config["active_hours_end"].split(":"))
        return time(sh, sm) <= now_t <= time(eh, em)

    def _human_delay(self) -> float:
        raw = random.gauss(self.config["mean_delay_seconds"], self.config["std_delay_seconds"])
        return max(self.config["min_delay_seconds"], min(self.config["max_delay_seconds"], raw))

    def _get_tomorrow_deadline(self) -> str:
        tomorrow = datetime.now(self.tz) + timedelta(days=1)
        return f"{tomorrow.day} {tomorrow.strftime('%B %Y')}"

    async def launch(self, playwright_instance: Any) -> None:
        Path(self.profile_dir).mkdir(parents=True, exist_ok=True)
        self.context = await playwright_instance.chromium.launch_persistent_context(
            user_data_dir=self.profile_dir,
            headless=self.config["headless"],
            viewport={"width": 1280, "height": 800},
            args=["--disable-blink-features=AutomationControlled"],
        )
        self.page = self.context.pages[0] if self.context.pages else await self.context.new_page()
        await self.page.goto("https://web.whatsapp.com", wait_until="domcontentloaded")
        await self._check_auth_state()

    async def _check_auth_state(self) -> bool:
        assert self.page is not None
        try:
            chat_list = self.page.locator('#pane-side, div[aria-label="Chat list"]')
            if await chat_list.count() > 0:
                self.status = "READY"
                if self.last_action == "Starting browser...":
                    self.last_action = "WhatsApp authenticated"
                return True

            qr_canvas = self.page.locator('canvas[aria-label*="Scan"], div[data-ref]')
            if await qr_canvas.count() > 0:
                if self.status != "QR_REQUIRED":
                    self.status = "QR_REQUIRED"
                    self.last_action = "Scan QR code in browser window"
                    await self.telemetry.send_event({
                        "event_type": "SEAT_STATUS",
                        "seat_id": self.seat_id,
                        "seat_status": "QR_REQUIRED",
                        "seat_daily_count": self.ledger.get_seat_daily_count(self.seat_id),
                        "anomaly_detail": "WhatsApp Web QR scan required",
                    })
                return False
        except Exception as exc:
            self.last_action = f"Auth check warning: {exc}"
        return False

    async def run(self) -> None:
        # Check daily cap immediately before waiting on QR/auth if already maxed out
        sent_today = self.ledger.get_seat_daily_count(self.seat_id)
        if sent_today >= self.config["daily_cap_per_seat"]:
            self.status = "CAP_REACHED"
            self.last_action = f"Daily cap reached ({sent_today}/{self.config['daily_cap_per_seat']}) — remaining leads routed to other profile"
            return

        while self.status != "READY":
            await self._check_auth_state()
            if self.status == "READY":
                await self.telemetry.send_event({
                    "event_type": "SEAT_STATUS",
                    "seat_id": self.seat_id,
                    "seat_status": "READY",
                    "seat_daily_count": self.ledger.get_seat_daily_count(self.seat_id),
                })
                break
            await asyncio.sleep(3)

        await self._outbound_dispatch_loop()

    async def _outbound_dispatch_loop(self) -> None:
        while True:
            if not await self._check_auth_state():
                await asyncio.sleep(5)
                continue

            if not self._within_active_hours():
                self.last_action = "Paused (Outside active hours)"
                await asyncio.sleep(30)
                continue

            # Dynamic Daily-Cap Check: stop this seat and leave remaining shared_queue items for the other seat
            sent_today = self.ledger.get_seat_daily_count(self.seat_id)
            if sent_today >= self.config["daily_cap_per_seat"]:
                self.status = "CAP_REACHED"
                self.last_action = (
                    f"Daily cap reached ({sent_today}/{self.config['daily_cap_per_seat']}) "
                    f"— remaining queue assigned to other profile"
                )
                await self.telemetry.send_event({
                    "event_type": "SEAT_STATUS",
                    "seat_id": self.seat_id,
                    "seat_status": "CAP_REACHED",
                    "seat_daily_count": sent_today,
                    "anomaly_detail": f"{self.seat_id} reached daily cap; overflow routed to active seat",
                })
                break

            try:
                lead = self.shared_queue.get_nowait()
            except asyncio.QueueEmpty:
                self.status = "COMPLETED"
                self.last_action = f"Runned Successfully ({self.sent_in_session} sent via {self.seat_id})"
                break

            try:
                wait_sec = self._human_delay()
                self.last_action = f"Waiting {int(wait_sec)}s before sending to {lead['name']}"
                await asyncio.sleep(wait_sec)

                await self._send_to_lead(lead)
            finally:
                self.shared_queue.task_done()

    async def _trigger_send_and_verify(self) -> bool:
        """
        Waits for the pre-filled ?text= draft to load into WhatsApp Web's chat composer,
        clicks the Send button (and/or presses Enter inside the composer), and verifies
        that the draft text actually cleared from the input box.
        """
        assert self.page is not None

        composer_selector = (
            '#main div[contenteditable="true"][data-tab="10"], '
            '#main footer div[contenteditable="true"], '
            'div[contenteditable="true"][aria-placeholder="Type a message"]'
        )
        send_btn_selector = (
            '#main button[aria-label="Send"], '
            '#main button:has(span[data-icon="send"]), '
            '#main button:has(span[data-icon="wds-ic-send-filled"]), '
            'button[aria-label="Send"], '
            'button:has(span[data-icon*="send"])'
        )

        # 1. Wait for the chat pane composer to be visible
        composer = self.page.locator(composer_selector).last
        await composer.wait_for(state="visible", timeout=35000)

        # 2. Wait up to 8s for WhatsApp Web to hydrate the ?text= draft into the composer
        for _ in range(16):
            draft_text = (await composer.inner_text()).strip()
            if len(draft_text) > 10:
                break
            await asyncio.sleep(0.5)

        # 3. Attempt sending up to 4 times using both Send button click and native Enter key
        for _attempt in range(4):
            # Method A: Click the Send <button> element via Playwright & DOM MouseEvent
            send_btn = self.page.locator(send_btn_selector).first
            if await send_btn.count() > 0 and await send_btn.is_visible():
                try:
                    await send_btn.click(force=True, timeout=4000)
                except Exception:
                    pass
                await asyncio.sleep(0.8)

                # Check if composer cleared
                if len((await composer.inner_text()).strip()) == 0:
                    return True

                # Dispatch native DOM click on the button in case React ignored synthetic click
                try:
                    await send_btn.evaluate(
                        "el => { const btn = el.closest('button') || el; btn.click(); }"
                    )
                except Exception:
                    pass
                await asyncio.sleep(0.8)

                if len((await composer.inner_text()).strip()) == 0:
                    return True

            # Method B: Focus the Lexical composer directly and press Enter
            try:
                await composer.click(force=True, timeout=4000)
                await asyncio.sleep(0.3)
                await self.page.keyboard.press("Enter")
            except Exception:
                pass
            await asyncio.sleep(1.2)

            if len((await composer.inner_text()).strip()) == 0:
                return True

        return False

    async def _send_to_lead(self, lead: Dict[str, Any]) -> None:
        assert self.page is not None
        phone_digits = re.sub(r"\D", "", lead["phone"])
        name = lead["name"]
        domain = lead.get("domain") or "Software Development"
        college = lead.get("college") or "your institution"

        greeting = random.choice(GREETINGS)
        last_date = self._get_tomorrow_deadline()
        message = MESSAGE_TEMPLATE.format(
            greeting=greeting,
            name=name,
            last_date=last_date,
        )

        event_id = str(uuid.uuid4())
        now_iso = datetime.now(self.tz).isoformat()
        encoded_text = quote(message, safe="")
        target_url = f"https://web.whatsapp.com/send?phone={phone_digits}&text={encoded_text}"

        try:
            self.last_action = f"Opening chat for {name} ({lead['phone']})"
            await self.page.goto(target_url, wait_until="domcontentloaded")
            await asyncio.sleep(random.uniform(4.5, 6.5))

            invalid_popup = self.page.locator(
                'div:has-text("Phone number shared via url is invalid"), '
                'div:has-text("isn\'t on WhatsApp")'
            )
            if await invalid_popup.count() > 0:
                ok_btn = self.page.locator('button:has-text("OK"), div[role="button"]:has-text("OK")')
                if await ok_btn.count() > 0:
                    await ok_btn.first.click()
                daily_count = self.ledger.record_dispatch(
                    self.seat_id, lead["candidate_id"], "INVALID_NUMBER", "Number not on WhatsApp"
                )
                self.ledger.append_audit_row([
                    now_iso, event_id, self.seat_id, lead["candidate_id"], name,
                    lead["phone"], domain, college, "INVALID_NUMBER", "Number not on WhatsApp"
                ])
                await self.telemetry.send_event({
                    "event_type": "OUTREACH_DISPATCH",
                    "event_id": event_id,
                    "seat_id": self.seat_id,
                    "candidate_id": lead["candidate_id"],
                    "name": name,
                    "phone": lead["phone"],
                    "domain": domain,
                    "status": "INVALID_NUMBER",
                    "seat_daily_count": daily_count,
                    "notes": "Number not registered on WhatsApp",
                })
                self.last_action = f"Invalid number skipped: {lead['phone']}"
                return

            sent_ok = await self._trigger_send_and_verify()
            if not sent_ok:
                raise RuntimeError("Message remained drafted in composer after send attempts")

            await asyncio.sleep(2.0)

            daily_count = self.ledger.record_dispatch(
                self.seat_id, lead["candidate_id"], "SENT", f"Sent via {self.seat_id} (Deadline: {last_date})"
            )
            self.ledger.append_audit_row([
                now_iso, event_id, self.seat_id, lead["candidate_id"], name,
                lead["phone"], domain, college, "SENT", f"Sent via {self.seat_id} (Deadline: {last_date})"
            ])
            await self.telemetry.send_event({
                "event_type": "OUTREACH_DISPATCH",
                "event_id": event_id,
                "seat_id": self.seat_id,
                "candidate_id": lead["candidate_id"],
                "name": name,
                "phone": lead["phone"],
                "domain": domain,
                "status": "SENT",
                "seat_daily_count": daily_count,
                "notes": f"Dispatched via {self.seat_id} (Deadline: {last_date})",
            })
            self.sent_in_session += 1
            self.last_action = f"SENT to {name} ({daily_count}/{self.config['daily_cap_per_seat']})"

        except Exception as exc:
            err_msg = str(exc)[:180]
            daily_count = self.ledger.record_dispatch(
                self.seat_id, lead["candidate_id"], "FAILED", err_msg
            )
            self.ledger.append_audit_row([
                now_iso, event_id, self.seat_id, lead["candidate_id"], name,
                lead["phone"], domain, college, "FAILED", err_msg
            ])
            self.ledger.append_anomaly_row(self.seat_id, f"Send failed for {lead['phone']}: {err_msg}")
            await self.telemetry.send_event({
                "event_type": "OUTREACH_DISPATCH",
                "event_id": event_id,
                "seat_id": self.seat_id,
                "candidate_id": lead["candidate_id"],
                "name": name,
                "phone": lead["phone"],
                "domain": domain,
                "status": "FAILED",
                "seat_daily_count": daily_count,
                "notes": err_msg,
            })
            self.last_action = f"FAILED ({name}): {err_msg[:40]}"


class OutreachOrchestrator:
    def __init__(self, config: Dict[str, Any]) -> None:
        self.config = config
        self.console = Console()
        self.ledger = StorageLedger(
            db_path=config["sqlite_db_path"],
            input_excel=config["input_excel_path"],
            audit_excel=config["audit_excel_path"],
            tz_name=config["timezone"],
        )
        self.telemetry = TelemetryDispatcher(
            webhook_url=config["gas_webhook_url"],
            auth_token=config["gas_auth_token"],
        )
        self.seat_names: List[str] = (config.get("seat_names") or [
            f"seat_{i:02d}" for i in range(1, config["seat_count"] + 1)
        ])[: config["seat_count"]]

        # Shared queue so if one profile hits its daily cap, the remaining leads
        # are automatically picked up by whichever profile still has capacity
        self.shared_queue: asyncio.Queue = asyncio.Queue()
        self.workers: List[SeatWorker] = []

    async def _load_leads(self) -> int:
        tracker_sent = await self.telemetry.fetch_already_sent_phones()
        self.ledger.ingest_input_excel(tracker_sent)
        pending = self.ledger.get_pending_leads()

        for lead in pending:
            self.shared_queue.put_nowait(lead)

        return len(pending)

    def _render_dashboard_table(self) -> Table:
        sheets_state = "CONNECTED (Webhook)" if self.telemetry.enabled else "LOCAL-ONLY (Add GAS_WEBHOOK_URL in .env)"
        done_count, total_count = self.ledger.get_progress_counts()
        remaining_q = self.shared_queue.qsize()
        progress_label = (
            f"ALL {total_count} LEADS COMPLETED"
            if total_count > 0 and done_count == total_count
            else f"Progress: {done_count}/{total_count} | Shared Queue Left: {remaining_q}"
        )
        table = Table(
            title=f"Exposys Data Labs — Outreach Monitor | {progress_label} | Google Sheets: {sheets_state}"
        )
        table.add_column("Profile", style="cyan", no_wrap=True)
        table.add_column("Status", style="bold")
        table.add_column("Daily Cap", justify="right")
        table.add_column("Shared Queue", justify="right")
        table.add_column("Last Activity / Telemetry")

        for w in self.workers:
            sent = self.ledger.get_seat_daily_count(w.seat_id)
            cap = self.config["daily_cap_per_seat"]
            status_style = (
                "green" if w.status in {"READY", "COMPLETED"}
                else ("yellow" if w.status in {"QR_REQUIRED", "CAP_REACHED"} else "white")
            )
            table.add_row(
                w.seat_id,
                f"[{status_style}]{w.status}[/{status_style}]",
                f"{sent} / {cap}",
                "0 (Capped)" if w.status == "CAP_REACHED" else str(remaining_q),
                w.last_action,
            )
        return table

    async def _dashboard_loop(self) -> None:
        with Live(self._render_dashboard_table(), refresh_per_second=1, console=self.console) as live:
            while True:
                live.update(self._render_dashboard_table())
                await asyncio.sleep(1)

    async def start(self) -> None:
        total_pending = await self._load_leads()
        if total_pending == 0:
            self.console.print(
                f"[bold green]Runned Successfully — No unsent phone numbers left in {self.config['input_excel_path']}.[/bold green]"
            )
            return

        # Check which seats still have remaining daily capacity today
        available_seats = [
            seat for seat in self.seat_names
            if self.ledger.get_seat_daily_count(seat) < self.config["daily_cap_per_seat"]
        ]
        if not available_seats:
            self.console.print(
                f"[bold yellow]All profiles ({self.seat_names}) have reached today's daily cap of "
                f"{self.config['daily_cap_per_seat']}. {total_pending} leads remain queued for tomorrow.[/bold yellow]"
            )
            return

        self.console.print(
            f"[bold cyan]Loaded {total_pending} unsent leads into shared queue. "
            f"Active profiles with remaining cap: {available_seats}.[/bold cyan]"
        )

        async with async_playwright() as p:
            for idx, seat_id in enumerate(self.seat_names, start=1):
                profile_path = f"{self.config['chrome_profile_prefix']}{seat_id}"
                worker = SeatWorker(
                    seat_id=seat_id,
                    profile_dir=profile_path,
                    shared_queue=self.shared_queue,
                    ledger=self.ledger,
                    telemetry=self.telemetry,
                    config=self.config,
                )
                self.workers.append(worker)
                # Only launch browser for seats that have not reached their daily cap
                if self.ledger.get_seat_daily_count(seat_id) < self.config["daily_cap_per_seat"]:
                    await worker.launch(p)
                    if idx < len(self.seat_names):
                        await asyncio.sleep(self.config["stagger_launch_seconds"])
                else:
                    worker.status = "CAP_REACHED"
                    worker.last_action = (
                        f"Daily cap already reached ({self.config['daily_cap_per_seat']}/{self.config['daily_cap_per_seat']}) "
                        f"— all leads assigned to active profile"
                    )

            worker_tasks = [asyncio.create_task(w.run()) for w in self.workers]
            dash_task = asyncio.create_task(self._dashboard_loop())

            await asyncio.gather(*worker_tasks)
            dash_task.cancel()
            try:
                await dash_task
            except asyncio.CancelledError:
                pass

            for w in self.workers:
                if w.context:
                    await w.context.close()

        remaining = self.shared_queue.qsize()
        if remaining == 0:
            self.console.print(
                f"\n[bold green]Runned Successfully — All {total_pending} messages sent and tracked in TRACKER_INTERN![/bold green]"
            )
        else:
            self.console.print(
                f"\n[bold yellow]Paused — All profiles reached their daily cap. {remaining} leads remain PENDING for tomorrow.[/bold yellow]"
            )


if __name__ == "__main__":
    orchestrator = OutreachOrchestrator(CONFIG)
    try:
        asyncio.run(orchestrator.start())
    except KeyboardInterrupt:
        print("\nShutting down Exposys Data Labs Outreach System cleanly...")