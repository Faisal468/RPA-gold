import os

os.environ["SE_AVOID_STATS"] = "true"

import configparser
import getpass
import io
import logging
import queue
import re
import threading
import time
import traceback
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from tkinter import messagebox

import customtkinter as ctk
import openpyxl
from PIL import Image
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException, WebDriverException

import main as core
from main import BASE, LOG_FILE, LOG_SHEET, SetupError

CONFIG = BASE / "config.ini"

config = configparser.ConfigParser()

config.read("config.ini")


def load_settings():
    parser = configparser.ConfigParser(interpolation=None)
    if not parser.read(CONFIG, encoding="utf-8"):
        raise SetupError(f"Cannot find {CONFIG}")
    return parser.getint("settings", "difference_limit", fallback=5000)


PAGE_WAIT = 90  # seconds allowed for a slow website to load
SETTLE_SECONDS = 5  # pause before each screenshot attempt
PROOF_ATTEMPTS = 4


missing_proofs = []  # sites whose proof photo failed in the last fetch


def try_capture_proof(driver, row_xpath, name):
    """Like capture_proof, but a failure returns None so the rates are still shown."""
    try:
        return capture_proof(driver, row_xpath, name)
    except (WebDriverException, SetupError, OSError) as exc:
        logging.warning("No proof screenshot for %s: %s", name, exc)
        missing_proofs.append(name)
        return None


def capture_proof(driver, row_xpath, name):
    """Screenshot the rate table (target row highlighted) and return it as a PIL image."""
    row = driver.find_element(By.XPATH, row_xpath)
    driver.execute_script(
        "arguments[0].scrollIntoView({block:'center'});"
        "arguments[0].querySelectorAll('td,th').forEach(c => c.style.backgroundColor = '#FFF176');",
        row,
    )
    table = row.find_element(By.XPATH, "./ancestor::table[1]")
    for attempt in range(1, PROOF_ATTEMPTS + 1):
        time.sleep(SETTLE_SECONDS)  # let a slow page finish drawing
        try:
            png = table.screenshot_as_png
            break
        except TimeoutException:
            logging.warning(
                "%s screenshot timed out (attempt %d/%d)", name, attempt, PROOF_ATTEMPTS
            )
            if attempt == PROOF_ATTEMPTS:
                raise
    if not png:
        raise SetupError(f"Could not capture the proof screenshot for {name}")
    return Image.open(io.BytesIO(png)).convert("RGB")


def save_combined_proof(images, filename="Gold Rate Proof.png"):
    """Stack the proof images in one fixed frame: same width, centred, white background."""
    pad = 20
    width = max(img.width for img in images) + 2 * pad
    height = sum(img.height for img in images) + pad * (len(images) + 1)
    frame = Image.new("RGB", (width, height), "white")
    y = pad
    for img in images:
        frame.paste(img, ((width - img.width) // 2, y))
        y += img.height + pad
    folder = BASE / "proof" / datetime.now().strftime("%d %b %Y")
    folder.mkdir(parents=True, exist_ok=True)
    frame.save(folder / filename)


def start_browser():
    """Hidden browser. Edge first, bundled Chrome as fallback."""
    common = ["--headless=new", "--window-size=1400,1000"]
    try:
        options = webdriver.EdgeOptions()
        options.page_load_strategy = "eager"
        for arg in common:
            options.add_argument(arg)
        service = webdriver.EdgeService()
        service.creation_flags = 0x08000000
        return webdriver.Edge(service=service, options=options)
    except WebDriverException:
        options = webdriver.ChromeOptions()
        options.binary_location = str(BASE / "browser" / "chrome-win64" / "chrome.exe")
        options.page_load_strategy = "eager"
        for arg in common:
            options.add_argument(arg)
        service = Service(
            executable_path=str(
                BASE / "browser" / "chromedriver-win64" / "chromedriver.exe"
            )
        )
        service.creation_flags = 0x08000000
        return webdriver.Chrome(service=service, options=options)


def log_error(attempt):
    """Add the full error, with the line that failed, to error_log.txt."""
    try:
        with open(BASE / "error_log.txt", "a", encoding="utf-8") as f:
            f.write(f"--- {datetime.now():%d %b %Y %H:%M:%S}, attempt {attempt}\n")
            f.write(traceback.format_exc() + "\n")
    except OSError as exc:
        logging.warning("Could not write error_log.txt: %s", exc)


# Ads and trackers are not needed for the rate and make slow laptops struggle.
BLOCKED_URLS = [
    f"*{host}*"
    for host in (
        "googlesyndication.com",
        "doubleclick.net",
        "googleadservices.com",
        "adservice.google.",
        "googletagmanager.com",
        "google-analytics.com",
        "googletagservices.com",
        "adtrafficquality.google",
        "facebook.net",
        "taboola.com",
        "outbrain.com",
        "amazon-adsystem.com",
        "clarity.ms",
        "onesignal.com",
        "youtube.com",
    )
]


def block_ads(driver):
    try:
        driver.execute_cdp_cmd("Network.enable", {})
        driver.execute_cdp_cmd("Network.setBlockedURLs", {"urls": BLOCKED_URLS})
    except WebDriverException as exc:
        logging.warning("Could not block ads: %s", exc)


def fetch_rates():
    """Read both sites sequentially and return (sarmaaya, pakbiz) as ints."""
    driver = start_browser()
    block_ads(driver)
    driver.set_page_load_timeout(PAGE_WAIT)
    missing_proofs.clear()
    try:
        try:
            driver.get(core.URLS[0])
        except TimeoutException:
            pass
        sarmaaya = core.read_sarmaaya(driver)
        proof_sarmaaya = try_capture_proof(
            driver,
            "//table[.//th[normalize-space()='Gold Rate'] "
            "and .//th[normalize-space()='24K Gold']]"
            "//tr[td[normalize-space()='Per 10 Gram']]",
            "Sarmaaya",
        )

        try:
            driver.get(core.URLS[1])
        except TimeoutException:
            pass
        pakbiz = core.read_pakbiz(driver)
        proof_pakbiz = try_capture_proof(
            driver,
            "//td[normalize-space()='24K']/ancestor::tr[1]",
            "PakBiz",
        )
        images = [i for i in (proof_sarmaaya, proof_pakbiz) if i is not None]
        if len(images) == 2:
            save_combined_proof(images)
        elif images:  # separate name, so an earlier complete proof is not replaced
            save_combined_proof(images, "Gold Rate Proof (incomplete).png")
    finally:
        driver.quit()
    return int(sarmaaya.replace(",", "")), int(pakbiz.replace(",", ""))


def weekly_average(today_avg):
    """Average of daily averages for this Mon-Sun week, counting today's live average."""
    today = datetime.now().date()
    monday = today - timedelta(days=today.weekday())
    sunday = monday + timedelta(days=6)
    days = {}
    try:
        wb = openpyxl.load_workbook(LOG_FILE, read_only=True)
        ws = wb[LOG_SHEET] if LOG_SHEET in wb.sheetnames else wb.active
        for date, f, p in (
            (r[1], r[3], r[4])
            for r in ws.iter_rows(min_row=2, max_col=5, values_only=True)
        ):
            if (
                isinstance(date, datetime)
                and monday <= date.date() <= sunday
                and isinstance(f, (int, float))
                and isinstance(p, (int, float))
            ):
                days[date.date()] = (f + p) / 2
        wb.close()
    except FileNotFoundError:
        pass
    days[today] = today_avg
    return sum(days.values()) / len(days)


SAME_RATE_DAYS = 6


def same_rate_alerts(sarmaaya, pakbiz):
    """Warnings for any source unchanged for SAME_RATE_DAYS or more days in a row."""
    rates = {}
    try:
        wb = openpyxl.load_workbook(LOG_FILE, read_only=True)
        ws = wb[LOG_SHEET]
        for r in ws.iter_rows(min_row=2, max_col=5, values_only=True):
            if (
                isinstance(r[1], datetime)
                and isinstance(r[3], (int, float))
                and isinstance(r[4], (int, float))
            ):
                rates[r[1].date()] = (r[3], r[4])
        wb.close()
    except FileNotFoundError:
        pass
    rates[datetime.now().date()] = (sarmaaya, pakbiz)
    history = [rates[d] for d in sorted(rates)]

    alerts = []
    for i, name in enumerate(("Sarmaaya PK", "PakBiz")):
        values = [h[i] for h in history]
        run = 0
        for v in reversed(values):
            if v != values[-1]:
                break
            run += 1
        if run >= SAME_RATE_DAYS:
            alerts.append(
                f"{name} has shown the same rate ({values[-1]:,}) for {run} days in a row."
            )
    return alerts


GOLD, GOLD_HOVER = "#B8860B", "#9A6F08"
GREEN, RED, ORANGE = "#2E7D32", "#C62828", "#E65100"
FONT = "Segoe UI"

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


# --------------------------------------------------
# PORTAL STATUS WINDOW
# --------------------------------------------------

# Status visual config
STATUS_CONFIG = {
    "pending": {"label": "Pending", "color": "#9E9E9E", "icon": "●"},
    "processing": {"label": "Processing", "color": "#F9A825", "icon": "●"},
    "success": {"label": "Success", "color": "#2E7D32", "icon": "●"},
    "failed": {"label": "Failed", "color": "#C62828", "icon": "●"},
}


class StatusWindow(ctk.CTkToplevel):
    """Live portal submission status dashboard.

    Stays open after all portals finish so the user can retry failed ones.
    """

    W, H = 500, 420

    def __init__(self, master, gold_rate: int, portal_names: list[str]):
        super().__init__(master)
        self.gold_rate = gold_rate
        self.portal_names = portal_names

        # Map portal name → current status info
        self._statuses: dict[str, dict] = {
            name: {"status": "pending", "error": ""} for name in portal_names
        }
        # Section names parallel to portal_names (loaded after portals module)
        self._section_map: dict[str, str] = {}  # portal_name → section key

        self.title("Portal Submission Status")
        self.configure(fg_color="#F4F1EA")
        self.resizable(False, False)
        x = (self.winfo_screenwidth() - self.W) // 2
        y = (self.winfo_screenheight() - self.H) // 3
        self.geometry(f"{self.W}x{self.H}+{x}+{y}")
        self.attributes("-topmost", True)

        self._build_ui()
        self._run_portals()

    # ── UI construction ──────────────────────────────────────────

    def _build_ui(self):
        # Header
        header = ctk.CTkFrame(self, fg_color="#1A1A2E", corner_radius=0, height=60)
        header.pack(fill="x")
        header.pack_propagate(False)
        ctk.CTkLabel(
            header,
            text="Portal Submission",
            font=(FONT, 16, "bold"),
            text_color="white",
        ).pack(side="left", padx=20, pady=16)
        ctk.CTkLabel(
            header,
            text=f"Rate: {self.gold_rate:,}",
            font=(FONT, 14),
            text_color=GOLD,
        ).pack(side="right", padx=20, pady=16)

        # Portal cards container
        self._cards_frame = ctk.CTkFrame(self, fg_color="#F4F1EA")
        self._cards_frame.pack(fill="both", expand=True, padx=20, pady=(16, 8))

        self._cards: dict[str, dict] = {}
        for name in self.portal_names:
            self._cards[name] = self._make_portal_card(self._cards_frame, name)

        # Bottom bar
        bottom = ctk.CTkFrame(self, fg_color="#F4F1EA")
        bottom.pack(fill="x", padx=20, pady=(0, 16))

        self._summary_label = ctk.CTkLabel(
            bottom, text="", font=(FONT, 12), text_color="#555"
        )
        self._summary_label.pack(side="left")

        self._retry_btn = ctk.CTkButton(
            bottom,
            text="Retry Failed",
            command=self._retry_failed,
            height=36,
            corner_radius=8,
            font=(FONT, 13, "bold"),
            fg_color=ORANGE,
            hover_color="#BF360C",
            state="disabled",
        )
        self._retry_btn.pack(side="right")

        self._close_btn = ctk.CTkButton(
            bottom,
            text="Close",
            command=self.destroy,
            height=36,
            corner_radius=8,
            font=(FONT, 13),
            fg_color="#757575",
            hover_color="#424242",
        )
        self._close_btn.pack(side="right", padx=(0, 8))

    def _make_portal_card(self, parent, name: str) -> dict:
        """Build one portal status card and return refs to its dynamic widgets."""
        card = ctk.CTkFrame(parent, fg_color="white", corner_radius=12, height=72)
        card.pack(fill="x", pady=5)
        card.pack_propagate(False)

        # Icon badge
        icon_lbl = ctk.CTkLabel(
            card,
            text=STATUS_CONFIG["pending"]["icon"],
            font=(FONT, 22, "bold"),
            text_color=STATUS_CONFIG["pending"]["color"],
            width=44,
        )
        icon_lbl.place(x=14, y=12)

        # Portal name
        ctk.CTkLabel(
            card,
            text=name,
            font=(FONT, 14, "bold"),
            text_color="#222",
            anchor="w",
        ).place(x=58, y=12)

        # Status pill
        status_lbl = ctk.CTkLabel(
            card,
            text="Pending",
            font=(FONT, 12, "bold"),
            text_color=STATUS_CONFIG["pending"]["color"],
            anchor="w",
        )
        status_lbl.place(x=58, y=36)

        # Error detail (hidden until needed)
        error_lbl = ctk.CTkLabel(
            card,
            text="",
            font=(FONT, 11),
            text_color="#C62828",
            anchor="w",
            wraplength=360,
        )
        error_lbl.place(x=58, y=50)

        return {
            "card": card,
            "icon": icon_lbl,
            "status": status_lbl,
            "error": error_lbl,
        }

    # ── Status update (called from background thread via after()) ──

    def _apply_status(self, name: str, status: str, error: str = ""):
        """Update a portal card's visual state. Must be called on the main thread."""
        cfg = STATUS_CONFIG.get(status, STATUS_CONFIG["pending"])
        widgets = self._cards.get(name)
        if not widgets:
            return

        widgets["icon"].configure(text=cfg["icon"], text_color=cfg["color"])
        widgets["status"].configure(text=cfg["label"], text_color=cfg["color"])

        if error:
            # Reposition status label up a touch and show error below
            widgets["status"].place(x=58, y=30)
            widgets["error"].configure(text=error)
        else:
            widgets["status"].place(x=58, y=36)
            widgets["error"].configure(text="")

        # Pulse card border colour for processing
        border_color = "#E3F2FD" if status == "processing" else "white"
        widgets["card"].configure(fg_color=border_color)

        self._statuses[name] = {"status": status, "error": error}
        self._refresh_summary()

    def _refresh_summary(self):
        total = len(self.portal_names)
        done = sum(
            1 for v in self._statuses.values() if v["status"] in ("success", "failed")
        )
        fails = sum(1 for v in self._statuses.values() if v["status"] == "failed")
        ok = sum(1 for v in self._statuses.values() if v["status"] == "success")

        if done < total:
            self._summary_label.configure(
                text=f"Processing… ({done}/{total} done)", text_color="#555"
            )
            self._retry_btn.configure(state="disabled")
        else:
            if fails == 0:
                self._summary_label.configure(
                    text=f"All {total} portals submitted successfully ✓",
                    text_color=GREEN,
                )
                self._retry_btn.configure(state="disabled")
            else:
                self._summary_label.configure(
                    text=f"{ok} succeeded · {fails} failed", text_color=RED
                )
                self._retry_btn.configure(state="normal")

    # ── Background automation ────────────────────────────────────

    def _run_portals(self, sections_to_run=None):
        """Kick off portal automation in a background thread."""
        import portals

        # Build section_map once (name → section key from config)
        if not self._section_map:
            try:
                config, all_sections = portals.load_config()
                for sec in all_sections:
                    self._section_map[config[sec]["name"]] = sec
            except Exception:
                pass  # will surface as individual portal errors

        def callback(portal_name, status, error=""):
            # Schedule the GUI update on the main thread
            self.after(0, self._apply_status, portal_name, status, error)

        def worker():
            try:
                portals.run_portals(
                    self.gold_rate,
                    status_callback=callback,
                    sections_to_run=sections_to_run,
                )
            except Exception as exc:
                logging.error("Portal automation error: %s", exc)

        threading.Thread(target=worker, daemon=False).start()

    def _retry_failed(self):
        """Re-run only the portals that failed."""
        failed_names = [
            name for name, v in self._statuses.items() if v["status"] == "failed"
        ]
        if not failed_names:
            return

        # Map portal names back to their section keys
        sections = [
            self._section_map[name]
            for name in failed_names
            if name in self._section_map
        ]

        # Reset their cards to pending
        for name in failed_names:
            self._apply_status(name, "pending")

        self._retry_btn.configure(state="disabled")
        self._run_portals(sections_to_run=sections)


# --------------------------------------------------
# MAIN APP
# --------------------------------------------------


class App(ctk.CTk):
    W, H = 420, 520

    def __init__(self):
        super().__init__()
        self.title("Gold Rate - 24K / 10 G")
        self.configure(fg_color="#F4F1EA")
        self.resizable(False, False)
        x, y = (self.winfo_screenwidth() - self.W) // 2, (
            self.winfo_screenheight() - self.H
        ) // 3
        self.geometry(f"{self.W}x{self.H}+{x}+{y}")
        self.limit = load_settings()
        self.user = getpass.getuser()
        self.results = queue.Queue()
        self.frame = None
        self.show_loading()

    def new_frame(self, title, subtitle=""):
        if self.frame:
            self.frame.destroy()
        self.frame = ctk.CTkFrame(self, fg_color="white", corner_radius=16)
        self.frame.pack(fill="both", expand=True, padx=20, pady=20)
        ctk.CTkLabel(
            self.frame,
            text="24K / 10 G GOLD RATE",
            font=(FONT, 12, "bold"),
            text_color=GOLD,
        ).pack(pady=(24, 0))
        ctk.CTkLabel(
            self.frame, text=title, font=(FONT, 24, "bold"), text_color="#222"
        ).pack()
        if subtitle:
            ctk.CTkLabel(
                self.frame, text=subtitle, font=(FONT, 12), text_color="#777"
            ).pack(pady=(2, 0))
        return self.frame

    def button(self, parent, text, command):
        return ctk.CTkButton(
            parent,
            text=text,
            command=command,
            height=42,
            corner_radius=10,
            font=(FONT, 14, "bold"),
            fg_color=GOLD,
            hover_color=GOLD_HOVER,
        )

    # ---- screen 1: loading ----
    def show_loading(self):
        f = self.new_frame("Please wait", "Fetching today's rates...")
        bar = ctk.CTkProgressBar(
            f, mode="indeterminate", width=260, progress_color=GOLD
        )
        bar.pack(pady=(110, 14))
        bar.start()
        ctk.CTkLabel(
            f, text="This can take a few minutes if a website is slow.", font=(FONT, 12), text_color="#888"
        ).pack()
        threading.Thread(target=self.worker, daemon=True).start()
        self.after(300, self.poll)

    def worker(self):
        for attempt in (1, 2):
            try:
                self.results.put(("ok", fetch_rates()))
                return
            except Exception as exc:
                text = str(exc) or repr(exc)
                log_error(attempt)
                if attempt == 2:
                    if any(
                        k in text
                        for k in (
                            "ERR_INTERNET_DISCONNECTED",
                            "ERR_NAME_NOT_RESOLVED",
                            "ERR_CONNECTION",
                            "ERR_PROXY",
                            "ERR_TIMED_OUT",
                        )
                    ):
                        text = "No internet connection. Please check your internet and click Retry."
                    else:
                        text = text.splitlines()[0]
                    self.results.put(("error", text))

    def poll(self):
        try:
            kind, data = self.results.get_nowait()
        except queue.Empty:
            self.after(300, self.poll)
            return
        if kind == "ok":
            try:
                core.log_to_excel(str(data[0]), str(data[1]))
            except SetupError as exc:
                messagebox.showwarning(
                    "Not saved yet",
                    f"{exc}\n\nIt will be saved when you click Submit.",
                )
            self.show_rates(*data)
            if missing_proofs:
                messagebox.showwarning(
                    "Proof photo missing",
                    "The rates are fine, but the proof photo could not be taken for: "
                    f"{', '.join(missing_proofs)}.\n\nPlease take it yourself.",
                )
            alerts = same_rate_alerts(*data)
            if alerts:
                self.after(300, lambda: self.show_temporary_alert("\n\n".join(alerts)))
        elif messagebox.askretrycancel("Could not get rates", data):
            self.show_loading()
        else:
            self.destroy()

    def show_temporary_alert(self, message):
        """Show a temporary warning without blocking the automation."""
        popup = ctk.CTkToplevel(self)
        popup.title("Same rate Alert")
        popup.geometry("400x150")
        popup.resizable(False, False)
        popup.attributes("-topmost", True)

        ctk.CTkLabel(
            popup,
            text=" Same rate Alert",
            font=(FONT, 18, "bold"),
            text_color="#C62828",
            wraplength=360,
            justify="center",
        ).pack(pady=(20, 8))
        self.after(10000, popup.destroy)

        ctk.CTkLabel(
            popup,
            text=message + "\n\nPlease check that the website is updating.",
            font=(FONT, 13),
            wraplength=440,
            justify="center",
        ).pack(padx=20, pady=8)

        popup.after(10000, popup.destroy)

    # ---- screen 2: rates + submit ----
    def show_rates(self, sarmaaya, pakbiz):
        average = (Decimal(sarmaaya) + Decimal(pakbiz)) / 2
        average = int(average.quantize(Decimal(1), rounding=ROUND_HALF_UP))
        weekly = int(round(weekly_average(average)))
        diff = average - weekly
        self.needs_manual = abs(diff) > self.limit
        self.data = dict(
            sarmaaya=sarmaaya,
            pakbiz=pakbiz,
            average=average,
            weekly=weekly,
            diff=diff,
        )
        color = RED if self.needs_manual else GREEN

        f = self.new_frame("Today's Rates", datetime.now().strftime("%A, %d %B %Y"))
        card = ctk.CTkFrame(f, fg_color="#FAF7F0", corner_radius=12)
        card.pack(fill="x", padx=24, pady=(14, 10))
        rows = [
            ("Sarmaaya PK rate", sarmaaya, "#222"),
            ("PakBiz rate", pakbiz, "#222"),
            ("Average", average, GOLD),
            ("Weekly Avg", weekly, "#222"),
            ("Difference", diff, color),
        ]
        for i, (label, value, c) in enumerate(rows):
            card.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(card, text=label, font=(FONT, 13), text_color="#666").grid(
                row=i, column=0, sticky="w", padx=(16, 0), pady=5
            )
            shown = (
                f"({-value:,})" if label == "Difference" and value < 0 else f"{value:,}"
            )
            ctk.CTkLabel(card, text=shown, font=(FONT, 15, "bold"), text_color=c).grid(
                row=i, column=1, sticky="e", padx=16
            )

        note = (
            f"Difference is above {self.limit:,}. Enter your own rate."
            if self.needs_manual
            else f"Difference is within {self.limit:,}. Just click Submit."
        )
        ctk.CTkLabel(f, text=note, font=(FONT, 12, "bold"), text_color=color).pack(
            pady=(4, 6)
        )
        self.manual = ctk.CTkEntry(
            f,
            placeholder_text="Your rate (optional)",
            height=42,
            width=290,
            corner_radius=10,
            justify="center",
        )
        self.manual.pack(pady=6)
        self._submit_btn = self.button(f, "Submit", self.submit)
        self._submit_btn.pack(padx=45, pady=(10, 0), fill="x")
        if self.needs_manual:
            self.manual.focus()
            self.bind("<Return>", lambda e: self.submit())

    # ---- screen 3: submit → open status window, keep dashboard ----
    def submit(self):
        d = self.data
        text = self.manual.get().replace(",", "").strip()
        if text:
            if not re.fullmatch(r"\d+", text):
                messagebox.showerror(
                    "Rate needed", "Enter your own rate as a whole number."
                )
                return
            final, manual = int(text), "Yes"
        else:
            final, manual = d["average"], "No"

        # Save to Excel log.
        try:
            core.log_to_excel(
                str(d["sarmaaya"]),
                str(d["pakbiz"]),
                extra={
                    "Final rate": final,
                    "Manual rate": manual,
                    "Submitted by": self.user,
                },
            )
        except SetupError as exc:
            messagebox.showerror("Could not save", str(exc))
            return

        # Open the status window (keeps the main window alive underneath it)
        self._open_status_window(final)

        # Also fire the emailer in the background (unchanged from original)
        self._launch_email(final)

    def _open_status_window(self, gold_rate: int):
        """Resolve portal names from config and open the live status window."""

        self.manual.configure(state="disabled")
        self._submit_btn.configure(state="disabled", text="Submitted ✓")

        import portals

        try:
            config, portal_sections = portals.load_config()
            portal_names = [config[sec]["name"] for sec in portal_sections]
        except Exception as exc:
            messagebox.showerror(
                "Config error",
                f"Could not read portal names from config.ini:\n{exc}",
            )
            return

        StatusWindow(self, gold_rate, portal_names)

    def _launch_email(self, gold_rate: int):
        """Send the daily email in a background thread (unchanged behaviour)."""

        def run_email():
            try:
                from emailer import send_email

                send_email(gold_rate)
            except Exception as exc:
                logging.error("Email failed: %s", exc)

        threading.Thread(target=run_email, daemon=False).start()


# --------------------------------------------------
# ENTRY POINTS
# --------------------------------------------------


def self_test():
    import sys
    import traceback

    out = BASE / "test_output.txt"
    try:
        out.write_text(f"rates: {fetch_rates()}", encoding="utf-8")
    except BaseException:
        out.write_text(traceback.format_exc(), encoding="utf-8")


def main():
    import sys

    if "--test" in sys.argv:
        return self_test()
    try:
        App().mainloop()
    except SetupError as exc:
        messagebox.showerror("Setup problem", str(exc))


if __name__ == "__main__":
    import traceback

    try:
        main()
    except Exception:
        traceback.print_exc()
        input("Press Enter to close...")
