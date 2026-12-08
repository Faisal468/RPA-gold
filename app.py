import os

os.environ["SE_AVOID_STATS"] = "true"

import configparser
import getpass
import io
import logging
import queue
import re
import sys
import threading
import time
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from logging.handlers import RotatingFileHandler
from tkinter import messagebox

import customtkinter as ctk
import openpyxl
from PIL import Image
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.common.exceptions import (
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)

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
SETTLE_SECONDS = 5  # pause before a screenshot is tried again
PROOF_ATTEMPTS = 4


missing_proofs = []  # sites whose proof photo failed in the last fetch


def try_capture_proof(driver, row_xpath, name):
    """Like capture_proof, but a failure returns None so the rates are still shown."""
    try:
        logging.info("%s: taking the proof screenshot", name)
        image = capture_proof(driver, row_xpath, name)
        logging.info("%s: proof screenshot taken", name)
        return image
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
        time.sleep(1 if attempt == 1 else SETTLE_SECONDS)  # let the page draw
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
    """Visible Chrome from the browser folder."""
    found = []
    for folder, exe in (
        ("chrome-win64", "chrome.exe"),
        ("chromedriver-win64", "chromedriver.exe"),
    ):
        base = BASE / "browser" / folder
        # Unzipping often nests the folder twice, so accept both layouts.
        for file in (base / exe, base / folder / exe):
            if file.is_file():
                found.append(file)
                break
        else:
            raise SetupError(f"Browser file not found: {base / exe}")
    chrome, driver_exe = found

    options = webdriver.ChromeOptions()
    options.binary_location = str(chrome)
    options.page_load_strategy = "eager"  # do not wait for images and ads
    options.add_argument("--start-maximized")
    options.add_argument("--force-prefers-reduced-motion")
    options.add_argument("--autoplay-policy=user-gesture-required")
    service = Service(executable_path=str(driver_exe))
    service.creation_flags = 0x08000000  # no extra console window for the driver
    return webdriver.Chrome(service=service, options=options)


def setup_log():
    """Write every step and error to app.log, next to the app."""
    handlers = [
        RotatingFileHandler(
            BASE / "app.log", maxBytes=1_000_000, backupCount=3, encoding="utf-8"
        )
    ]
    if sys.stderr:  # there is no console in the windowed exe
        handlers.append(logging.StreamHandler())
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=handlers,
        force=True,
    )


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


VIDEO_URLS = ["*.mp4*", "*.webm*", "*.m3u8*", "*vimeo.com*", "*lottie*"]


def block_ads(driver):
    """Block ads, trackers and videos."""
    try:
        driver.execute_cdp_cmd("Network.enable", {})
        driver.execute_cdp_cmd(
            "Network.setBlockedURLs", {"urls": BLOCKED_URLS + VIDEO_URLS}
        )
    except WebDriverException as exc:
        logging.warning("Could not block ads: %s", exc)


LOADING_LIMIT = 480  # seconds before the loading screen gives up
EMAIL_LIMIT = 120  # seconds before warning that Outlook is not responding


class SiteUnreachable(Exception):
    """A rate website could not be opened or never showed its rate."""


RATE_WAITS = (45, 90)  # seconds for the rate to appear: first load, then a reload


def read_when_ready(driver, reader, seconds):
    """Try to read until the rate appears, as the page may be only partly loaded."""
    deadline = time.time() + seconds
    while True:
        try:
            return reader(driver, seconds)
        # not there yet: missing row, half-filled table or redrawn element
        except (
            NoSuchElementException,
            StaleElementReferenceException,
            AttributeError,
            core.SiteError,
        ):
            if time.time() >= deadline:
                raise
            time.sleep(0.5)


def open_and_read(driver, name, url, reader):
    """Open one website and read its rate, with a clear message if that fails."""
    try:
        for seconds in RATE_WAITS:
            logging.info("%s: opening %s", name, url)
            try:
                try:
                    driver.get(url)
                except TimeoutException:
                    logging.warning("%s: page is slow, reading what has loaded", name)
                logging.info("%s: waiting for the rate", name)
                rate = read_when_ready(driver, reader, seconds)
            except WebDriverException as exc:  # connection error or no rate in time
                if seconds == RATE_WAITS[-1]:
                    raise
                logging.warning("%s: failed, loading again: %s", name, exc.msg)
                continue
            logging.info("%s: rate read: %s", name, rate)
            return rate
    # AttributeError: the page loaded without the expected rate
    except (WebDriverException, AttributeError, core.SiteError) as exc:
        raise SiteUnreachable(
            f"{name} website is not reachable or did not show the rate.\n{url}\n\n"
            "Check your internet and that the website opens, then click Retry."
        ) from exc


def close_browser(driver):
    try:
        driver.quit()
        logging.info("Chrome closed")
    except Exception as exc:
        logging.warning("Chrome did not close cleanly: %s", exc)


def fetch_rates():
    """Read both websites one after the other in a single tab, then close Chrome.

    Opening the second website replaces the first, which keeps memory use low.
    """
    missing_proofs.clear()
    logging.info("Starting Chrome")
    driver = start_browser()
    logging.info("Chrome started")
    try:
        block_ads(driver)
        driver.set_page_load_timeout(PAGE_WAIT)

        sarmaaya = open_and_read(driver, "Sarmaaya", core.URLS[0], core.read_sarmaaya)
        proof_sarmaaya = try_capture_proof(
            driver,
            "//table[.//th[normalize-space()='Gold Rate'] "
            "and .//th[normalize-space()='24K Gold']]"
            "//tr[td[normalize-space()='Per 10 Gram']]",
            "Sarmaaya",
        )

        pakbiz = open_and_read(driver, "PakBiz", core.URLS[1], core.read_pakbiz)
        proof_pakbiz = try_capture_proof(
            driver,
            "//td[normalize-space()='24K']/ancestor::tr[1]",
            "PakBiz",
        )
    finally:
        # Close in the background, so the rates are shown without waiting for it.
        threading.Thread(target=close_browser, args=(driver,)).start()

    images = [i for i in (proof_sarmaaya, proof_pakbiz) if i is not None]
    if len(images) == 2:
        save_combined_proof(images)
    elif images:  # separate name, so an earlier complete proof is not replaced
        save_combined_proof(images, "Gold Rate Proof (incomplete).png")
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
                self.after(200, self._show_failures)

    def _show_failures(self):
        details = "\n\n".join(
            f"{name}: {v['error']}"
            for name, v in self._statuses.items()
            if v["status"] == "failed"
        )
        if details:
            messagebox.showerror(
                "Portal submission failed",
                f"{details}\n\nCheck the portal before using Retry Failed, "
                "so the rate is not submitted twice.",
                parent=self,
            )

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
                logging.exception("Portal automation error: %s", exc)
                reason = (str(exc) or repr(exc)).splitlines()[0]
                self.after(0, self._fail_unfinished, reason)

        threading.Thread(target=worker, daemon=False).start()

    def _fail_unfinished(self, reason):
        """The portal run stopped early: mark every unfinished portal as failed."""
        for name, v in list(self._statuses.items()):
            if v["status"] in ("pending", "processing"):
                self._apply_status(name, "failed", reason)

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
        self.results = queue.Queue()  # a late answer from an old try is ignored
        self.deadline = time.time() + LOADING_LIMIT
        threading.Thread(target=self.worker, args=(self.results,), daemon=True).start()
        self.after(300, self.poll)

    def worker(self, results):
        for attempt in (1, 2):
            try:
                rates = fetch_rates()
                logging.info(
                    "RESULT rates: SUCCESS. Sarmaaya %s, PakBiz %s. Missing proof: %s",
                    rates[0],
                    rates[1],
                    ", ".join(missing_proofs) or "none",
                )
                results.put(("ok", rates))
                return
            except Exception as exc:
                text = str(exc) or repr(exc)
                logging.exception("Fetching rates failed (attempt %d)", attempt)
                if isinstance(exc, SiteUnreachable):  # tell the user straight away
                    logging.error("RESULT rates: FAILED. %s", text.splitlines()[0])
                    results.put(("error", text))
                    return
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
                    logging.error("RESULT rates: FAILED. %s", text)
                    results.put(("error", text))

    def poll(self):
        try:
            kind, data = self.results.get_nowait()
        except queue.Empty:
            if time.time() < self.deadline:
                self.after(300, self.poll)
                return
            logging.error("RESULT rates: FAILED. No answer within the time limit")
            kind, data = "error", (
                "Getting the rates is taking too long. Chrome or a website is not "
                "responding.\n\nClose the Chrome window opened by this app, then "
                "click Retry. Details are in app.log."
            )
        if kind == "ok":
            try:
                core.log_to_excel(str(data[0]), str(data[1]))
            except Exception as exc:
                logging.exception("RESULT Excel: FAILED after fetching rates")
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
        except Exception as exc:
            logging.exception("RESULT Excel: FAILED. %s", exc)
            messagebox.showerror(
                "Could not save",
                f"The Excel log could not be saved, so nothing was submitted.\n\n{exc}",
            )
            return
        logging.info(
            "RESULT Excel: SUCCESS. Submitted rate %s (manual: %s) by %s",
            final,
            manual,
            self.user,
        )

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
        """Send the daily email in a background thread and report any problem."""

        def run_email():
            try:
                from emailer import send_email

                send_email(gold_rate)
            except Exception as exc:
                logging.exception("Email failed: %s", exc)
                reason = str(exc)
                self.after(0, lambda: self._email_problem(reason))

        thread = threading.Thread(target=run_email, daemon=False)
        thread.start()
        self.after(EMAIL_LIMIT * 1000, lambda: self._check_email(thread))

    def _email_problem(self, reason):
        messagebox.showerror(
            "Email NOT sent",
            f"The gold rate email was not sent.\n\nReason: {reason}\n\n"
            "Check that classic Outlook is open and signed in, "
            "then send today's email yourself.",
        )

    def _check_email(self, thread):
        if thread.is_alive():
            logging.error("Email: Outlook has not responded")
            messagebox.showwarning(
                "Email not confirmed",
                "Outlook is not responding, so the email may not be sent.\n\n"
                "Open Outlook, answer any sign-in window and check Sent Items.",
            )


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
    setup_log()
    logging.info("App started from %s", BASE)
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
