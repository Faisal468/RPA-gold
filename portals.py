import configparser
import logging
import sys
import time as clock
from datetime import datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# --------------------------------------------------
# PATHS AND SETTINGS
# --------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "config.ini"



def find_browser_file(folder, exe):
    """Look next to the exe first, then beside the code (_internal in the exe).

    Unzipping often nests the folder twice, so both layouts are accepted.
    """
    roots = [BASE_DIR]
    if getattr(sys, "frozen", False):
        roots.insert(0, Path(sys.executable).parent)
    for root in roots:
        base = root / "Browser" / folder
        for file in (base / exe, base / folder / exe):
            if file.is_file():
                return file
    return roots[0] / "Browser" / folder / exe  # reported as not found

LOG_DIR = BASE_DIR / "logs"
LOG_DIR.mkdir(parents=True, exist_ok=True)

LOG_FILE = LOG_DIR / "portal.log"
WAIT_TIME = 20
PORTAL1_SUBMIT_XPATH = (
    '//*[@id="mat-tab-content-0-0"]/div/app-screen-toolbar'
    "/div/mat-toolbar/div/button[4]/span[2]"
)


# --------------------------------------------------
# LOGGING
# --------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------


def load_config():
    """Load and validate portal configuration."""

    if not CONFIG_FILE.is_file():
        raise FileNotFoundError(f"Configuration file not found: {CONFIG_FILE}")

    config = configparser.ConfigParser()
    config.read(CONFIG_FILE, encoding="utf-8")

    portal_sections = [
        section for section in config.sections() if section.upper().startswith("PORTAL")
    ]

    if not portal_sections:
        raise ValueError(
            "No portal sections found in config.ini. "
            "Use section names such as [PORTAL1], [PORTAL2], and [PORTAL3]."
        )

    required_keys = (
        "name",
        "url",
        "username",
        "password",
        "username_selector",
        "password_selector",
        "login_selector",
    )

    for section in portal_sections:
        for key in required_keys:
            if not config.has_option(section, key):
                raise ValueError(f"Missing '{key}' in [{section}] in config.ini.")
            if not config.get(section, key).strip():
                raise ValueError(f"'{key}' is empty in [{section}] in config.ini.")

    logging.info("Loaded configuration for %s portal(s).", len(portal_sections))
    return config, portal_sections


# --------------------------------------------------
# BROWSER
# --------------------------------------------------


def create_browser():
    """Start Chrome using the bundled browser and driver."""

    chrome_exe = find_browser_file("chrome-win64", "chrome.exe")
    driver_exe = find_browser_file("chromedriver-win64", "chromedriver.exe")

    if not chrome_exe.is_file():
        raise FileNotFoundError(f"Chrome executable not found: {chrome_exe}")
    if not driver_exe.is_file():
        raise FileNotFoundError(f"ChromeDriver not found: {driver_exe}")

    options = webdriver.ChromeOptions()
    options.binary_location = str(chrome_exe)

    service = Service(executable_path=str(driver_exe))
    driver = webdriver.Chrome(service=service, options=options)
    driver.maximize_window()
    driver.implicitly_wait(0)

    logging.info("Chrome started successfully.")
    return driver


# --------------------------------------------------
# LOGIN
# --------------------------------------------------


def login_to_portal(driver, settings):
    """Log into a portal using its configured selectors."""

    name = settings["name"].strip()
    url = settings["url"].strip()
    wait = WebDriverWait(driver, WAIT_TIME)

    logging.info("Opening %s: %s", name, url)
    driver.get(url)

    username_field = wait.until(
        EC.visibility_of_element_located(
            (By.XPATH, settings["username_selector"].strip())
        )
    )
    password_field = wait.until(
        EC.visibility_of_element_located(
            (By.XPATH, settings["password_selector"].strip())
        )
    )

    username_field.clear()
    username_field.send_keys(settings["username"])
    password_field.clear()
    password_field.send_keys(settings["password"])

    wait.until(
        EC.element_to_be_clickable((By.XPATH, settings["login_selector"].strip()))
    ).click()

    logging.info("Login form submitted for %s.", name)


# --------------------------------------------------
# SHARED HELPERS
# --------------------------------------------------


def click_xpath(driver, xpath, description):
    """Wait for an element to become clickable and click it."""

    wait = WebDriverWait(driver, WAIT_TIME)
    wait.until(
        EC.element_to_be_clickable((By.XPATH, xpath)),
        f"Could not find: {description}",
    ).click()
    logging.info("Clicked: %s", description)


def enter_input_value(driver, xpath, value, description):
    """Replace an input's value without submitting its form."""

    wait = WebDriverWait(driver, WAIT_TIME)
    field = wait.until(
        EC.element_to_be_clickable((By.XPATH, xpath)),
        f"Could not find: {description}",
    )
    field.click()
    field.send_keys(Keys.CONTROL, "a")
    field.send_keys(str(value))
    logging.info("Entered %s: %s", description, value)
    return field


# --------------------------------------------------
# PORTAL 1: GOLD PARAMETERS
# --------------------------------------------------


def update_portal1_gold_parameters(driver, gold_rate):
    """Navigate to Gold Parameter, enter today's date, press Enter, enter gold rate."""

    logging.info("Starting Portal 1 Gold Parameters workflow.")

    click_xpath(driver, '//button[@id="menu"]', "Main menu")
    click_xpath(
        driver, "//span[contains(text(), 'Collateral Menu')]", "Collateral Menu"
    )
    click_xpath(
        driver, "//span[contains(text(), 'Collateral Creation')]", "Collateral Creation"
    )
    click_xpath(driver, "//a[contains(text(), 'Gold Parameter')]", "Gold Parameter")

    date_xpath = '//input[@id="EB-MMBL-H-GLD-DLY-RATE-PARAMETER2C"]'
    run_date = datetime.now().strftime("%Y%m%d")

    field = enter_input_value(driver, date_xpath, run_date, "Gold Parameter date")
    field.send_keys(Keys.ENTER)
    logging.info("Pressed Enter on Gold Parameter date field.")

    rate_field = enter_input_value(
        driver, '//input[@id="GOLD-RATE-1"]', gold_rate, "Gold Rate 1"
    )
    rate_field.send_keys(Keys.TAB)  # let the page register the value
    clock.sleep(2)

    # Never submit unless the box holds exactly the intended rate.
    shown = (rate_field.get_attribute("value") or "").replace(",", "").strip()
    try:
        matches = Decimal(shown) == Decimal(gold_rate)
    except InvalidOperation:
        matches = False
    if not matches:
        raise ValueError(
            f"Not submitted: the rate box shows '{shown}' instead of {gold_rate}"
        )

    click_xpath(driver, PORTAL1_SUBMIT_XPATH, "T24 Submit button")
    clock.sleep(5)  # give T24 time to send it before the next portal opens

    logging.info(
        "Portal 1 Submit clicked. Date: %s | Rate: %s. Check T24 for the result.",
        run_date,
        gold_rate,
    )


# --------------------------------------------------
# PORTAL 2: GOLD RATE AND DATE RANGE
# --------------------------------------------------


def format_portal_datetime(field, value):
    """Format a datetime based on the HTML input type."""

    input_type = (field.get_attribute("type") or "text").lower()

    if input_type == "datetime-local":
        return value.strftime("%Y-%m-%dT%H:%M")
    if input_type == "date":
        return value.strftime("%Y-%m-%d")
    if input_type == "time":
        return value.strftime("%H:%M")
    return value.strftime("%m/%d/%Y, %H:%M")


def enter_datetime_field(driver, xpath, value, description):
    """Enter a datetime using the input's supported HTML format."""

    wait = WebDriverWait(driver, WAIT_TIME)
    field = wait.until(EC.element_to_be_clickable((By.XPATH, xpath)))
    formatted_value = format_portal_datetime(field, value)
    field.click()
    field.send_keys(Keys.CONTROL, "a")
    field.send_keys(formatted_value)
    logging.info("Entered %s: %s", description, formatted_value)


def update_portal2_gold_rate(driver, portal_name, gold_rate):
    """Portal 2 workflow: Add Today Gold Rate with date range."""

    logging.info("Starting %s Gold Rate workflow.", portal_name)

    WebDriverWait(driver, WAIT_TIME).until(
        EC.element_to_be_clickable(
            (By.XPATH, "//span[contains(text(), 'Add Today Gold Rate')]")
        )
    ).click()
    logging.info("Clicked: Add Today Gold Rate")

    run_datetime = datetime.now()
    start_datetime = run_datetime
    end_datetime = datetime.combine(run_datetime.date() + timedelta(days=1), time(8, 0))

    logging.info("Using Gold Rate: %s", gold_rate)

    rate_field = enter_input_value(
        driver, '//input[@id="GoldRate"]', gold_rate, "Gold Rate"
    )

    date_fields = []
    for field_id, value in (("StartDate", start_datetime), ("EndDate", end_datetime)):
        field = driver.find_element(By.ID, field_id)
        text = format_portal_datetime(field, value)  # matches the input's type
        driver.execute_script(
            "arguments[0].value = arguments[1];"
            "arguments[0].dispatchEvent(new Event('input', {bubbles: true}));"
            "arguments[0].dispatchEvent(new Event('change', {bubbles: true}));",
            field,
            text,
        )
        logging.info("%s set via JS: %s", field_id, text)
        date_fields.append((field_id, field, text))

    clock.sleep(2)

    # Never submit unless all three boxes hold the intended values.
    shown_rate = (rate_field.get_attribute("value") or "").replace(",", "").strip()
    try:
        rate_ok = Decimal(shown_rate) == Decimal(gold_rate)
    except InvalidOperation:
        rate_ok = False
    wrong = [] if rate_ok else ["Gold Rate"]
    wrong += [
        field_id
        for field_id, field, text in date_fields
        if field.get_attribute("value") != text
    ]
    if wrong:
        raise ValueError(f"Not submitted: wrong value in {', '.join(wrong)}")

    click_xpath(driver, '//button[@type="submit"]', f"{portal_name} Submit button")
    clock.sleep(5)  # give the portal time to send it before the next one opens

    logging.info(
        "%s Submit clicked. Rate: %s. Check the portal for the result.",
        portal_name,
        gold_rate,
    )


# --------------------------------------------------
# PORTAL 3: GOLD RATE (24k, 10 Gms)
# --------------------------------------------------


def update_portal3_gold_rate(driver, portal_name, gold_rate):
    """Portal 3 workflow: find Gold Rate row, click Edit, enter value via JS."""

    logging.info("Starting %s Gold Rate workflow.", portal_name)

    click_xpath(driver, '//*[@id="kt_header_menu"]/ul/li[2]/a', "Header menu")

    click_xpath(
        driver,
        "//span[contains(text(), 'Gold Rate (24k, 10 Gms)')]",
        "Gold Rate (24k, 10 Gms) row",
    )

    click_xpath(driver, "//button[text()='Edit']", "Edit button")

    wait = WebDriverWait(driver, WAIT_TIME)
    field = wait.until(
        EC.presence_of_element_located((By.XPATH, '//input[@name="defaultValue"]'))
    )

    driver.execute_script("arguments[0].scrollIntoView(true);", field)
    driver.execute_script("arguments[0].click();", field)
    driver.execute_script("arguments[0].value = '';", field)
    field.clear()
    field.send_keys(str(gold_rate))

    field.send_keys(Keys.TAB)  # let the page register the value
    clock.sleep(2)

    # Never submit unless the box holds exactly the intended rate.
    shown = (field.get_attribute("value") or "").replace(",", "").strip()
    try:
        matches = Decimal(shown) == Decimal(gold_rate)
    except InvalidOperation:
        matches = False
    if not matches:
        raise ValueError(
            f"Not submitted: the rate box shows '{shown}' instead of {gold_rate}"
        )

    click_xpath(driver, '//button[@type="submit"]', f"{portal_name} Submit button")
    clock.sleep(5)  # let the list refresh with the new value

    # The check box can be hidden behind its styled label, so click it with JS.
    checkbox = wait.until(
        EC.presence_of_element_located(
            (
                By.XPATH,
                '//*[@id="kt_content"]/div/div/div[1]/div[2]/div[1]'
                "/table/tbody/tr/td[1]/label/input",
            )
        )
    )
    if not checkbox.is_selected():
        driver.execute_script("arguments[0].click();", checkbox)
    if not checkbox.is_selected():
        raise ValueError("Rate submitted, but the check box could not be ticked")
    logging.info("Ticked the check box.")

    click_xpath(
        driver,
        '//*[@id="kt_content"]/div/div/div[1]/div[1]/div[2]/button',
        "Maker checker",
    )
    click_xpath(
        driver,
        '//*[@id="kt_body"]/div[6]/div/div/div/div[1]/div[2]/button[1]/span',
        "Send for approval",
    )
    clock.sleep(5)

    logging.info(
        "%s Gold Rate %s sent for approval. Check the portal for the result.",
        portal_name,
        gold_rate,
    )


# --------------------------------------------------
# CORE WORKFLOW — called from app.py with the final rate
# --------------------------------------------------


def run_portals(gold_rate: int, status_callback=None, sections_to_run=None):
    """Run the full portal workflow with the given gold rate.

    Args:
        gold_rate:        The gold rate to submit to every portal.
        status_callback:  Optional callable(portal_name, status, error_msg).
                          status is one of: "processing", "success", "failed".
                          Called from the background thread — use thread-safe
                          mechanisms (e.g. widget.after()) on the GUI side.
        sections_to_run:  Optional list of section names (e.g. ["PORTAL1", "PORTAL3"])
                          to run only those portals.  None means run all portals.
    """

    def notify(name, status, error=""):
        if status_callback:
            try:
                status_callback(name, status, error)
            except Exception:
                pass  # never let a callback crash the automation

    logging.info("=" * 50)
    logging.info("Starting portal automation with rate: %s", gold_rate)
    if sections_to_run:
        logging.info("Targeting portals: %s", sections_to_run)
    logging.info("=" * 50)

    driver = None
    failed = []
    succeeded = []

    try:
        config, all_portal_sections = load_config()

        # Filter to only the requested sections if given.
        if sections_to_run:
            portal_sections = [
                s
                for s in all_portal_sections
                if s.upper() in [r.upper() for r in sections_to_run]
            ]
        else:
            portal_sections = all_portal_sections

        driver = create_browser()

        for index, section in enumerate(portal_sections):
            settings = config[section]
            portal_name = settings["name"]

            notify(portal_name, "processing")

            if index == 0:
                logging.info("Opening first portal in the initial tab.")
            else:
                driver.switch_to.new_window("tab")

            logging.info("Processing %s.", portal_name)

            # ── login ──────────────────────────────────────────────
            try:
                login_to_portal(driver, settings)
            except Exception as exc:
                if isinstance(exc, TimeoutException):
                    error_msg = "Login page did not load or its fields were not found."
                else:
                    error_msg = f"Login failed: {str(exc).splitlines()[0]}"
                logging.error(
                    "Login failed for %s: %s — skipping portal.", portal_name, exc
                )
                failed.append(portal_name)
                notify(portal_name, "failed", error_msg)
                continue  # move to next portal

            # ── workflow ───────────────────────────────────────────
            section_name = section.upper()
            try:
                if section_name == "PORTAL1":
                    update_portal1_gold_parameters(driver, gold_rate)

                elif section_name == "PORTAL2":
                    update_portal2_gold_rate(driver, portal_name, gold_rate)

                elif section_name == "PORTAL3":
                    update_portal3_gold_rate(driver, portal_name, gold_rate)

                succeeded.append(portal_name)
                notify(portal_name, "success")
                logging.info("Finished configured workflow for %s.", portal_name)

            except TimeoutException as exc:
                error_msg = (
                    f"{exc.msg or 'A page element did not appear.'} "
                    "Check that the login worked."
                )
                logging.error(
                    "%s timed out waiting for a page element — skipping portal.",
                    portal_name,
                )
                failed.append(portal_name)
                notify(portal_name, "failed", error_msg)

            except WebDriverException as exc:
                error_msg = f"Browser error: {str(exc).splitlines()[0]}"
                logging.error(
                    "%s browser error: %s — skipping portal.",
                    portal_name,
                    str(exc).splitlines()[0],
                )
                failed.append(portal_name)
                notify(portal_name, "failed", error_msg)

            except Exception as exc:
                error_msg = f"Unexpected error: {str(exc).splitlines()[0]}"
                logging.error(
                    "%s unexpected error: %s — skipping portal.", portal_name, exc
                )
                failed.append(portal_name)
                notify(portal_name, "failed", error_msg)

        # ── summary ────────────────────────────────────────────────
        logging.info("=" * 50)
        logging.info(
            "Portal automation complete. Succeeded: %s | Failed: %s",
            succeeded if succeeded else "none",
            failed if failed else "none",
        )
        logging.info("=" * 50)

    except (FileNotFoundError, ValueError) as exc:
        logging.error("Configuration or file error: %s", exc)
        raise

    except KeyboardInterrupt:
        logging.warning("Script interrupted by the user.")

    finally:
        if driver is not None:
            # driver.quit()
            logging.info("Browser closed.")


# --------------------------------------------------
# STANDALONE RUN (optional, for testing portals alone)
# --------------------------------------------------

if __name__ == "__main__":
    # Standalone run. T24 is really submitted, so the rate must be given by hand:
    # python portals.py <rate>
    # In production, run app.py instead.
    if len(sys.argv) != 2 or not sys.argv[1].isdigit():
        sys.exit("Usage: python portals.py <rate>   (this SUBMITS the rate to T24)")
    run_portals(int(sys.argv[1]))
