import configparser
import logging
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "config.ini"

log = logging.getLogger("emailer")


def load_email_config():
    """Load email settings from config.ini."""
    parser = configparser.ConfigParser(interpolation=None)
    if not parser.read(CONFIG_FILE, encoding="utf-8"):
        raise FileNotFoundError(f"Cannot find {CONFIG_FILE}")

    if not parser.has_section("email"):
        raise ValueError("No [email] section found in config.ini.")

    return parser


def build_html(gold_rate: int, cfg: configparser.ConfigParser) -> str:
    """Build the email HTML body with the gold rate injected."""

    date_str = datetime.now().strftime("%d %b %Y")
    unit = cfg.get("email", "unit", fallback="10 Grams")
    purity = cfg.get("email", "purity", fallback="24K")
    link = cfg.get("email", "link", fallback="")

    html = f"""<!DOCTYPE html>
      <html>
        <body>

    <p>Dear Team,</p>

    <p>
        Today’s 24K 10-gram gold rate is
        <strong style="color: #000000;">
            Rs: {gold_rate:,} /-
        </strong>
        If the gold rate in the local market is lower than the
        Credit Verification Unit provided rate, Branch can process
        the loan at the lower rate.
    </p>

    <p>
        Regards,
    </p>

       </body>
      </html>"""

    return html


def _parse_addresses(raw: str) -> list[str]:
    """Parse comma or semicolon separated email addresses into a clean list."""
    return [addr.strip() for addr in raw.replace(";", ",").split(",") if addr.strip()]


def send_email(gold_rate: int):
    """Launch Outlook and send the gold rate email."""

    try:
        import win32com.client
    except ImportError:
        raise ImportError("pywin32 is not installed. Run: pip install pywin32")

    cfg = load_email_config()

    if not cfg.getboolean("email", "enabled", fallback=False):
        log.info("Email is disabled in config.ini. Skipping.")
        return

    to_addresses = _parse_addresses(cfg.get("email", "to", fallback=""))
    cc_addresses = _parse_addresses(cfg.get("email", "cc", fallback=""))

    date_str = datetime.now().strftime("%d %b %Y")
    subject = cfg.get("email", "subject", fallback="Daily Gold Rate Update").replace(
        "{{ date }}", date_str
    )

    html_body = build_html(gold_rate, cfg)

    log.info("Launching Outlook...")

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # 0 = olMailItem

    # Add TO recipients one by one.
    for addr in to_addresses:
        recipient = mail.Recipients.Add(addr)
        recipient.Type = 1  # olTo
        log.info("Added TO: %s", addr)

    # Add CC recipients one by one.
    for addr in cc_addresses:
        recipient = mail.Recipients.Add(addr)
        recipient.Type = 2  # olCC
        log.info("Added CC: %s", addr)

    # Resolve all addresses against Outlook's address book.
    if not mail.Recipients.ResolveAll():
        unresolved = []
        for i in range(mail.Recipients.Count):
            r = mail.Recipients.Item(i + 1)
            if not r.Resolved:
                unresolved.append(r.Address)
        raise ValueError(
            f"Outlook could not resolve these addresses: {unresolved}\n"
            "Make sure Outlook is open, signed in, and the addresses are correct."
        )

    mail.Subject = subject
    mail.HTMLBody = html_body
    mail.Send()

    log.info(
        "Email sent successfully. To: %s | Subject: %s",
        to_addresses,
        subject,
    )
