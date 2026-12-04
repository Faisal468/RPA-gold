import configparser
import json
import logging
import re
import sys
import time
from datetime import datetime
from pathlib import Path

# When packed as an exe, config.ini and the thread file sit next to the exe.
BASE_DIR = (
    Path(sys.executable).parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
CONFIG_FILE = BASE_DIR / "config.ini"
# Remembers the email chain. Delete this file to start a new chain.
THREAD_FILE = BASE_DIR / "email_thread.json"
SENT_FOLDER = 5  # olFolderSentMail
SEARCH_LIMIT = 1000  # newest sent items checked for the chain

log = logging.getLogger("emailer")


def load_email_config():
    """Load email settings from config.ini."""
    parser = configparser.ConfigParser(interpolation=None)
    if not parser.read(CONFIG_FILE, encoding="utf-8-sig"):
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


def load_thread():
    """Return the saved email chain details, or None if no chain was started."""
    if not THREAD_FILE.is_file():
        return None
    return json.loads(THREAD_FILE.read_text(encoding="utf-8"))


def save_thread(thread: dict):
    """Write in one step, so an interrupted run never leaves a half-written file."""
    temp = THREAD_FILE.with_suffix(".tmp")
    temp.write_text(json.dumps(thread, indent=2), encoding="utf-8")
    temp.replace(THREAD_FILE)


def sent_folders(namespace):
    """Sent Items of the default mailbox, then of any other mailbox in Outlook."""
    default = namespace.GetDefaultFolder(SENT_FOLDER)
    yield default
    try:
        for store in namespace.Stores:
            try:
                folder = store.GetDefaultFolder(SENT_FOLDER)
                if folder.EntryID != default.EntryID:
                    yield folder
            except Exception:  # this mailbox has no Sent Items
                continue
    except Exception as exc:
        log.warning("Could not check other mailboxes: %s", exc)


def is_in_chain(item, thread: dict) -> bool:
    try:
        if thread.get("conversation_id"):
            return item.ConversationID == thread["conversation_id"]
        # Some mailboxes give no conversation ID: match the conversation subject.
        return item.ConversationTopic == thread.get("conversation_topic")
    except Exception:  # not every item in Sent Items is a normal email
        return False


def find_in_sent(namespace, thread: dict):
    """Return the newest sent email of this chain, or None."""
    for folder in sent_folders(namespace):
        items = folder.Items
        items.Sort("[SentOn]", True)  # newest first
        item = items.GetFirst()
        for _ in range(SEARCH_LIMIT):
            if item is None:
                break
            if is_in_chain(item, thread):
                return item
            item = items.GetNext()
    return None


def find_last_email(namespace, thread: dict):
    """The email to reply to: newest in Sent Items, else the one saved by EntryID."""
    item = find_in_sent(namespace, thread)
    if item is None and thread.get("entry_id"):
        try:
            item = namespace.GetItemFromID(thread["entry_id"], thread["store_id"])
        except Exception as exc:  # pywin32 raises com_error: moved or deleted
            log.warning("Saved email could not be opened: %s", exc)
    if item is None:
        raise ValueError(
            "The earlier Gold Rate email was not found in Outlook, so nothing was sent. "
            f"Restore it to Sent Items, or delete {THREAD_FILE.name} to start a new chain."
        )
    return item


def add_to_reply(html: str, quoted: str) -> str:
    """Put today's message above the earlier emails of the chain."""
    message = re.search(r"<body[^>]*>(.*)</body>", html, re.S | re.I).group(1)
    body_tag = re.search(r"<body[^>]*>", quoted, re.I)
    at = body_tag.end() if body_tag else 0
    return quoted[:at] + message + quoted[at:]


def start_thread(namespace, conversation_id: str, topic: str):
    """Save the new chain, then add the EntryID and StoreID of the sent email."""
    thread = {"conversation_id": conversation_id, "conversation_topic": topic}
    save_thread(thread)  # saved at once, so a slow send never starts a second chain
    log.info("Saved the new email chain to %s", THREAD_FILE)

    try:
        for _ in range(30):  # the sent copy takes a moment to reach Sent Items
            sent = find_in_sent(namespace, thread)
            if sent is not None:
                thread.update(entry_id=sent.EntryID, store_id=sent.Parent.StoreID)
                save_thread(thread)
                return
            time.sleep(1)
        log.warning("Sent email not in Sent Items yet. It will be searched for next time.")
    except Exception as exc:  # the chain is already saved, so this is not fatal
        log.warning("Could not read the sent email: %s", exc)


def send_email(gold_rate: int):
    """Send the email. Safe to call from a background thread."""
    try:
        import pythoncom
    except ImportError:
        raise ImportError("pywin32 is not installed. Run: pip install pywin32")

    # Outlook automation must be initialised in every thread that uses it.
    pythoncom.CoInitialize()
    try:
        _send_email(gold_rate)
    finally:
        pythoncom.CoUninitialize()


def _send_email(gold_rate: int):
    """Send the gold rate email through Outlook, in one continuing chain.

    The first run creates a new email. Later runs reply to all on that chain.
    """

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
    namespace = outlook.GetNamespace("MAPI")
    thread = load_thread()

    if thread is None:
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.Subject = subject
    else:
        mail = find_last_email(namespace, thread).ReplyAll()
        # config.ini stays in charge of who receives the email.
        while mail.Recipients.Count:
            mail.Recipients.Remove(1)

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

    if thread is None:
        mail.HTMLBody = html_body
    else:
        # The subject is left as it is: changing it would start a new conversation.
        mail.HTMLBody = add_to_reply(html_body, mail.HTMLBody)
        subject = mail.Subject

    # Saving first gives the email its conversation details, which are gone after Send.
    mail.Save()
    conversation_id = getattr(mail, "ConversationID", "") or ""
    topic = mail.ConversationTopic or mail.Subject
    mail.Send()

    if thread is None:
        start_thread(namespace, conversation_id, topic)

    log.info(
        "Email sent successfully. To: %s | Subject: %s",
        to_addresses,
        subject,
    )
