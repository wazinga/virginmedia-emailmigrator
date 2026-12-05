#!/usr/bin/env python3
"""
Wazinga's Mail Migrator
Copyright (c) 2026 wazinga (https://github.com/wazinga). All rights reserved.

Wazinga's Mail Migrator - copy all mail from an old IMAP account into matching folders on a new account
(old 'hobbies' -> new 'virginmedia-hobbies', old Inbox -> new 'virginmedia-inbox').

Interactive: it asks for the old and new email addresses and passwords, shows them back
to you for checking, tests both logins, tells you how many emails will be copied and asks
you to confirm before copying anything.

- Copies newest first, across all folders (or just the Inbox, if you choose).
- Skips Trash and Spam/Junk folders.
- Confirms that every copied email has really arrived on the new account (by looking for
  it there afterwards) before anything is changed on the old account.
- Avoids duplicates: if an earlier run was cut short (sleep, power cut, window closed), emails
  that had already reached the new account are recognised and not copied a second time.
- Keeps the computer awake while it runs (Windows, macOS and most Linux systems).
- Final safety check: any email that was moved to "migrated" on the old account but is NOT
  found on the new account is moved back, and copied again next run.
- Keeps an Excel log (migration_log_....xlsx) with one row per email - sender, subject, date,
  folder and status (Not sent / Sent / Sent and received) - colour-coded by importance
  (red = financial, yellow = school/work, blue = clubs, orange = other important). It is
  updated every 50 emails, and on the first run it also lists emails an older version sent.
- Marks every copied email as read on the new account.
- Optionally (you are asked) marks each copied email as read on the old account and
  moves it into a folder called "migrated" there. Nothing is ever deleted.
- Keeps original dates.
- Shows live progress, then a summary (to be sent / successfully sent / failed).
- Writes any emails that failed to an Excel sheet next to the program.
- Menu option 3 checks every email in the old account's "migrated" folder against the new
  account (read-only), writes any that did not arrive to
  "not recieved - requires further investigation.xlsx", and (after asking) moves those
  emails back to the old Inbox, marked as unread, ready to be copied again.
- Menu option 4 moves emails from the old account's "migrated" folder back to the folders
  they originally came from (worked out from the new account's matching folders and the log).
- Safe to re-run: already-copied emails are skipped and failed ones are retried, so
  running it again later also picks up any NEW mail that has arrived since last time.
- Can also read back a failed-emails spreadsheet (.xlsx or .csv) written by an earlier run
  and retry just those emails (menu option 2).

Build a Windows .exe with build_exe.bat (see that file).
"""
import csv
import getpass
import imaplib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import traceback
from collections import Counter
from datetime import datetime
from email import message_from_bytes
from email.header import decode_header, make_header
from email.parser import BytesHeaderParser
from email.utils import parseaddr, parsedate_to_datetime

COPYRIGHT_YEAR = 2026
COPYRIGHT_HOLDER = "wazinga"
COPYRIGHT_URL = "https://github.com/wazinga"

# ---- Where files are saved (next to the .exe, or next to this script) --------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ---- Filled in at run time from what you type --------------------------------
OLD_HOST = OLD_USER = NEW_HOST = NEW_USER = ""
DEST_PREFIX = "virginmedia-"   # fixed: new folders are named virginmedia-<old folder name>
LEGACY_PREFIXES = ("ntlworld-",)   # folders made by earlier versions; still recognised when checking
FOLDER_DELIMS = {}          # old folder name -> hierarchy delimiter (filled by list_folders)
CREATED_DEST = set()        # destination folders already created this session
APPENDED = {}               # (old folder, old uid) -> (new folder, uid on new account)
PRESENT = set()              # (old folder, old uid) found already on the new account
DEST_EXISTING = {}          # new folder -> Counter of fingerprints already in it
BATCH = 50                  # confirm receipt on the new account after every N emails
STATE_FILE = ""
LOG_XLSX = ""                # Excel log of every email and its status
LOG_JSON = ""                # the log's data file (the Excel file is rebuilt from it)
MOVE_OLD = True              # mark as read + move into MIGRATED_FOLDER on the old account
MIGRATED_FOLDER = "migrated"
MIGRATED_PATH = None         # real path on the old server (None = no such folder available)
OLD_CAPS = set()             # capabilities reported by the old server
LEFT_FLAGGED = False         # set if we had to leave messages flagged instead of expunging
RESTORE_TO_ORIGINAL_FOLDER = True   # moved-back emails return to the folder they came from
                                    # (False = put them all in the Inbox instead)

# ---- Provider knowledge ------------------------------------------------------
PROVIDER_HOSTS = {
    "ntlworld.com": "imap.virginmedia.com",
    "virginmedia.com": "imap.virginmedia.com",
    "virgin.net": "imap.virginmedia.com",
    "blueyonder.co.uk": "imap.virginmedia.com",
    "gmail.com": "imap.gmail.com",
    "googlemail.com": "imap.gmail.com",
    "yahoo.com": "imap.mail.yahoo.com",
    "yahoo.co.uk": "imap.mail.yahoo.com",
    "icloud.com": "imap.mail.me.com",
    "me.com": "imap.mail.me.com",
    "aol.com": "imap.aol.com",
}

PASSWORD_HINTS = {
    "imap.virginmedia.com": (
        "Use your Virgin Media EMAIL APP PASSWORD (not your normal one): My Virgin Media > "
        "Account Settings > Identity & Security Settings > Manage your products > "
        "Manage email app password."
    ),
    "imap.gmail.com": (
        "Use a Google APP PASSWORD (not your normal one). Turn on 2-Step Verification, "
        "then create one at myaccount.google.com/apppasswords."
    ),
}
DEFAULT_HINT = "Many providers need an app-specific password rather than your normal one."

# Folders skipped (matched on the last path component, case-insensitive), plus
# anything the server flags as \Trash or \Junk.
JUNK_NAMES = {
    "trash", "deleted", "deleted items", "deleted messages", "bin",
    "spam", "junk", "junk email", "junk e-mail", "bulk mail",
}
JUNK_FLAGS = {b"\\Trash", b"\\Junk"}

LIST_RE = re.compile(
    rb'\((?P<flags>.*?)\) (?:"(?P<delim>[^"]*)"|NIL) (?P<name>.*)'
)
UID_RE = re.compile(rb"UID (\d+)")
ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

FAILURE_COLUMNS = [
    "Folder", "UID", "UIDVALIDITY", "Received", "From", "To", "Subject",
    "Date header", "Message-ID", "Error",
]


# =============================================================================
# IMAP helpers
# =============================================================================
def connect(host, user, password, label):
    try:
        conn = imaplib.IMAP4_SSL(host)
        conn.login(user, password)
    except imaplib.IMAP4.error as e:
        raise RuntimeError(
            f"Login to the {label} account ({user} on {host}) failed: {e}"
        ) from None
    except OSError as e:
        raise RuntimeError(
            f"Could not reach the {label} server '{host}': {e}. "
            "Check the server name and your internet connection."
        ) from None
    return conn


def list_folders(conn):
    """Return [(name, flags_set)] for every selectable folder."""
    _, data = conn.list()
    folders = []
    for line in data:
        if not line:
            continue
        m = LIST_RE.match(line)
        if not m:
            continue
        flags = set(m["flags"].split())
        if b"\\Noselect" in flags or b"\\NonExistent" in flags:
            continue
        name = m["name"].decode().strip('"')
        FOLDER_DELIMS[name] = m["delim"].decode() if m["delim"] else "/"
        folders.append((name, flags))
    return folders


def is_junk(name, flags):
    if flags & JUNK_FLAGS:
        return True
    leaf = re.split(r"[/.]", name)[-1].strip().lower()
    return leaf in JUNK_NAMES


def load_state():
    state = {}
    if STATE_FILE and os.path.exists(STATE_FILE):
        with open(STATE_FILE) as f:
            raw = json.load(f)
        for folder, entry in raw.items():
            state[folder] = {
                "validity": entry["validity"],
                "done": set(entry["done"]),
                "pending": {int(k): v for k, v in entry.get("pending", {}).items()},
                "moved": {int(k): v for k, v in entry.get("moved", {}).items()},
            }
    return state


def new_entry(validity):
    return {"validity": validity, "done": set(), "pending": {}, "moved": {}}


def save_state(state):
    raw = {
        folder: {
            "validity": e["validity"],
            "done": sorted(e["done"]),
            "pending": {str(k): v for k, v in e["pending"].items()},
            "moved": {str(k): v for k, v in e["moved"].items()},
        }
        for folder, e in state.items()
    }
    tmp = STATE_FILE + ".tmp"
    with open(tmp, "w") as f:
        json.dump(raw, f)
    os.replace(tmp, STATE_FILE)


def dest_folder_for(folder):
    """Folder on the new account for an old folder: Hobbies -> virginmedia-Hobbies."""
    delim = FOLDER_DELIMS.get(folder) or "/"
    parts = folder.split(delim)
    if len(parts) > 1 and parts[0].upper() == "INBOX":
        parts = parts[1:]            # servers that list folders as INBOX.Hobbies
    elif len(parts) == 1 and parts[0].upper() == "INBOX":
        parts = ["inbox"]
    return DEST_PREFIX + "/".join(parts)


def ensure_dest(new, dest):
    """Create (and subscribe to) a destination folder once, reporting real problems."""
    if dest in CREATED_DEST:
        return
    typ, resp = new.create(f'"{dest}"')
    if typ != "OK" and "exist" not in str(resp).lower():
        print(f"  note: CREATE '{dest}' returned {typ}: {resp}")
    new.subscribe(f'"{dest}"')
    CREATED_DEST.add(dest)


def append_with_retry(new, dest, flag_str, date, raw):
    ensure_dest(new, dest)
    typ, resp = new.append(f'"{dest}"', flag_str, date, raw)
    if typ != "OK" and "TRYCREATE" in str(resp):
        CREATED_DEST.discard(dest)
        ensure_dest(new, dest)
        typ, resp = new.append(f'"{dest}"', flag_str, date, raw)
    return typ, resp


def is_migrated_folder(name):
    leaf = re.split(r"[/.]", name)[-1].strip().lower()
    return leaf == MIGRATED_FOLDER.lower()


def ensure_migrated_folder(old):
    """Find or create the 'migrated' folder on the old account. Returns True if usable."""
    global MIGRATED_PATH
    MIGRATED_PATH = None
    try:
        typ, data = old.capability()
        OLD_CAPS.clear()
        OLD_CAPS.update(data[0].decode().upper().split())
    except Exception:
        pass

    for name, _ in list_folders(old):
        if is_migrated_folder(name):
            MIGRATED_PATH = name
            return True
    for candidate in (MIGRATED_FOLDER, f"INBOX.{MIGRATED_FOLDER}", f"INBOX/{MIGRATED_FOLDER}"):
        typ, _ = old.create(f'"{candidate}"')
        if typ == "OK":
            old.subscribe(f'"{candidate}"')
            MIGRATED_PATH = candidate
            return True
    return False


def parse_copyuid(resp):
    """The UID a COPY gave the message in its new folder (from [COPYUID v src dst]), or None."""
    text = b" ".join(x if isinstance(x, bytes) else str(x).encode() for x in (resp or []))
    m = re.search(rb"COPYUID \d+ [\d:,]+ (\d+)", text)
    return int(m.group(1)) if m else None


def _expunge_one(old, u):
    """Remove one message flagged \\Deleted from the selected folder, touching nothing else."""
    global LEFT_FLAGGED
    if "UIDPLUS" in OLD_CAPS:
        old.uid("EXPUNGE", u)  # removes only this message
        return
    # A plain EXPUNGE would also purge anything else already flagged Deleted,
    # so only use it when nothing else is flagged.
    typ, data = old.uid("SEARCH", None, "DELETED")
    others = [x for x in (data[0] or b"").split() if x != u.encode()]
    if others:
        if not LEFT_FLAGGED:
            log("  note: old server can't expunge single messages; moved emails are "
                "left flagged as deleted in their original folders (they are safely "
                f"in '{MIGRATED_PATH}').")
        LEFT_FLAGGED = True
    else:
        old.expunge()


def mark_read_and_move(old, uid):
    """On the old account: mark message read, then move it to the migrated folder.

    Uses COPY + flag + expunge (works everywhere). Never deletes anything: the message
    ends up in the migrated folder. Returns (moved, uid_in_migrated_folder).
    """
    u = str(uid)
    typ, resp = old.uid("STORE", u, "+FLAGS", "(\\Seen)")
    if typ != "OK":
        raise RuntimeError(f"could not mark as read on old account: {resp}")
    if not MIGRATED_PATH:
        return False, None

    typ, resp = old.uid("COPY", u, f'"{MIGRATED_PATH}"')
    if typ != "OK":
        raise RuntimeError(f"could not copy into '{MIGRATED_PATH}' on old account: {resp}")
    mig_uid = parse_copyuid(resp)
    typ, resp = old.uid("STORE", u, "+FLAGS", "(\\Deleted)")
    if typ != "OK":
        raise RuntimeError(f"copied to '{MIGRATED_PATH}' but could not remove original: {resp}")

    _expunge_one(old, u)
    return True, mig_uid


def message_dates(conn):
    """Return {uid: unix_timestamp} for the messages in the selected folder."""
    dates = {}
    typ, data = conn.uid("FETCH", b"1:*", "(INTERNALDATE)")
    if typ != "OK":
        return dates
    for item in data:
        line = item[0] if isinstance(item, tuple) else item
        if not isinstance(line, bytes):
            continue
        m = UID_RE.search(line)
        tup = imaplib.Internaldate2tuple(line)
        if m and tup:
            dates[int(m.group(1))] = time.mktime(tup)
    return dates


def collect_work(old, folders, state):
    """Find every not-yet-copied message across folders; return newest-first list."""
    items = []  # (timestamp, folder, uid)
    for idx, folder in enumerate(folders, 1):
        print(f"Scanning folder {idx}/{len(folders)}: {folder} ...")
        typ, _ = old.select(f'"{folder}"', readonly=True)
        if typ != "OK":
            print(f"  ! cannot open '{folder}', skipping")
            continue

        validity = old.response("UIDVALIDITY")[1][0].decode()
        entry = state.get(folder)
        if not entry or entry["validity"] != validity:
            entry = state[folder] = new_entry(validity)

        _, data = old.uid("SEARCH", None, "ALL")
        all_uids = [int(u) for u in data[0].split()]
        todo = [u for u in all_uids if u not in entry["done"]]
        print(f"    {len(all_uids)} message(s) in folder, {len(todo)} still to copy")
        if not todo:
            continue

        dates = message_dates(old)
        if LOG is not None:
            print("    reading sender and subject details for the Excel log ...")
            hdrs = headers_in_selected(old, todo) or {}
            for u in todo:
                LOG.add_todo(folder, u, hdrs.get(u), dates.get(u, 0.0))
        for u in todo:
            items.append((dates.get(u, 0.0), folder, u))

    items.sort(key=lambda x: (x[0], x[2]), reverse=True)  # newest first
    return items


def describe_message(old, uid):
    """Best-effort From/To/Subject/Date/Message-ID of a message in the selected folder."""
    info = {"from": "", "to": "", "subject": "", "date": "", "message-id": ""}
    try:
        typ, data = old.uid(
            "FETCH", str(uid),
            "(BODY.PEEK[HEADER.FIELDS (FROM TO SUBJECT DATE MESSAGE-ID)])",
        )
        if typ == "OK" and data and isinstance(data[0], tuple):
            msg = message_from_bytes(data[0][1])
            for key in info:
                value = msg.get(key, "") or ""
                try:
                    value = str(make_header(decode_header(value)))
                except Exception:
                    pass
                info[key] = " ".join(str(value).split())
    except Exception:
        pass
    return info


# =============================================================================
# Excel activity log (one row per email, colour-coded, updated as the program runs)
# =============================================================================
STATUS_NOT_SENT = "Not sent"
STATUS_SENT = "Sent"
STATUS_RECEIVED = "Sent and received"

LOG_COLUMNS = [
    ("Status", 18), ("Category", 17), ("From", 34), ("Subject", 54), ("Date", 17),
    ("Old folder", 18), ("New folder", 22), ("Old mailbox", 32), ("To", 28),
    ("Why flagged", 38), ("Notes", 52), ("Message-ID", 36), ("Updated", 19),
]

# Row colours by category.
CATEGORY_FILLS = {
    "Financial": "FF8080",          # red
    "School / academic": "FFF176",  # yellow
    "Work": "FFF176",               # yellow
    "Club": "8EB4E3",               # blue
    "Other important": "FFB347",    # orange
}
CATEGORY_KEY = [
    ("Financial", "Red - banks, payments, transactions, tax, insurance, pensions, investments"),
    ("School / academic", "Yellow - schools, colleges, universities (.edu, .ac.uk, .sch.uk ...)"),
    ("Work", "Yellow - payslips, HR, recruitment, meetings, job applications"),
    ("Club", "Blue - clubs, societies, associations, leagues, sports and hobby groups"),
    ("Other important", "Orange - government, health, travel bookings, legal, security alerts, urgent notices"),
]


def _norm(text):
    return " ".join(re.sub(r"[^a-z0-9]+", " ", (text or "").lower()).split())


def _words(*terms):
    """Regex that matches any of the terms as whole words in normalised text."""
    return re.compile(r"\b(?:" + "|".join(re.escape(_norm(t)) for t in terms) + r")\b")


# ---- Financial (red) -----------------------------------------------------------------
FIN_DOMAINS = (
    "barclays.co.uk", "barclays.com", "barclaycard.co.uk", "hsbc.co.uk", "hsbc.com",
    "lloydsbank.com", "lloydsbank.co.uk", "lloydsbankinggroup.com", "bankofscotland.co.uk",
    "natwest.com", "rbs.co.uk", "ulsterbank.co.uk", "santander.co.uk", "halifax.co.uk",
    "nationwide.co.uk", "monzo.com", "starlingbank.com", "tsb.co.uk", "metrobankonline.co.uk",
    "firstdirect.com", "co-operativebank.co.uk", "virginmoney.com", "tescobank.com",
    "mandsbank.com", "chase.co.uk", "paypal.com", "paypal.co.uk", "wise.com", "revolut.com",
    "klarna.com", "clearpay.co.uk", "visa.com", "mastercard.com", "americanexpress.com",
    "americanexpress.co.uk", "capitalone.co.uk", "mbna.co.uk", "hl.co.uk", "ajbell.co.uk",
    "vanguardinvestor.co.uk", "fidelity.co.uk", "nutmeg.com", "moneybox.com",
    "aviva.co.uk", "legalandgeneral.com", "prudential.co.uk", "scottishwidows.co.uk",
    "standardlife.co.uk", "hmrc.gov.uk", "nsandi.com", "experian.co.uk", "equifax.co.uk",
    "transunion.co.uk", "clearscore.com", "coinbase.com", "trading212.com", "etoro.com",
    "westernunion.com", "moneygram.com", "skipton.co.uk", "yorkshirebs.co.uk",
    "coventrybuildingsociety.co.uk", "leedsbuildingsociety.co.uk", "directline.com",
)
FIN_DOMAIN_PARTS = ("bank", "building-society", "buildingsociety", "creditunion",
                    "mortgage", "insurance", "pension")
FIN_SENDER_RE = _words(
    "bank", "banking", "building society", "credit union", "mortgage", "mortgages",
    "insurance", "assurance", "pension", "pensions", "investments", "paypal", "visa",
    "mastercard", "american express", "amex", "barclays", "barclaycard", "hsbc", "lloyds",
    "natwest", "santander", "halifax", "nationwide", "monzo", "starling", "revolut",
    "klarna", "clearpay", "hmrc", "hm revenue", "student loans", "credit card",
)
FIN_SUBJECT_RE = _words(
    "transaction", "transactions", "statement", "bank statement", "payment", "payments",
    "direct debit", "standing order", "account balance", "overdraft", "mortgage", "loan",
    "credit card", "card payment", "bank transfer", "refund", "tax return", "tax refund",
    "self assessment", "council tax", "pension", "investment", "isa", "insurance",
    "premium", "fraud", "suspicious activity", "payment received", "payment failed",
    "invoice", "paid you", "money received", "sent you money", "you have been paid",
    "credit score", "interest rate", "standing order", "bacs", "faster payment",
)
FIN_FOLDER_RE = _words("bank", "banking", "banks", "finance", "finances", "financial", "money",
                       "tax", "taxes", "mortgage", "pension", "pensions", "insurance",
                       "investments", "invoices", "accounts")

# ---- School / academic (yellow) ----------------------------------------------------------
SCHOOL_DOMAIN_RE = re.compile(r"(^|\.)(edu|ac)(\.[a-z]{2,3})?$|\.sch\.[a-z]{2}$|\.school(\.[a-z]{2})?$")
SCHOOL_DOMAIN_PARTS = ("school", "college", "university", "academy", "nursery", "ucas")
SCHOOL_SENDER_RE = _words(
    "school", "college", "university", "academy", "nursery", "pta", "headteacher",
    "head teacher", "governors", "student", "students", "tutor", "ucas", "student finance",
    "admissions", "faculty", "department of",
)
SCHOOL_SUBJECT_RE = _words(
    "parents evening", "parent evening", "term dates", "school trip", "homework",
    "exam results", "timetable", "ofsted", "gcse", "a level", "a levels", "ucas",
    "enrolment", "enrollment", "coursework", "lecture", "lectures", "tutor", "pupil",
    "pupils", "headteacher", "school", "university", "college", "semester", "assignment",
)
SCHOOL_FOLDER_RE = _words("school", "schools", "college", "university", "uni", "education",
                          "study", "course", "courses", "student")

# ---- Work (yellow) --------------------------------------------------------------------------
WORK_DOMAINS = ("indeed.com", "reed.co.uk", "totaljobs.com", "cv-library.co.uk",
                "monster.co.uk", "glassdoor.com", "jobsite.co.uk", "workday.com",
                "myworkday.com", "bamboohr.com", "linkedin.com")
WORK_SENDER_RE = _words("payroll", "human resources", "hr", "recruitment", "recruiter",
                        "careers", "talent acquisition", "timesheets", "hiring")
WORK_LOCAL_RE = _words("hr", "payroll", "recruitment", "careers", "jobs", "hiring")
WORK_SUBJECT_RE = _words(
    "payslip", "payslips", "p60", "p45", "p11d", "timesheet", "timesheets", "rota", "shift",
    "annual leave", "holiday request", "leave request", "expenses claim", "expense claim",
    "performance review", "appraisal", "meeting invitation", "meeting request",
    "meeting minutes", "minutes of", "agenda", "team meeting", "board meeting",
    "conference call", "teams meeting", "project update", "project plan",
    "job application", "your application", "interview", "offer of employment",
    "employment contract", "contract of employment", "job offer", "redundancy",
    "resignation", "notice period", "work from home", "job alert", "new job",
)
WORK_FOLDER_RE = _words("work", "job", "jobs", "career", "careers", "office", "employer",
                        "employment", "business")

# ---- Clubs (blue) -----------------------------------------------------------------------------
CLUB_STRONG_RE = _words(
    "club", "clubs", "society", "societies", "association", "league", "committee",
    "scouts", "scout", "cubs", "brownies", "guides", "girlguiding", "rotary", "lions",
    "u3a", "women s institute", "womens institute", "parkrun", "choir", "orchestra",
    "meetup", "cadets", "air cadets", "masonic", "lodge", "membership",
)
CLUB_HOBBY_RE = _words(
    "fc", "afc", "rfc", "cricket", "golf", "rifle", "pistol", "shooting", "archery",
    "angling", "sailing", "yacht", "cycling", "rowing", "bowls", "tennis", "badminton",
    "squash", "chess", "gliding", "hockey", "rugby", "football", "netball", "swimming",
    "gymnastics", "karate", "judo", "fencing", "climbing", "hiking", "walking group",
)

# ---- Other important (orange) ---------------------------------------------------------------------
ORANGE_DOMAINS = ("gov.uk", "gov.scot", "gov.wales", "nhs.uk", "nhs.net", "police.uk",
                  "mod.uk", "parliament.uk", "dvla.gov.uk", "booking.com", "ryanair.com",
                  "easyjet.com", "britishairways.com", "trainline.com", "nationalrail.co.uk")
ORANGE_SUBJECT_RE = _words(
    "appointment", "prescription", "test results", "referral", "vaccination", "vaccine",
    "dentist", "optician", "hospital", "nhs", "gp surgery", "booking confirmation",
    "your booking", "booking reference", "reservation", "e ticket", "eticket", "itinerary",
    "boarding pass", "flight", "tickets", "solicitor", "probate", "court", "penalty",
    "parking charge", "fine notice", "licence", "license", "passport", "visa application",
    "dvla", "council", "planning", "password reset", "reset your password",
    "verification code", "security code", "security alert", "verify your email",
    "confirm your email", "new sign in", "unusual sign in", "two factor", "important",
    "urgent", "action required", "final notice", "final reminder", "overdue", "deadline",
    "expires", "expiry", "renewal", "warranty", "policy documents", "your bill",
    "cancellation", "recall notice", "jury", "electoral", "registration",
)
ORANGE_FOLDER_RE = _words("important", "urgent", "legal", "health", "nhs", "medical",
                          "travel", "tickets", "holiday", "holidays", "official", "house",
                          "car", "family")


def classify(name, addr, subject, folder=""):
    """Guess a category and the reason, from the sender, subject and old folder name.

    Order of priority: Financial > School / Work > Club > Other important.
    Returns (category, reason); ("", "") if nothing matched. This is only a guide.
    """
    addr = (addr or "").lower().strip()
    domain = addr.split("@")[-1] if "@" in addr else ""
    local = addr.split("@")[0] if "@" in addr else ""
    n_name, n_dom = _norm(name), _norm(domain)
    n_local, n_subj, n_folder = _norm(local), _norm(subject), _norm(folder)

    def on_domain(domains):
        return any(domain == d or domain.endswith("." + d) for d in domains)

    # Financial
    if on_domain(FIN_DOMAINS):
        return "Financial", f"sender domain {domain}"
    for part in FIN_DOMAIN_PARTS:
        if part in domain:
            return "Financial", f"sender domain contains '{part}'"
    m = FIN_SENDER_RE.search(n_name) or FIN_SENDER_RE.search(n_dom)
    if m:
        return "Financial", f"sender mentions '{m.group(0)}'"
    m = FIN_SUBJECT_RE.search(n_subj)
    if m:
        return "Financial", f"subject mentions '{m.group(0)}'"
    m = FIN_FOLDER_RE.search(n_folder)
    if m:
        return "Financial", f"old folder '{folder}'"

    # School / academic
    if SCHOOL_DOMAIN_RE.search(domain):
        return "School / academic", f"sender domain {domain}"
    for part in SCHOOL_DOMAIN_PARTS:
        if part in domain:
            return "School / academic", f"sender domain contains '{part}'"
    m = SCHOOL_SENDER_RE.search(n_name)
    if m:
        return "School / academic", f"sender mentions '{m.group(0)}'"
    m = SCHOOL_SUBJECT_RE.search(n_subj)
    if m:
        return "School / academic", f"subject mentions '{m.group(0)}'"
    m = SCHOOL_FOLDER_RE.search(n_folder)
    if m:
        return "School / academic", f"old folder '{folder}'"

    # Work
    if on_domain(WORK_DOMAINS):
        return "Work", f"sender domain {domain}"
    m = WORK_SENDER_RE.search(n_name) or WORK_LOCAL_RE.search(n_local)
    if m:
        return "Work", f"sender mentions '{m.group(0)}'"
    m = WORK_SUBJECT_RE.search(n_subj)
    if m:
        return "Work", f"subject mentions '{m.group(0)}'"
    m = WORK_FOLDER_RE.search(n_folder)
    if m:
        return "Work", f"old folder '{folder}'"

    # Clubs
    m = (CLUB_STRONG_RE.search(n_name) or CLUB_STRONG_RE.search(n_dom)
         or CLUB_HOBBY_RE.search(n_name) or CLUB_HOBBY_RE.search(n_dom))
    if m:
        return "Club", f"sender mentions '{m.group(0)}'"
    m = CLUB_STRONG_RE.search(n_subj)
    if m:
        return "Club", f"subject mentions '{m.group(0)}'"
    m = CLUB_STRONG_RE.search(n_folder) or CLUB_HOBBY_RE.search(n_folder)
    if m:
        return "Club", f"old folder '{folder}'"

    # Other important
    if on_domain(ORANGE_DOMAINS):
        return "Other important", f"sender domain {domain}"
    m = ORANGE_SUBJECT_RE.search(n_subj)
    if m:
        return "Other important", f"subject mentions '{m.group(0)}'"
    m = ORANGE_FOLDER_RE.search(n_folder)
    if m:
        return "Other important", f"old folder '{folder}'"
    return "", ""


def _decode_header_text(value):
    value = str(value or "")
    try:
        value = str(make_header(decode_header(value)))
    except Exception:
        pass
    return " ".join(value.split())


def header_info(raw):
    """Parse a block of email headers into the details shown in the Excel log."""
    msg = BytesHeaderParser().parsebytes(raw)
    name, addr = parseaddr(_decode_header_text(msg.get("From")))
    date_hdr = _decode_header_text(msg.get("Date"))
    ts = 0.0
    try:
        ts = parsedate_to_datetime(date_hdr).timestamp()
    except Exception:
        pass
    return {
        "token": message_token(msg),
        "from_name": name, "from_addr": addr,
        "from": f"{name} <{addr}>" if name and addr else (addr or name),
        "to": _decode_header_text(msg.get("To"))[:300],
        "subject": _decode_header_text(msg.get("Subject"))[:500],
        "date_hdr": date_hdr, "ts": ts,
        "mid": " ".join(str(msg.get("Message-ID") or "").split()),
        "hdr_token": hdr_token(msg),
        "ctype": _decode_header_text(msg.get("Content-Type"))[:80].lower(),
    }


HEADER_FETCH = "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID FROM TO DATE SUBJECT)])"


def headers_in_selected(conn, uids):
    """{uid: details} for specific messages in the selected folder (None on error)."""
    found = {}
    for i in range(0, len(uids), 500):
        chunk = ",".join(str(u) for u in uids[i:i + 500])
        typ, resp = conn.uid("FETCH", chunk, HEADER_FETCH)
        if typ != "OK":
            return None
        for item in resp:
            if isinstance(item, tuple):
                m = UID_RE.search(item[0])
                if m:
                    found[int(m.group(1))] = header_info(item[1])
    return found


def dest_headers(conn, dest):
    """[(uid, details)] for every email in a folder (None if the folder can't be read)."""
    typ, _ = conn.select(f'"{dest}"', readonly=True)
    if typ != "OK":
        return None
    typ, data = conn.uid("SEARCH", None, "ALL")
    if typ != "OK":
        return None
    uids = [int(u) for u in (data[0].split() if data and data[0] else [])]
    got = headers_in_selected(conn, uids)
    if got is None:
        return None
    return sorted(got.items())


def _xl_text(value):
    return ILLEGAL_XLSX_CHARS.sub("", str(value if value is not None else ""))[:32000]


def old_folder_for(dest):
    rest = dest
    for prefix in (DEST_PREFIX,) + LEGACY_PREFIXES:
        if dest.startswith(prefix):
            rest = dest[len(prefix):]
            break
    return "INBOX" if rest.lower() == "inbox" else rest


class MigrationLog:
    """One row per email with its status; saved to an Excel file every few emails."""

    def __init__(self, xlsx_path, json_path):
        self.xlsx_path, self.json_path = xlsx_path, json_path
        self.rows = {}
        self.backfilled = False
        self.unclaimed = {}
        self.every_batches = 1       # updates happen every BATCH * this many emails
        self.batches_since = 0
        self.last_write_end = time.time()

    # -- persistence ---------------------------------------------------------------------
    def load(self):
        if os.path.exists(self.json_path):
            try:
                with open(self.json_path, encoding="utf-8") as f:
                    data = json.load(f)
                self.rows = data.get("rows", {})
                self.backfilled = bool(data.get("backfilled"))
            except (OSError, ValueError):
                self.rows, self.backfilled = {}, False
        self._reindex()

    def _reindex(self):
        self.unclaimed = {}
        for key, row in self.rows.items():
            if row.get("backfilled") and not row.get("claimed"):
                self.unclaimed.setdefault((row["token"], row["new_folder"]), []).append(key)

    def save_json(self):
        tmp = self.json_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"backfilled": self.backfilled, "rows": self.rows}, f,
                      separators=(",", ":"))
        os.replace(tmp, self.json_path)

    # -- rows --------------------------------------------------------------------------------
    @staticmethod
    def key(folder, uid):
        return f"{uid}@{folder}"

    @staticmethod
    def _now():
        return time.strftime("%Y-%m-%d %H:%M:%S")

    def _build(self, key, folder, uid, info, ts, status, notes="", old_mailbox="",
               new_folder="", backfilled=False):
        info = info or {}
        category, reason = classify(info.get("from_name", ""), info.get("from_addr", ""),
                                    info.get("subject", ""), folder)
        when = ts or info.get("ts") or 0.0
        return {
            "key": key, "status": status, "category": category, "reason": reason,
            "from": info.get("from", ""), "subject": info.get("subject", "(details unavailable)"),
            "date": time.strftime("%Y-%m-%d %H:%M", time.localtime(when)) if when else info.get("date_hdr", ""),
            "ts": when, "old_folder": folder, "new_folder": new_folder or dest_folder_for(folder),
            "old_mailbox": old_mailbox, "to": info.get("to", ""), "notes": notes,
            "mid": info.get("mid", ""), "token": info.get("token", ""), "uid": uid,
            "updated": self._now(), "backfilled": backfilled,
        }

    def add_todo(self, folder, uid, info, ts):
        """An email that is about to be copied: 'Not sent' until it is."""
        key = self.key(folder, uid)
        if key in self.rows:
            return
        token = (info or {}).get("token", "")
        dest = dest_folder_for(folder)
        if token.startswith("id:"):
            # Already listed because it was found on the new account (earlier version)?
            lst = self.unclaimed.get((token, dest))
            while lst:
                old_key = lst.pop()
                row = self.rows.pop(old_key, None)
                if row:
                    row.update(key=key, uid=uid, backfilled=False, claimed=True,
                               old_folder=folder, updated=self._now())
                    self.rows[key] = row
                    return
        self.rows[key] = self._build(key, folder, uid, info, ts, STATUS_NOT_SENT)

    def add_row(self, key, folder, uid, info, status, notes="", old_mailbox="",
                new_folder="", backfilled=False):
        if key not in self.rows:
            self.rows[key] = self._build(key, folder, uid, info, 0.0, status, notes,
                                         old_mailbox, new_folder, backfilled)

    def status(self, folder, uid, status, note=None, new_folder=None, old_mailbox=None):
        row = self.rows.get(self.key(folder, uid))
        if not row:
            return
        row["status"] = status
        if note is not None:
            row["notes"] = note
        elif status != STATUS_NOT_SENT:
            row["notes"] = ""
        if new_folder:
            row["new_folder"] = new_folder
        if old_mailbox is not None:
            row["old_mailbox"] = old_mailbox
        row["updated"] = self._now()

    def set_mailbox(self, folder, uid, text):
        row = self.rows.get(self.key(folder, uid))
        if row:
            row["old_mailbox"] = text
            row["updated"] = self._now()

    def rekey(self, folder, uid, new_folder, new_uid):
        """An email was moved back to the old mailbox and got a new UID."""
        row = self.rows.pop(self.key(folder, uid), None)
        if not row:
            return None
        key = self.key(new_folder, new_uid)
        row.update(key=key, uid=new_uid, old_folder=new_folder,
                   new_folder=dest_folder_for(new_folder), updated=self._now())
        self.rows[key] = row
        return key

    def counts(self):
        c = Counter(r["status"] for r in self.rows.values())
        return c

    # -- Excel ---------------------------------------------------------------------------------
    def write_excel(self, path=None):
        from openpyxl import Workbook
        from openpyxl.cell import WriteOnlyCell
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter

        path = path or self.xlsx_path
        rows = sorted(self.rows.values(), key=lambda r: (-(r.get("ts") or 0), r.get("subject", "")))
        fills = {cat: PatternFill("solid", start_color=hexcol, end_color=hexcol)
                 for cat, hexcol in CATEGORY_FILLS.items()}
        head_fill = PatternFill("solid", start_color="305496", end_color="305496")
        head_font = Font(name="Arial", bold=True, color="FFFFFF")
        body_font = Font(name="Arial")

        wb = Workbook(write_only=True)
        ws = wb.create_sheet("Emails")
        for i, (_, width) in enumerate(LOG_COLUMNS, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(LOG_COLUMNS))}{len(rows) + 1}"

        header = []
        for name, _ in LOG_COLUMNS:
            c = WriteOnlyCell(ws, value=name)
            c.font, c.fill = head_font, head_fill
            header.append(c)
        ws.append(header)

        for r in rows:
            values = [r["status"], r["category"], r["from"], r["subject"], r["date"],
                      r["old_folder"], r["new_folder"], r["old_mailbox"], r["to"],
                      r["reason"], r["notes"], r["mid"], r["updated"]]
            fill = fills.get(r["category"])
            out = []
            for v in values:
                text = _xl_text(v)
                if fill or text.startswith("="):
                    c = WriteOnlyCell(ws, value=text)
                    if text.startswith("="):
                        c.data_type = "s"  # show as text, never as a formula
                    if fill:
                        c.fill = fill
                        c.font = body_font
                    out.append(c)
                else:
                    out.append(text)
            ws.append(out)

        # Second sheet: totals and colour key
        ks = wb.create_sheet("Summary and key")
        ks.column_dimensions["A"].width = 24
        ks.column_dimensions["B"].width = 90
        bold = Font(name="Arial", bold=True)

        def bold_cell(text):
            c = WriteOnlyCell(ks, value=text)
            c.font = bold
            return c

        counts = self.counts()
        ks.append([bold_cell("Email migration log")])
        ks.append(["Last updated", self._now()])
        ks.append(["Accounts", f"{OLD_USER}  ->  {NEW_USER}"])
        ks.append([])
        ks.append([bold_cell("Status"), bold_cell("Emails")])
        ks.append([STATUS_NOT_SENT, counts.get(STATUS_NOT_SENT, 0)])
        ks.append([STATUS_SENT + " (waiting to be confirmed)", counts.get(STATUS_SENT, 0)])
        ks.append([STATUS_RECEIVED, counts.get(STATUS_RECEIVED, 0)])
        ks.append([bold_cell("Total"), bold_cell(len(self.rows))])
        ks.append([])
        ks.append([bold_cell("Colour key"), bold_cell("Meaning")])
        for cat, text in CATEGORY_KEY:
            c1 = WriteOnlyCell(ks, value=cat)
            c1.fill = fills[cat]
            c1.font = body_font
            ks.append([c1, text])
        ks.append([])
        ks.append([bold_cell("Note"), "Colours are guessed from the sender, the subject and the old "
                                       "folder name, so treat them as a guide, not a guarantee."])
        ks.append(["", "'Sent' = copied, not yet confirmed on the new account. "
                       "'Sent and received' = found on the new account. "
                       "'Not sent' = not copied yet, failed, or went missing and will be copied again."])

        tmp = path + ".tmp"
        wb.save(tmp)
        try:
            os.replace(tmp, path)
        except Exception:
            try:
                os.remove(tmp)
            except OSError:
                pass
            raise

    def write_csv_fallback(self):
        path = os.path.splitext(self.xlsx_path)[0] + ".csv"
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow([n for n, _ in LOG_COLUMNS])
            for r in sorted(self.rows.values(), key=lambda r: -(r.get("ts") or 0)):
                w.writerow([r["status"], r["category"], r["from"], r["subject"], r["date"],
                            r["old_folder"], r["new_folder"], r["old_mailbox"], r["to"],
                            r["reason"], r["notes"], r["mid"], r["updated"]])
        return path

    # -- updating ----------------------------------------------------------------------------------
    def update(self, n, total):
        """Called after each batch of emails; writes the file every BATCH * every_batches."""
        self.batches_since += 1
        if self.batches_since >= self.every_batches:
            self.flush(f"{n} of {total} emails processed", adapt=True)

    def flush(self, reason="", final=False, adapt=False):
        name = os.path.basename(self.xlsx_path)
        log(f"  >> Updating the Excel log ({reason}) - {name} ...")
        started = time.time()
        try:
            self.save_json()
            try:
                self.write_excel()
            except ImportError:
                log(f"  (openpyxl is not installed - wrote {os.path.basename(self.write_csv_fallback())} instead)")
            took = time.time() - started
            log(f"  >> Excel log updated: {len(self.rows)} emails listed ({took:.1f}s)")
        except PermissionError:
            if final:
                alt = os.path.splitext(self.xlsx_path)[0] + time.strftime("_%Y%m%d_%H%M%S") + ".xlsx"
                try:
                    self.write_excel(alt)
                    log(f"  ! {name} is open in Excel, so the latest log was saved as {os.path.basename(alt)}")
                    return
                except Exception:
                    pass
            log(f"  ! Could not update {name} - is it open in Excel? Please close it; "
                "it will be updated again at the next update.")
            return
        except Exception as e:
            log(f"  ! Could not update the Excel log: {e}")
            return

        now = time.time()
        self.batches_since = 0
        if not adapt:
            self.last_write_end = now
            return
        # Keep copying fast on huge mailboxes: if writing the file takes a big share of the
        # time between updates, update less often (and say so).
        between = max(now - self.last_write_end, 0.001)
        self.last_write_end = now
        wanted = max(1, min(20, int(took / (0.15 * between / max(self.every_batches, 1))) + 1))
        if wanted > self.every_batches:
            log(f"  (the log is large, so it will now update every {BATCH * wanted} emails "
                "to keep copying fast)")
        self.every_batches = wanted


LOG = None


def backfill_log(old, new, state):
    """First run with the log: list emails that an earlier version already sent."""
    if LOG is None or LOG.backfilled:
        return
    print("Building the Excel log from emails that earlier runs already sent ...")

    # (a) everything already sitting in the matching folders on the new account
    new_tokens = {}
    listed = 0
    try:
        dest_names = [n for n, _ in list_folders(new)
                      if n.startswith((DEST_PREFIX,) + LEGACY_PREFIXES)]
    except imaplib.IMAP4.error:
        dest_names = []
    for dest in dest_names:
        got = dest_headers(new, dest)
        if got is None:
            continue
        counter = Counter()
        folder = old_folder_for(dest)
        for uid, info in got:
            counter[info["token"]] += 1
            key = f"new:{dest}:{uid}"
            if key not in LOG.rows:
                LOG.rows[key] = LOG._build(
                    key, folder, uid, info, 0.0, STATUS_RECEIVED,
                    notes="Already on the new account (sent by an earlier run)",
                    new_folder=dest, backfilled=True)
                listed += 1
        new_tokens[dest] = counter
    print(f"  {listed} email(s) found on {NEW_USER}")

    # (b) recorded as copied by an earlier run, still in the old folder, but NOT on the new
    #     account: they are queued to be copied again (duplicates are avoided automatically)
    requeued = 0
    unconfirmed = 0
    for folder, entry in state.items():
        if not entry["done"]:
            continue
        if old.select(f'"{folder}"', readonly=True)[0] != "OK":
            continue
        _, data = old.uid("SEARCH", None, "ALL")
        present = [int(u) for u in data[0].split() if int(u) in entry["done"]]
        if not present:
            continue
        infos = headers_in_selected(old, present) or {}
        counter = new_tokens.get(dest_folder_for(folder), Counter())
        for uid in present:
            info = infos.get(uid)
            if not info:
                continue
            if counter[info["token"]] > 0:
                counter[info["token"]] -= 1  # already listed above, from the new account
                continue
            LOG.add_row(LOG.key(folder, uid), folder, uid, info, STATUS_NOT_SENT,
                        notes="An earlier run recorded this as sent, but it is not on the "
                              "new account, so it is being copied again",
                        old_mailbox="Still in its original folder")
            entry["done"].discard(uid)
            entry["pending"].pop(uid, None)
            requeued += 1

    # (c) in the migrated folder but not found on the new account
    path = MIGRATED_PATH or find_migrated_folder(old)
    if path and old.select(f'"{path}"', readonly=True)[0] == "OK":
        _, data = old.uid("SEARCH", None, "ALL")
        uids = [int(u) for u in data[0].split()]
        infos = headers_in_selected(old, uids) or {}
        pool = Counter()
        for c in new_tokens.values():
            pool.update(c)
        for uid in uids:
            info = infos.get(uid)
            if not info:
                continue
            if pool[info["token"]] > 0:
                pool[info["token"]] -= 1
                continue
            LOG.add_row(LOG.key(f"{path}", uid), path, uid, info, STATUS_SENT,
                        notes="Found in the 'migrated' folder but NOT found on the new account "
                              "- please check",
                        old_mailbox=f"In '{path}'", new_folder="(not on the new account)")
            unconfirmed += 1
    if requeued:
        print(f"  {requeued} email(s) were recorded as sent by an earlier run but are not on "
              "the new account - they will be copied again")
    if unconfirmed:
        print(f"  {unconfirmed} email(s) in the 'migrated' folder are not on the new account - "
              "listed in the log for you to check")
    LOG.backfilled = True
    LOG._reindex()  # lets emails still to be copied claim these rows instead of duplicating them
    if requeued or unconfirmed:
        save_state(state)
    if LOG.rows:
        LOG.flush("first-time catch-up")
    else:
        LOG.save_json()


def start_log(old, new, state):
    global LOG
    LOG = MigrationLog(LOG_XLSX, LOG_JSON)
    LOG.load()
    try:
        backfill_log(old, new, state)
    except (imaplib.IMAP4.abort, OSError):
        raise
    except Exception as e:
        print(f"  note: could not add earlier emails to the Excel log: {e}")


# =============================================================================
# Progress display
# =============================================================================
def term_width():
    return max(40, min(120, shutil.get_terminal_size((120, 20)).columns - 1))


def fmt_duration(seconds):
    seconds = int(seconds)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h}h {m:02d}m"
    if m:
        return f"{m}m {s:02d}s"
    return f"{s}s"


def log(message):
    """Print a message without leaving a half-drawn progress line behind."""
    if sys.stdout.isatty():
        sys.stdout.write("\r" + " " * term_width() + "\r")
    print(message)


def show_progress(n, total, copied, received, failed, ts, started):
    """Live progress: position, %, sent / received-on-new-account / failed, date, ETA."""
    elapsed = time.time() - started
    rate = n / elapsed if elapsed > 0 else 0
    eta = fmt_duration((total - n) / rate) if rate > 0 and n < total else "0s"
    when = time.strftime("%d %b %Y", time.localtime(ts)) if ts else "unknown date"
    line = (f"[{n}/{total}] {n / total * 100:5.1f}%  sent {copied}  received {received}  "
            f"failed {failed}  | mail from {when}  | ETA {eta}")
    if sys.stdout.isatty():
        width = term_width()
        sys.stdout.write("\r" + line[:width].ljust(width))
        if n == total:
            sys.stdout.write("\n")
        sys.stdout.flush()
    elif n % 10 == 0 or n == total:
        print(line)


# =============================================================================
# Copying and reporting
# =============================================================================
def parse_appenduid(resp):
    """The UID the new server gave an appended message (from [APPENDUID v uid]), or None."""
    text = b" ".join(x if isinstance(x, bytes) else str(x).encode() for x in (resp or []))
    m = re.search(rb"APPENDUID \d+ (\d+)", text)
    return int(m.group(1)) if m else None


def new_stats():
    return {"confirmed": 0, "unconfirmed": [], "unchecked": 0,
            "moved": 0, "move_problems": [], "report": "", "already_present": 0,
            "audited_ok": 0, "audit_unchecked": 0, "restored": [],
            "restore_problems": [], "restore_report": ""}


def copy_messages(old, new, items, state, stats):
    """Copy items one by one. Returns (copied, failures, not_attempted).

    Every BATCH emails, receipt on the new account is confirmed and shown in the console;
    only confirmed emails are then marked read / moved on the old account.
    """
    copied = 0
    failures = []
    batch_keys = set()
    already_in_batch = 0
    current = None
    total = len(items)
    started = time.time()
    for n, (ts, folder, uid) in enumerate(items, 1):
        try:
            if folder != current:
                old.select(f'"{folder}"', readonly=True)
                current = folder

            typ, msg = old.uid("FETCH", str(uid), "(FLAGS INTERNALDATE BODY.PEEK[])")
            if typ != "OK" or not msg or not isinstance(msg[0], tuple):
                raise RuntimeError("could not fetch message from old account")
            meta, raw = msg[0]

            # Don't carry over \Recent, or a pending \Deleted mark, onto the new copy.
            flags = [f for f in imaplib.ParseFlags(meta)
                     if f.lower() not in (b"\\recent", b"\\deleted")]
            if not any(f.lower() == b"\\seen" for f in flags):
                flags.append(b"\\Seen")  # copies are always marked as read
            flag_str = "(" + " ".join(f.decode() for f in flags) + ")"
            date = imaplib.Internaldate2tuple(meta)

            dest = dest_folder_for(folder)
            token = message_token(BytesHeaderParser().parsebytes(raw))

            # Is it already on the new account (e.g. an earlier run was cut short before it
            # could save its progress)? Only emails with a Message-ID are matched this way,
            # so two different emails are never mistaken for each other.
            already = False
            if token.startswith("id:"):
                existing = DEST_EXISTING.get(dest)
                if existing is None:
                    existing = DEST_EXISTING[dest] = dest_tokens(new, dest) or Counter()
                if existing[token] > 0:
                    existing[token] -= 1
                    already = True

            if already:
                state[folder]["done"].add(uid)
                state[folder]["pending"][uid] = token
                PRESENT.add((folder, uid))
                batch_keys.add((folder, uid))
                stats["already_present"] += 1
                already_in_batch += 1
                if LOG is not None:
                    LOG.status(folder, uid, STATUS_RECEIVED, new_folder=dest)
            else:
                typ, resp = append_with_retry(new, dest, flag_str, date, raw)
                if typ != "OK":
                    raise RuntimeError(f"new account rejected message: {resp}")

                state[folder]["done"].add(uid)
                state[folder]["pending"][uid] = token
                APPENDED[(folder, uid)] = (dest, parse_appenduid(resp))
                batch_keys.add((folder, uid))
                copied += 1
                if LOG is not None:
                    LOG.status(folder, uid, STATUS_SENT, new_folder=dest)
        except (imaplib.IMAP4.abort, OSError) as e:
            # Connection dropped: save progress, stop, and report what is left.
            save_state(state)
            log(f"  ! connection lost ({e}); stopping. Run the program again to continue.")
            return copied, failures, total - n + 1
        except KeyboardInterrupt:
            save_state(state)
            raise
        except Exception as e:
            info = describe_message(old, uid)
            failures.append({
                "Folder": folder,
                "UID": uid,
                "UIDVALIDITY": state[folder]["validity"],
                "Received": (
                    datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S") if ts else ""
                ),
                "From": info["from"],
                "To": info["to"],
                "Subject": info["subject"],
                "Date header": info["date"],
                "Message-ID": info["message-id"],
                "Error": str(e),
            })
            if LOG is not None:
                LOG.status(folder, uid, STATUS_NOT_SENT, note=f"Failed: {e}")
            log(f"  ! {folder} UID {uid}: {e}")

        if n % BATCH == 0 or n == total:
            if batch_keys:
                try:
                    c, deferred, _ = verify_and_tidy(
                        old, new, state, stats, only=set(batch_keys), final=False)
                    note = f" ({deferred} still to re-check at the end)" if deferred else ""
                    if already_in_batch:
                        note += f" [{already_in_batch} already on the new account, not copied again]"
                    log(f"  received on new account: {c} of {len(batch_keys)} confirmed "
                        f"in this batch{note}  | total received so far: {stats['confirmed']}")
                except (imaplib.IMAP4.abort, OSError) as e:
                    save_state(state)
                    log(f"  ! connection lost while confirming ({e}); stopping. "
                        "Run the program again to continue.")
                    return copied, failures, total - n
                batch_keys.clear()
                already_in_batch = 0
                current = None  # the old-account folder selection was changed by the tidy-up
            save_state(state)
            if LOG is not None and n != total:
                LOG.update(n, total)
        show_progress(n, total, copied, stats["confirmed"], len(failures), ts, started)

    save_state(state)
    return copied, failures, 0


# ---- confirming receipt on the new account ---------------------------------------------
def message_token(msg):
    """A fingerprint of an email's headers that is the same on the old and new account."""
    mid = " ".join(str(msg.get("Message-ID") or "").split()).lower()
    if mid:
        return "id:" + mid
    return hdr_token(msg)


def hdr_token(msg):
    """Fingerprint from sender + date + subject (used when there is no Message-ID)."""
    parts = [" ".join(str(msg.get(h) or "").split()) for h in ("From", "Date", "Subject")]
    return "hdr:" + "|".join(parts).lower()


def dest_tokens(new, dest):
    """Fingerprints of every email in a folder on the new account (None if unreadable)."""
    typ, _ = new.select(f'"{dest}"', readonly=True)
    if typ != "OK":
        return None
    typ, data = new.uid("SEARCH", None, "ALL")
    if typ != "OK":
        return None
    uids = data[0].split() if data and data[0] else []
    tokens = Counter()
    for i in range(0, len(uids), 500):
        chunk = b",".join(uids[i:i + 500]).decode()
        typ, resp = new.uid(
            "FETCH", chunk, "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID FROM DATE SUBJECT)])"
        )
        if typ != "OK":
            return None
        for item in resp:
            if isinstance(item, tuple):
                tokens[message_token(BytesHeaderParser().parsebytes(item[1]))] += 1
    return tokens


def tokens_in_selected(conn, uids):
    """{uid: fingerprint} for specific messages in the folder that is already selected."""
    found = {}
    for i in range(0, len(uids), 500):
        chunk = ",".join(str(u) for u in uids[i:i + 500])
        typ, resp = conn.uid(
            "FETCH", chunk, "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID FROM DATE SUBJECT)])"
        )
        if typ != "OK":
            return None
        for item in resp:
            if isinstance(item, tuple):
                m = UID_RE.search(item[0])
                if m:
                    found[int(m.group(1))] = message_token(
                        BytesHeaderParser().parsebytes(item[1]))
    return found


def fetch_tokens_by_uid(new, dest, uids):
    """{uid: fingerprint} for specific messages in a folder on the new account (None on error)."""
    typ, _ = new.select(f'"{dest}"', readonly=True)
    if typ != "OK":
        return None
    return tokens_in_selected(new, uids)


def fetch_unseen(conn, uids):
    """{uid: True} for the emails that are currently UNREAD in the selected folder."""
    unseen = {}
    for i in range(0, len(uids), 500):
        chunk = ",".join(str(u) for u in uids[i:i + 500])
        typ, resp = conn.uid("FETCH", chunk, "(FLAGS)")
        if typ != "OK":
            continue
        for item in resp:
            line = item[0] if isinstance(item, tuple) else item
            if not isinstance(line, bytes):
                continue
            m = UID_RE.search(line)
            if m and b"\\seen" not in line.lower():
                unseen[int(m.group(1))] = True
    return unseen


def verify_and_tidy(old, new, state, stats, only=None, final=True):
    """Confirm copied emails arrived on the new account, then tidy the old account.

    final=False (used every BATCH emails): quick check of just those emails by the UID the
    new server gave them; anything not confirmed is left pending for the final pass.
    final=True: thorough check of everything still pending (also leftovers from an earlier
    run) by looking through the new folders; emails still not found are reported.

    Only CONFIRMED emails are marked read / moved on the old account.
    Returns (confirmed, deferred, missing) counts for this call.
    """
    by_dest = {}
    for folder, entry in state.items():
        for uid, token in sorted(entry["pending"].items()):
            if only is not None and (folder, uid) not in only:
                continue
            by_dest.setdefault(dest_folder_for(folder), []).append((folder, uid, token))
    if not by_dest:
        return 0, 0, 0

    if final:
        total = sum(len(v) for v in by_dest.values())
        print(f"Confirming receipt of {total} email(s) on {NEW_USER} ...")

    confirmed, missing, deferred = [], [], 0
    for dest, entries in by_dest.items():
        if final:
            print(f"  checking '{dest}' ...")

        # Emails we found already sitting in this folder at copy time are confirmed already.
        present_here = [(f, u) for f, u, t in entries if (f, u) in PRESENT]
        present_tokens = Counter(t for f, u, t in entries if (f, u) in PRESENT)
        entries = [e for e in entries if (e[0], e[1]) not in PRESENT]

        # Quick check: look at exactly the messages the server said it stored.
        quick = []
        for folder, uid, token in entries:
            where = APPENDED.get((folder, uid))
            if where and where[0] == dest and where[1]:
                quick.append((folder, uid, token, where[1]))
        confirmed_here, fast_tokens = list(present_here), Counter(present_tokens)
        if quick:
            found = fetch_tokens_by_uid(new, dest, [q[3] for q in quick])
            if found is not None:
                for folder, uid, token, dest_uid in quick:
                    if found.get(dest_uid) == token:
                        confirmed_here.append((folder, uid))
                        fast_tokens[token] += 1
        done_keys = set(confirmed_here)
        rest = [(f, u, t) for f, u, t in entries if (f, u) not in done_keys]

        if rest:
            if not final:
                deferred += len(rest)
            else:
                available = dest_tokens(new, dest)
                if available is None:
                    deferred += len(rest)
                    print(f"  ! could not read '{dest}' on the new account; "
                          "will check again next time")
                else:
                    available.subtract(fast_tokens)
                    for folder, uid, token in rest:
                        if available[token] > 0:
                            available[token] -= 1
                            confirmed_here.append((folder, uid))
                        else:
                            missing.append((folder, uid, dest))
        confirmed.extend(confirmed_here)

    # Not found on the new account: describe them, and make sure they are copied again.
    if missing:
        grouped = {}
        for folder, uid, dest in missing:
            grouped.setdefault(folder, []).append((uid, dest))
        for folder, lst in grouped.items():
            readable = old.select(f'"{folder}"', readonly=True)[0] == "OK"
            for uid, dest in lst:
                info = (describe_message(old, uid) if readable else
                        {"from": "", "to": "", "subject": "", "date": "", "message-id": ""})
                stats["unconfirmed"].append({
                    "Folder": folder, "UID": uid,
                    "UIDVALIDITY": state[folder]["validity"], "Received": "",
                    "From": info["from"], "To": info["to"], "Subject": info["subject"],
                    "Date header": info["date"], "Message-ID": info["message-id"],
                    "Error": f"not found in '{dest}' on the new account after copying",
                })
                log(f"  ! NOT received on new account: {folder} UID {uid} "
                    f"{info['subject'][:40]!r} (will be copied again next run)")
                if LOG is not None:
                    LOG.status(folder, uid, STATUS_NOT_SENT,
                               note="Accepted by the new account but not found there "
                                    "afterwards - it will be copied again next run",
                               old_mailbox="Left in its original folder")
                state[folder]["done"].discard(uid)
                state[folder]["pending"].pop(uid, None)
        save_state(state)

    # Tidy the old account, ONLY for emails whose arrival was confirmed above.
    # (Unconfirmed and not-yet-checked emails are never moved.)
    if confirmed:
        grouped = {}
        for folder, uid in confirmed:
            grouped.setdefault(folder, []).append(uid)
        handled = 0
        for folder, uids in grouped.items():
            selected = True
            unseen = {}
            if MOVE_OLD:
                selected = old.select(f'"{folder}"', readonly=False)[0] == "OK"
                if selected:
                    unseen = fetch_unseen(old, uids)  # remember which were unread
            for uid in uids:
                token = state[folder]["pending"].get(uid)
                if MOVE_OLD:
                    try:
                        if not selected:
                            raise RuntimeError(f"could not open '{folder}' for changes")
                        moved, mig_uid = mark_read_and_move(old, uid)
                        if moved:
                            stats["moved"] += 1
                            if LOG is not None:
                                LOG.set_mailbox(folder, uid,
                                                f"Marked read and moved to '{MIGRATED_PATH}'")
                            if token:
                                # Ledger entry: lets the final check put it back if the
                                # new account turns out not to have it.
                                state[folder]["moved"][uid] = {
                                    "token": token, "mig_uid": mig_uid,
                                    "dest": dest_folder_for(folder),
                                    "unseen": bool(unseen.get(uid)),
                                }
                    except (imaplib.IMAP4.abort, OSError):
                        raise
                    except Exception as e:
                        stats["move_problems"].append(
                            {"Folder": folder, "UID": uid, "Error": str(e)})
                        log(f"  ! confirmed, but old-account tidy-up failed for "
                            f"{folder} UID {uid}: {e}")
                state[folder]["pending"].pop(uid, None)
                stats["confirmed"] += 1
                if LOG is not None:
                    LOG.status(folder, uid, STATUS_RECEIVED,
                               old_mailbox=(None if MOVE_OLD else "Left untouched"))
                handled += 1
                if handled % 50 == 0:
                    save_state(state)
        save_state(state)
    return len(confirmed), deferred, len(missing)


def find_migrated_folder(old):
    for name, _ in list_folders(old):
        if is_migrated_folder(name):
            return name
    return None


def locate_in_migrated(old, info):
    """UID of a moved email inside the (already selected) migrated folder, or None."""
    token = info["token"]
    mig_uid = info.get("mig_uid")
    if mig_uid:
        found = tokens_in_selected(old, [mig_uid]) or {}
        if found.get(mig_uid) == token:
            return mig_uid
    if token.startswith("id:"):
        return find_by_message_id(old, token[3:])
    return None


def restore_missing(old, state, stats, missing):
    """Move emails that are NOT on the new account back out of the migrated folder."""
    where = MIGRATED_PATH or find_migrated_folder(old)
    print(f"  ! {len(missing)} email(s) were moved to '{where}' but are NOT on the new "
          "account. Moving them back ...")
    base = {"UIDVALIDITY": "", "Received": ""}

    def problem(folder, uid, info, why):
        stats["restore_problems"].append({**base, "Folder": folder, "UID": uid, "From": "",
                                          "To": "", "Subject": "", "Date header": "",
                                          "Message-ID": info["token"], "Error": why})
        log(f"  ! could not move back {folder} UID {uid}: {why}")

    if not where or old.select(f'"{where}"', readonly=False)[0] != "OK":
        for folder, uid, info in missing:
            problem(folder, uid, info, "could not open the migrated folder")
        return

    if not OLD_CAPS:
        try:
            typ, data = old.capability()
            OLD_CAPS.update(data[0].decode().upper().split())
        except Exception:
            pass

    unread_again = {}  # target folder -> uids in it that should go back to unread
    for folder, uid, info in missing:
        target = folder if RESTORE_TO_ORIGINAL_FOLDER else "INBOX"
        try:
            mig_uid = locate_in_migrated(old, info)
            if mig_uid is None:
                problem(folder, uid, info, f"not on the new account, and could not be found in "
                                           f"'{where}' either - please check by hand")
                state[folder]["moved"].pop(uid, None)
                continue
            desc = describe_message(old, mig_uid)
            typ, resp = old.uid("COPY", str(mig_uid), f'"{target}"')
            if typ != "OK":
                raise RuntimeError(f"could not copy back into '{target}': {resp}")
            new_uid = parse_copyuid(resp)
            typ, resp = old.uid("STORE", str(mig_uid), "+FLAGS", "(\\Deleted)")
            if typ != "OK":
                raise RuntimeError(f"copied back, but could not clear it from '{where}': {resp}")
            _expunge_one(old, str(mig_uid))
            if info.get("unseen") and new_uid:
                unread_again.setdefault(target, []).append(new_uid)

            state[folder]["moved"].pop(uid, None)
            state[folder]["done"].discard(uid)
            if LOG is not None:
                key_folder, key_uid = folder, uid
                if new_uid:
                    LOG.rekey(folder, uid, target, new_uid)
                    key_folder, key_uid = target, new_uid
                LOG.status(key_folder, key_uid, STATUS_NOT_SENT,
                           note="Not found on the new account at the final check - it will be "
                                "copied again next run",
                           old_mailbox=f"Moved back to '{target}'")
            stats["restored"].append({
                **base, "Folder": target, "UID": new_uid or "",
                "From": desc["from"], "To": desc["to"], "Subject": desc["subject"],
                "Date header": desc["date"], "Message-ID": desc["message-id"],
                "Error": (f"not found on the new account at the final check; moved back from "
                          f"'{where}' to '{target}' on the old account "
                          "(it will be copied again next run)"),
            })
            log(f"  ! NOT on new account - moved back to '{target}': "
                f"{desc['subject'][:50]!r}")
        except (imaplib.IMAP4.abort, OSError):
            raise
        except Exception as e:
            problem(folder, uid, info, str(e))

    for target, uids in unread_again.items():  # put back the unread marker we had removed
        if old.select(f'"{target}"', readonly=False)[0] == "OK":
            for u in uids:
                old.uid("STORE", str(u), "-FLAGS", "(\\Seen)")


def audit_moved(old, new, state, stats):
    """Final safety check of every email we moved to the migrated folder.

    Each one must still be found on the new account. Any that is not is moved back to the
    old mailbox, and (being back in the old folder with a new UID) is copied again next run.
    """
    by_dest = {}
    for folder, entry in state.items():
        for uid, info in sorted(entry["moved"].items()):
            by_dest.setdefault(info["dest"], []).append((folder, uid, info))
    if not by_dest:
        return
    total = sum(len(v) for v in by_dest.values())
    print(f"Final check: making sure the {total} email(s) moved to the migrated folder "
          f"are really on {NEW_USER} ...")

    ok, missing = [], []
    for dest, entries in by_dest.items():
        available = dest_tokens(new, dest)
        if available is None:
            stats["audit_unchecked"] += len(entries)
            print(f"  ! could not read '{dest}' on the new account; these emails stay as they "
                  "are and will be checked again next time")
            continue
        for folder, uid, info in entries:
            if available[info["token"]] > 0:
                available[info["token"]] -= 1
                ok.append((folder, uid))
            else:
                missing.append((folder, uid, info))

    for folder, uid in ok:
        state[folder]["moved"].pop(uid, None)
    stats["audited_ok"] += len(ok)
    save_state(state)
    if missing:
        try:
            restore_missing(old, state, stats, missing)
        finally:
            save_state(state)


def finish_pending(old, new, state, stats):
    """Final pass: confirm anything still pending, then re-check what was moved.

    Survives a dropped connection (the work resumes next run).
    """
    try:
        verify_and_tidy(old, new, state, stats, final=True)
        audit_moved(old, new, state, stats)
    except (imaplib.IMAP4.abort, OSError) as e:
        save_state(state)
        log(f"  ! connection lost while confirming ({e}). Run the program again; "
            "the confirmation and tidy-up will resume where they stopped.")
    except KeyboardInterrupt:
        save_state(state)
        raise
    stats["unchecked"] = sum(len(e["pending"]) for e in state.values())
    if stats["unconfirmed"] and not stats["report"]:
        stats["report"] = write_failures(stats["unconfirmed"], prefix="not_confirmed_",
                                         title="Not confirmed")
    if (stats["restored"] or stats["restore_problems"]) and not stats["restore_report"]:
        stats["restore_report"] = write_failures(
            stats["restored"] + stats["restore_problems"], prefix="moved_back_",
            title="Moved back")
    return stats


def print_verification(stats):
    checked = stats["confirmed"] + len(stats["unconfirmed"]) + stats["unchecked"]
    audited = (stats["audited_ok"] + len(stats["restored"]) + len(stats["restore_problems"])
               + stats["audit_unchecked"])
    if not checked and not audited:
        return
    if checked:
        print(f"Confirmed received:  {stats['confirmed']} of {checked} on {NEW_USER}")
        if stats["unconfirmed"]:
            print(f"NOT confirmed:       {len(stats['unconfirmed'])} (not found on the new account "
                  "after copying; they were NOT moved on the old account and will be copied "
                  "again next time)")
            print(f"                     listed in: {stats['report']}")
        if stats["unchecked"]:
            print(f"Could not check:     {stats['unchecked']} (left untouched on the old account; "
                  "they will be checked next time you run this)")
        if MOVE_OLD:
            where = f"'{MIGRATED_PATH}'" if MIGRATED_PATH else "(no folder available)"
            print(f"Moved to {where} on old account: {stats['moved']}")
            if stats["move_problems"]:
                print(f"Confirmed, but old-account tidy-up failed for: {len(stats['move_problems'])} "
                      "(see messages above; the copies on the new account are fine)")
    if audited:
        print(f"Final check:         {stats['audited_ok']} moved email(s) confirmed on "
              f"{NEW_USER} again")
        if stats["restored"]:
            print(f"MOVED BACK:          {len(stats['restored'])} email(s) were not found on the new "
                  "account, so they were moved back out of the migrated folder on the old account "
                  "and will be copied again next time")
        if stats["restore_problems"]:
            print(f"COULD NOT MOVE BACK: {len(stats['restore_problems'])} (please check these by hand)")
        if stats["restored"] or stats["restore_problems"]:
            print(f"                     listed in: {stats['restore_report']}")
        if stats["audit_unchecked"]:
            print(f"Not re-checked:      {stats['audit_unchecked']} (will be checked next time)")


def write_failures(failures, prefix="failed_emails_", title="Failed emails"):
    """Write failed emails to an Excel sheet (CSV if openpyxl is missing)."""
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        path = os.path.join(BASE_DIR, f"{prefix}{stamp}.csv")
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=FAILURE_COLUMNS)
            writer.writeheader()
            writer.writerows(failures)
        print("  (openpyxl is not installed, so a CSV was written instead.)")
        return path

    path = os.path.join(BASE_DIR, f"{prefix}{stamp}.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = title

    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color="305496")
    body_font = Font(name="Arial")

    def put(row, col, value, font):
        cell = ws.cell(row=row, column=col)
        text = ILLEGAL_XLSX_CHARS.sub("", value) if isinstance(value, str) else value
        cell.value = text
        if isinstance(text, str):
            cell.data_type = "s"  # never treat text like "=foo" as a formula
        cell.font = font
        return cell

    for col, name in enumerate(FAILURE_COLUMNS, 1):
        c = put(1, col, name, header_font)
        c.fill = header_fill
        c.alignment = Alignment(vertical="center")

    for row, rec in enumerate(failures, 2):
        for col, name in enumerate(FAILURE_COLUMNS, 1):
            c = put(row, col, rec[name], body_font)
            c.alignment = Alignment(vertical="top", wrap_text=(name in ("Subject", "Error")))

    widths = {"Folder": 18, "UID": 8, "UIDVALIDITY": 13, "Received": 20, "From": 32,
              "To": 32, "Subject": 50, "Date header": 32, "Message-ID": 40, "Error": 60}
    for col, name in enumerate(FAILURE_COLUMNS, 1):
        ws.column_dimensions[get_column_letter(col)].width = widths[name]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wb.save(path)
    return path


def confirm_copy(items):
    """Show how many emails are about to be copied; return True to proceed."""
    by_folder = Counter(folder for _, folder, _ in items)
    print()
    print(f"{len(items)} email(s) to be copied to {NEW_USER}:")
    for folder, count in sorted(by_folder.items()):
        print(f"  {count:>7}  {folder}  ->  {dest_folder_for(folder)}")
    return input("Start copying? [y/N]: ").strip().lower() in ("y", "yes")


def close_sessions(*conns):
    for conn in conns:
        try:
            conn.logout()
        except Exception:
            pass


def open_sessions(old_pw, new_pw):
    """Log in to both accounts and prepare the destination folders."""
    old = connect(OLD_HOST, OLD_USER, old_pw, "OLD")
    try:
        new = connect(NEW_HOST, NEW_USER, new_pw, "NEW")
    except Exception:
        close_sessions(old)
        raise
    try:
        CREATED_DEST.clear()
        APPENDED.clear()
        PRESENT.clear()
        DEST_EXISTING.clear()
        list_folders(old)  # learns each old folder's hierarchy delimiter
        if MOVE_OLD and not ensure_migrated_folder(old):
            print(f"  note: could not create a '{MIGRATED_FOLDER}' folder on the old account, "
                  "so copied emails will only be marked as read there.")
    except Exception:
        close_sessions(old, new)
        raise
    return old, new


def copy_with_summary(old, new, items, state):
    """Confirm, copy the items newest first, confirm receipt, and print the summary."""
    total = len(items)
    if not confirm_copy(items):
        print("Cancelled. Nothing was copied.")
        return

    print()
    print("REMINDER: keep this computer on and plugged in. To stop part-way, press Ctrl+C,")
    print("then run the program again later with the same details to carry on.")
    print()
    print("Copying, newest first (receipt on the new account is confirmed every "
          f"{BATCH} emails)...")
    stats = new_stats()
    if LOG is not None:
        LOG.last_write_end, LOG.batches_since, LOG.every_batches = time.time(), 0, 1
    try:
        copied, failures, not_attempted = copy_messages(old, new, items, state, stats)
        print()
        finish_pending(old, new, state, stats)
    finally:
        if LOG is not None:
            LOG.flush("final update", final=True)

    print()
    print("===== Summary =====")
    print(f"To be sent:          {total}")
    print(f"Successfully sent:   {copied}")
    if stats["already_present"]:
        print(f"Already on new acct: {stats['already_present']} "
              "(found there from an earlier run, so not copied again)")
    print(f"Failed:              {len(failures)}")
    if not_attempted:
        print(f"Not attempted:       {not_attempted} (connection lost; run again to continue)")
    print_verification(stats)
    if LOG is not None:
        print(f"Excel log:           {LOG.xlsx_path}")
    if failures:
        path = write_failures(failures)
        print(f"Failed emails listed in: {path}")
        print("(Failed emails are retried automatically the next time you run this, "
              "or you can retry from that file using menu option 2.)")


def run_migration(old_pw, new_pw, inbox_only):
    old, new = open_sessions(old_pw, new_pw)
    try:
        state = load_state()
        start_log(old, new, state)

        folders = []
        for name, flags in list_folders(old):
            if inbox_only and name.lower() != "inbox":
                continue
            if is_migrated_folder(name):
                print(f"{name}: skipped (already-migrated emails)")
                continue
            if is_junk(name, flags):
                print(f"{name}: skipped (trash/spam)")
                continue
            folders.append(name)

        items = collect_work(old, folders, state)
        if LOG is not None:
            LOG.flush("scan complete - every email to be copied is now listed")
        if not items:
            print("Nothing new to copy.")
            print_verification(finish_pending(old, new, state, new_stats()))
            if LOG is not None:
                LOG.flush("final update", final=True)
                print(f"Excel log:           {LOG.xlsx_path}")
            return
        copy_with_summary(old, new, items, state)
    finally:
        close_sessions(old, new)


# ---- retry from a failed-emails spreadsheet ---------------------------------------
def newest_failure_file():
    try:
        names = [n for n in os.listdir(BASE_DIR)
                 if n.startswith(("failed_emails_", "not_confirmed_"))
                 and n.lower().endswith((".xlsx", ".csv"))]
    except OSError:
        return ""
    if not names:
        return ""
    names.sort(key=lambda n: os.path.getmtime(os.path.join(BASE_DIR, n)), reverse=True)
    return os.path.join(BASE_DIR, names[0])


def read_failure_file(path):
    """Read a failed-emails .xlsx or .csv written by this program into a list of dicts."""
    path = path.strip().strip('"').strip("'")
    if not os.path.isfile(path):
        raise RuntimeError(f"File not found: {path}")
    ext = os.path.splitext(path)[1].lower()
    rows = []
    if ext == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            rows = [{(k or "").strip(): (v or "") for k, v in r.items()}
                    for r in csv.DictReader(f)]
    elif ext in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise RuntimeError("Reading .xlsx files needs openpyxl "
                               "(pip install openpyxl), or save the sheet as .csv.") from None
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            it = ws.iter_rows(values_only=True)
            header = [("" if h is None else str(h).strip()) for h in next(it, [])]
            for r in it:
                if all(v is None or str(v).strip() == "" for v in r):
                    continue
                rows.append({header[i]: ("" if v is None else str(v))
                             for i, v in enumerate(r) if i < len(header)})
        finally:
            wb.close()
    else:
        raise RuntimeError("Please choose a .xlsx or .csv file made by this program.")

    if not rows or not {"Folder", "UID"} <= set(rows[0]):
        raise RuntimeError("That file doesn't look like a failed-emails sheet "
                           "(it needs 'Folder' and 'UID' columns, and at least one row).")
    return rows


def normalise(text):
    return " ".join((text or "").split()).lower()


def find_by_message_id(old, message_id):
    """UID of the message with this Message-ID in the selected folder, or None."""
    try:
        typ, data = old.uid("SEARCH", None, "HEADER", "Message-ID", f'"{message_id}"')
    except imaplib.IMAP4.error:
        return None
    if typ != "OK" or not data or not data[0]:
        return None
    return int(data[0].split()[0])


def locate_messages(old, rows, state):
    """Match spreadsheet rows to messages that currently exist on the old account.

    Safety: a UID is only trusted if the folder's UIDVALIDITY still matches the one
    recorded in the sheet. Otherwise (or if UIDVALIDITY is missing and the subject doesn't
    match) it falls back to the Message-ID header, and skips the row if that fails.
    Returns (items, skipped) where items are (timestamp, folder, uid).
    """
    by_folder = {}
    for r in rows:
        by_folder.setdefault(r["Folder"], []).append(r)

    items, skipped, seen = [], [], set()
    for folder, frows in by_folder.items():
        typ, _ = old.select(f'"{folder}"', readonly=True)
        if typ != "OK":
            skipped += [(r, "folder not found on the old account") for r in frows]
            continue

        validity = old.response("UIDVALIDITY")[1][0].decode()
        entry = state.get(folder)
        if not entry or entry["validity"] != validity:
            entry = state[folder] = new_entry(validity)

        _, data = old.uid("SEARCH", None, "ALL")
        existing = {int(u) for u in data[0].split()}
        dates = message_dates(old) if existing else {}

        for r in frows:
            try:
                sheet_uid = int(float(r["UID"]))
            except ValueError:
                skipped.append((r, "UID is not a number"))
                continue
            sheet_validity = (r.get("UIDVALIDITY") or "").strip()
            sheet_validity = str(int(float(sheet_validity))) if sheet_validity else ""
            mid = (r.get("Message-ID") or "").strip()
            subject = normalise(r.get("Subject"))

            found = None
            if sheet_uid in existing:
                if sheet_validity:
                    if sheet_validity == validity:
                        found = sheet_uid
                else:
                    # Old-style sheet: confirm it's the same email before trusting the UID.
                    if not subject or normalise(
                            describe_message(old, sheet_uid)["subject"]) == subject:
                        found = sheet_uid
            if found is None and mid:
                found = find_by_message_id(old, mid)
            if found is None:
                skipped.append((r, "could not find this email on the old account any more"))
                continue
            if found in entry["done"]:
                skipped.append((r, "already copied"))
                continue
            if (folder, found) in seen:
                continue
            seen.add((folder, found))
            items.append((dates.get(found, 0.0), folder, found))

        if LOG is not None:
            folder_uids = [u for _, f, u in items if f == folder]
            hdrs = headers_in_selected(old, folder_uids) or {} if folder_uids else {}
            for u in folder_uids:
                LOG.add_todo(folder, u, hdrs.get(u), dates.get(u, 0.0))

    items.sort(key=lambda x: (x[0], x[2]), reverse=True)  # newest first
    return items, skipped


def retry_from_file(old_pw, new_pw, path):
    rows = read_failure_file(path)
    print(f"Read {len(rows)} email(s) from {path}")
    old, new = open_sessions(old_pw, new_pw)
    try:
        state = load_state()
        start_log(old, new, state)
        items, skipped = locate_messages(old, rows, state)
        if LOG is not None:
            LOG.flush("scan complete - every email to be retried is now listed")
        if skipped:
            print(f"{len(skipped)} email(s) from the file will be skipped:")
            for r, why in skipped[:20]:
                label = (r.get("Subject") or "").strip()[:40]
                print(f"  - {r.get('Folder')} UID {r.get('UID')} {label!r}: {why}")
            if len(skipped) > 20:
                print(f"  ... and {len(skipped) - 20} more")
        if not items:
            print("Nothing to retry.")
            print_verification(finish_pending(old, new, state, new_stats()))
            if LOG is not None:
                LOG.flush("final update", final=True)
                print(f"Excel log:           {LOG.xlsx_path}")
            return
        copy_with_summary(old, new, items, state)
    finally:
        close_sessions(old, new)


# =============================================================================
# Option 3: check the 'migrated' folder against the new account (read-only)
# =============================================================================
AUDIT_FILE_NAME = "not recieved - requires further investigation.xlsx"  # spelling as requested
AUDIT_FETCH = "(RFC822.SIZE BODY.PEEK[HEADER.FIELDS (MESSAGE-ID FROM TO DATE SUBJECT CONTENT-TYPE)])"
SIZE_RE = re.compile(rb"RFC822\.SIZE (\d+)")
GMAIL_SIZE_LIMIT = 25 * 1024 * 1024
CATEGORY_ORDER = ["Financial", "School / academic", "Work", "Club", "Other important", ""]


def scan_headers(conn, folder, what, spec, show_every=2000):
    """{uid: details} for every email in a folder, printing progress. None if unreadable."""
    typ, _ = conn.select(f'"{folder}"', readonly=True)
    if typ != "OK":
        return None
    typ, data = conn.uid("SEARCH", None, "ALL")
    if typ != "OK":
        return None
    uids = [int(u) for u in (data[0].split() if data and data[0] else [])]
    total = len(uids)
    out = {}
    for i in range(0, total, 500):
        chunk = ",".join(str(u) for u in uids[i:i + 500])
        typ, resp = conn.uid("FETCH", chunk, spec)
        if typ != "OK":
            return None
        for item in resp:
            if isinstance(item, tuple):
                m = UID_RE.search(item[0])
                if not m:
                    continue
                info = header_info(item[1])
                sm = SIZE_RE.search(item[0])
                info["size"] = int(sm.group(1)) if sm else 0
                out[int(m.group(1))] = info
        done = min(i + 500, total)
        if done == total or done // show_every != (done - 500) // show_every:
            print(f"    {what}: {done:,} of {total:,}")
    if total == 0:
        print(f"    {what}: empty")
    return out


def possible_reason(info):
    reasons = []
    if info.get("size", 0) > GMAIL_SIZE_LIMIT:
        reasons.append("Larger than the 25 MB limit most providers (including Gmail) apply")
    if not info["token"].startswith("id:"):
        reasons.append("No Message-ID header, so it could only be matched on sender/date/subject")
    if info.get("ctype", "").startswith("multipart/mixed"):
        reasons.append("Has attachments")
    return "; ".join(reasons) or "Not found - reason unknown"


def find_elsewhere(new, unmatched, all_new, prefix_folders):
    """Look for emails outside the matching folders. Returns {uid: folder it was found in}."""
    found = {}
    if not unmatched:
        return found
    print(f"Looking for the other {len(unmatched)} email(s) anywhere else on the new account ...")
    has_all = any(b"\\All" in flags for _, flags in all_new)
    if has_all:
        # Gmail-style: 'All Mail' holds everything except Spam and Trash, so search those three.
        folders = [n for n, flags in all_new if flags & {b"\\All", b"\\Junk", b"\\Trash"}]
        remaining = [(u, i) for u, i in unmatched if i["token"].startswith("id:")]
        for folder in folders:
            if not remaining:
                break
            if new.select(f'"{folder}"', readonly=True)[0] != "OK":
                continue
            print(f"    searching '{folder}' for {len(remaining)} email(s) ...")
            for n, (uid, info) in enumerate(remaining, 1):
                mid = info["token"][3:]
                if '"' in mid or "\\" in mid:
                    continue
                if find_by_message_id(new, mid) is not None:
                    found[uid] = folder
                if n % 100 == 0:
                    print(f"      {n} of {len(remaining)} searched")
            remaining = [(u, i) for u, i in remaining if u not in found]
    else:
        others = [n for n, _ in all_new if n not in prefix_folders]
        where_id, where_hdr = {}, {}
        for folder in others:
            got = scan_headers(new, folder, f"new account '{folder}'", HEADER_FETCH)
            for info in (got or {}).values():
                where_hdr.setdefault(info["hdr_token"], folder)
                if info["token"].startswith("id:"):
                    where_id.setdefault(info["token"], folder)
        for uid, info in unmatched:
            folder = where_id.get(info["token"]) or where_hdr.get(info["hdr_token"])
            if folder:
                found[uid] = folder
    return found


def write_audit_workbook(path, summary, not_found, elsewhere, merged):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", start_color="305496", end_color="305496")
    head_font = Font(name="Arial", bold=True, color="FFFFFF")
    body_font = Font(name="Arial")
    bold = Font(name="Arial", bold=True)
    fills = {cat: PatternFill("solid", start_color=h, end_color=h)
             for cat, h in CATEGORY_FILLS.items()}

    def put(ws, row, col, value, font=body_font, fill=None, wrap=False):
        text = _xl_text(value) if isinstance(value, str) else value
        c = ws.cell(row=row, column=col, value=text)
        if isinstance(text, str) and text.startswith("="):
            c.data_type = "s"
        c.font = font
        if fill:
            c.fill = fill
        c.alignment = Alignment(vertical="top", wrap_text=wrap)
        return c

    def table(ws, columns, rows, fill_of=None):
        for col, (name, width) in enumerate(columns, 1):
            put(ws, 1, col, name, head_font, head_fill)
            ws.column_dimensions[get_column_letter(col)].width = width
        for r, values in enumerate(rows, 2):
            fill = fill_of(values) if fill_of else None
            for col, v in enumerate(values, 1):
                put(ws, r, col, v, fill=fill, wrap=(columns[col - 1][0] in ("Subject", "Possible reason", "Action taken")))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(rows) + 1}"

    wb = Workbook()
    ws = wb.active
    ws.title = "Not received"
    cols = [("Category", 17), ("From", 34), ("Subject", 54), ("Date", 17), ("To", 28),
            ("Size (MB)", 11), ("Possible reason", 56), ("Action taken", 36),
            ("Message-ID", 36), ("UID in 'migrated'", 16), ("Why flagged", 34)]
    table(ws, cols, [
        [r["category"], r["from"], r["subject"], r["date"], r["to"], r["size_mb"],
         r["possible"], r["action"], r["mid"], r["uid"], r["reason"]] for r in not_found
    ], fill_of=lambda v: fills.get(v[0]))

    ss = wb.create_sheet("Summary")
    ss.column_dimensions["A"].width = 62
    ss.column_dimensions["B"].width = 14
    ss.column_dimensions["C"].width = 70
    for r, line in enumerate(summary, 1):
        label, value, note = (list(line) + ["", ""])[:3]
        is_head = value == "" and note == "" and label
        put(ss, r, 1, label, bold if is_head else body_font)
        put(ss, r, 2, value)
        put(ss, r, 3, note, wrap=True)
    base = len(summary) + 2
    put(ss, base, 1, "Colour key (for the 'Not received' sheet)", bold)
    for i, (cat, text) in enumerate(CATEGORY_KEY, 1):
        put(ss, base + i, 1, cat, fill=fills[cat])
        put(ss, base + i, 3, text, wrap=True)

    if elsewhere:
        we = wb.create_sheet("Found elsewhere")
        table(we, [("From", 34), ("Subject", 54), ("Date", 17), ("Found in folder", 30),
                   ("Message-ID", 36), ("UID in 'migrated'", 16)],
              [[i["from"], i["subject"], i["date"], f, i["mid"], u] for u, i, f in elsewhere])
    if merged:
        wm = wb.create_sheet("Duplicates")
        table(wm, [("From", 34), ("Subject", 54), ("Date", 17), ("Message-ID", 36),
                   ("UID in 'migrated'", 16),
                   ("Note", 70)],
              [[i["from"], i["subject"], i["date"], i["mid"], u,
                "Same email appears more than once in 'migrated'; one copy is on the new "
                "account (identical emails are normally kept only once)"] for u, i in merged])

    tmp = path + ".tmp"
    wb.save(tmp)
    try:
        os.replace(tmp, path)
        return path
    except PermissionError:
        alt = os.path.splitext(path)[0] + time.strftime("_%Y%m%d_%H%M%S") + ".xlsx"
        os.replace(tmp, alt)
        print(f"  ! '{os.path.basename(path)}' is open in Excel, so this was saved as "
              f"'{os.path.basename(alt)}' instead.")
        return alt


def move_back_to_inbox(old, path, items):
    """Move emails from the migrated folder back to the Inbox, marked as unread.

    items: [(uid, details)] of emails in the migrated folder.
    Returns ([(uid, uid_in_inbox_or_None, details)], {uid: reason it could not be moved}).
    """
    moved, problems = [], {}
    if old.select(f'"{path}"', readonly=False)[0] != "OK":
        return moved, {u: f"could not open '{path}' for changes" for u, _ in items}
    if not OLD_CAPS:
        try:
            typ, data = old.capability()
            OLD_CAPS.update(data[0].decode().upper().split())
        except Exception:
            pass
    total = len(items)
    print(f"Moving {total} email(s) back to the Inbox ...")
    for n, (uid, info) in enumerate(items, 1):
        try:
            # Safety: make sure this is still the very same email we checked.
            current = tokens_in_selected(old, [uid]) or {}
            if current.get(uid) != info["token"]:
                problems[uid] = (f"it is no longer at that position in '{path}' "
                                 "(the folder changed during the check)")
                continue
            typ, resp = old.uid("COPY", str(uid), '"INBOX"')
            if typ != "OK":
                raise RuntimeError(f"could not copy into the Inbox: {resp}")
            inbox_uid = parse_copyuid(resp)
            typ, resp = old.uid("STORE", str(uid), "+FLAGS", "(\\Deleted)")
            if typ != "OK":
                raise RuntimeError(f"copied to the Inbox but could not remove it from "
                                   f"'{path}': {resp}")
            _expunge_one(old, str(uid))
            moved.append((uid, inbox_uid, info))
        except (imaplib.IMAP4.abort, OSError):
            raise
        except Exception as e:
            problems[uid] = str(e)
        if n % 50 == 0 or n == total:
            print(f"  {len(moved)} of {total} moved so far ...")

    # Mark them unread in the Inbox (and clear any leftover 'deleted' mark).
    if moved and old.select('"INBOX"', readonly=False)[0] == "OK":
        ids = [nu for _, nu, _ in moved if nu]
        for i in range(0, len(ids), 500):
            old.uid("STORE", ",".join(str(x) for x in ids[i:i + 500]),
                    "-FLAGS", "(\\Seen \\Deleted)")
        for uid, nu, info in moved:  # servers that don't report the new UID
            if not nu and info["token"].startswith("id:"):
                found = find_by_message_id(old, info["token"][3:])
                if found:
                    old.uid("STORE", str(found), "-FLAGS", "(\\Seen \\Deleted)")
    return moved, problems


def forget_moved_emails(moved):
    """Keep the progress file and Excel log consistent after emails were moved back."""
    if not moved:
        return
    try:
        if STATE_FILE and os.path.exists(STATE_FILE):
            state = load_state()
            want = Counter(info["token"] for _, _, info in moved)
            for entry in state.values():
                for uid, rec in list(entry["moved"].items()):
                    if want[rec["token"]] > 0:
                        want[rec["token"]] -= 1
                        entry["moved"].pop(uid)
            save_state(state)
        if LOG_JSON and os.path.exists(LOG_JSON):
            lg = MigrationLog(LOG_XLSX, LOG_JSON)
            lg.load()
            keys = {}
            for key, row in lg.rows.items():
                if row["status"] != STATUS_NOT_SENT:
                    keys.setdefault(row["token"], []).append(key)
            for uid, inbox_uid, info in moved:
                lst = keys.get(info["token"])
                if not lst:
                    continue
                row = lg.rows.pop(lst.pop())
                row.update(status=STATUS_NOT_SENT, updated=lg._now(),
                           notes="Not found on the new account when the 'migrated' folder was "
                                 "checked - moved back to the Inbox to be copied again",
                           old_mailbox="Moved back to the Inbox (unread)")
                if inbox_uid:
                    row.update(key=lg.key("INBOX", inbox_uid), uid=inbox_uid,
                               old_folder="INBOX", new_folder=dest_folder_for("INBOX"),
                               backfilled=False, claimed=True)
                lg.rows[row["key"]] = row
            lg.flush("updated after the check of the 'migrated' folder")
    except Exception as e:
        print(f"  note: could not update the progress file / Excel log: {e}")


def audit_migrated(old_pw, new_pw):
    """Compare every email in the old account's migrated folder with the new account."""
    old = connect(OLD_HOST, OLD_USER, old_pw, "OLD")
    try:
        new = connect(NEW_HOST, NEW_USER, new_pw, "NEW")
    except Exception:
        close_sessions(old)
        raise
    try:
        path = find_migrated_folder(old)
        if not path:
            print(f"There is no '{MIGRATED_FOLDER}' folder on the old account, so there is "
                  "nothing to check.")
            return
        print(f"Reading the '{path}' folder on the old account ...")
        old_infos = scan_headers(old, path, "old account", AUDIT_FETCH)
        if old_infos is None:
            raise RuntimeError(f"could not read the '{path}' folder on the old account")
        total = len(old_infos)
        if total == 0:
            print(f"The '{path}' folder is empty - nothing to check.")
            return

        # A) the matching folders on the new account
        all_new = list_folders(new)
        prefixes = (DEST_PREFIX,) + LEGACY_PREFIXES
        prefix_folders = [n for n, _ in all_new if n.startswith(prefixes)]
        prefix_text = " / ".join(f"'{p}...'" for p in prefixes
                                 if any(n.startswith(p) for n, _ in all_new)) or f"'{DEST_PREFIX}...'"
        print(f"Reading the {prefix_text} folders on the new account "
              f"({len(prefix_folders)} folders) ...")
        new_id, new_hdr = Counter(), Counter()
        on_new = 0
        for folder in prefix_folders:
            got = scan_headers(new, folder, f"new account '{folder}'", HEADER_FETCH)
            if got is None:
                print(f"  ! could not read '{folder}' on the new account")
                continue
            for info in got.values():
                on_new += 1
                new_hdr[info["hdr_token"]] += 1
                if info["token"].startswith("id:"):
                    new_id[info["token"]] += 1

        # B) match every migrated email
        print("Matching the emails ...")
        avail_id, avail_hdr = Counter(new_id), Counter(new_hdr)
        matched = by_hdr = 0
        merged, unmatched = [], []
        for uid in sorted(old_infos):
            info = old_infos[uid]
            tok, htok = info["token"], info["hdr_token"]
            if tok.startswith("id:") and new_id[tok] > 0:
                if avail_id[tok] > 0:
                    avail_id[tok] -= 1
                    if avail_hdr[htok] > 0:
                        avail_hdr[htok] -= 1
                    matched += 1
                else:
                    merged.append((uid, info))
            elif new_hdr[htok] > 0:
                if avail_hdr[htok] > 0:
                    avail_hdr[htok] -= 1
                    matched += 1
                    by_hdr += 1
                else:
                    merged.append((uid, info))
            else:
                unmatched.append((uid, info))

        # C) anything left: is it somewhere else on the new account?
        found_elsewhere = find_elsewhere(new, unmatched, all_new, prefix_folders)
        elsewhere = [(u, i, found_elsewhere[u]) for u, i in unmatched if u in found_elsewhere]
        missing = [(u, i) for u, i in unmatched if u not in found_elsewhere]

        def when(info):
            return (time.strftime("%Y-%m-%d %H:%M", time.localtime(info["ts"]))
                    if info.get("ts") else info.get("date_hdr", ""))

        elsewhere_rows = []
        for u, i, f in elsewhere:
            i = dict(i, date=when(i))
            elsewhere_rows.append((u, i, f))
        not_found = []
        for uid, info in missing:
            category, reason = classify(info["from_name"], info["from_addr"], info["subject"])
            not_found.append({
                "category": category, "reason": reason, "from": info["from"],
                "subject": info["subject"], "date": when(info), "to": info["to"],
                "size_mb": round(info.get("size", 0) / 1048576, 2),
                "possible": possible_reason(info), "mid": info["mid"], "uid": uid,
                "action": "",
            })
        # important categories first, newest first inside each category
        not_found.sort(key=lambda r: r["date"], reverse=True)
        not_found.sort(key=lambda r: CATEGORY_ORDER.index(r["category"]))
        merged_rows = [(u, dict(i, date=when(i))) for u, i in merged]

        print()
        print("===== Check of the migrated folder =====")
        print(f"Emails in '{path}':                  {total:,}")
        print(f"  Found on the new account:          {matched:,}")
        print(f"  Found elsewhere on new account:    {len(elsewhere):,}")
        print(f"  Duplicates (one copy is present):  {len(merged):,}")
        print(f"  NOT FOUND on the new account:      {len(missing):,}")
        print(f"Messages in the {prefix_text} folders on the new account: {on_new:,}")
        if missing:
            important = sum(1 for r in not_found if r["category"])
            print(f"  {important} of the {len(missing)} not-found emails look important "
                  "(coloured rows at the top of the sheet).")
        else:
            print("  Every email in the migrated folder is on the new account.")

        # Final step: put the emails that did NOT arrive back in the old Inbox, as unread.
        moved, problems, asked = [], {}, False
        if missing:
            asked = True
            print()
            print(f"{len(missing)} email(s) are NOT on the new account. They can be moved back out of")
            print(f"'{path}' into the Inbox on {OLD_USER}, marked as UNREAD, ready to be copied")
            print("again (run option 1 afterwards). Duplicates and emails found elsewhere are left alone.")
            if yes(f"Move these {len(missing)} email(s) back to the Inbox and mark them unread?"):
                moved, problems = move_back_to_inbox(old, path, missing)
                moved_ids = {u for u, _, _ in moved}
                for r in not_found:
                    if r["uid"] in moved_ids:
                        r["action"] = "Moved back to the Inbox (unread)"
                    else:
                        r["action"] = f"NOT moved: {problems.get(r['uid'], 'unknown problem')}"
                forget_moved_emails(moved)
                print(f"  Moved back to the Inbox (unread): {len(moved)}")
                if problems:
                    print(f"  Could NOT be moved: {len(problems)} (see the 'Action taken' column)")
                if moved:
                    print("  Run option 1 (Copy emails) to send them to the new account again.")
                    if any(r["size_mb"] * 1048576 > GMAIL_SIZE_LIMIT for r in not_found):
                        print("  Note: emails over 25 MB will be refused again - they will show in "
                              "the failed-emails sheet.")
            else:
                for r in not_found:
                    r["action"] = "Not moved (you chose not to)"
                print("  OK - nothing was moved.")

        summary = [
            ("Check of the migrated folder", "", ""),
            ("Checked on", time.strftime("%Y-%m-%d %H:%M:%S"), ""),
            ("Old account", OLD_USER, f"folder '{path}'"),
            ("New account", NEW_USER, ""),
            ("", "", ""),
            (f"Emails in the '{path}' folder", total, "every one of these was checked"),
            ("  Found on the new account", matched,
             f"in the {prefix_text} folders" + (f" ({by_hdr} matched on sender/date/subject because "
                                                       "the Message-ID differed or was missing)" if by_hdr else "")),
            ("  Found elsewhere on the new account", len(elsewhere),
             "not in a matching folder - see the 'Found elsewhere' sheet" if elsewhere else ""),
            ("  Duplicates (same email more than once)", len(merged),
             "one copy is on the new account - see the 'Duplicates' sheet" if merged else ""),
            ("  NOT FOUND on the new account", len(missing),
             "listed on the 'Not received' sheet - these need further investigation"),
        ]
        if asked:
            summary.append(("    Moved back to the Inbox (unread)", len(moved),
                            "ready to be copied again - run option 1" if moved else ""))
            if problems:
                summary.append(("    Could not be moved back", len(problems),
                                "see the 'Action taken' column"))
        summary += [
            ("", "", ""),
            (f"Messages in the {prefix_text} folders on the new account", on_new,
             "this is the figure to compare with the number of emails in 'migrated'"),
            (f"Difference ('{path}' minus new account)", total - on_new,
             "explained by duplicates, emails found elsewhere, and emails not found"),
            ("", "", ""),
            ("How emails were matched", "",
             "By Message-ID (a unique code in every email). Emails without one are matched on "
             "sender + date + subject."),
        ]

        out = os.path.join(BASE_DIR, AUDIT_FILE_NAME)
        saved = write_audit_workbook(out, summary, not_found, elsewhere_rows, merged_rows)
        print(f"Report: {saved}")
    finally:
        close_sessions(old, new)


# =============================================================================
# Option 4: move emails from the 'migrated' folder back to their original folders
# =============================================================================
RESTORE_REPORT_NAME = "moved back to original folders - report.xlsx"
RESTORE_CHUNK = 100   # emails moved per command (servers without UIDPLUS: one at a time)


def parse_uid_set(text):
    """'1:3,5' -> [1, 2, 3, 5]"""
    out = []
    for part in text.split(","):
        if ":" in part:
            a, b = part.split(":", 1)
            out.extend(range(int(a), int(b) + 1))
        elif part:
            out.append(int(part))
    return out


def parse_copyuid_map(resp):
    """{old uid: new uid} from a COPY response's [COPYUID validity src-set dst-set]."""
    text = b" ".join(x if isinstance(x, bytes) else str(x).encode() for x in (resp or []))
    m = re.search(rb"COPYUID \d+ ([\d:,]+) ([\d:,]+)", text)
    if not m:
        return {}
    src, dst = parse_uid_set(m.group(1).decode()), parse_uid_set(m.group(2).decode())
    return dict(zip(src, dst)) if len(src) == len(dst) else {}


def resolve_folder_name(name, old_names, delim):
    """Find the real name on the old account for a folder name we worked out."""
    if name.lower() == "inbox":
        candidates = ["INBOX"]
    else:
        d = delim or "/"
        converted = name.replace("/", d)
        candidates = [name, converted, f"INBOX{d}{converted}", f"INBOX{d}{name}"]
    for c in candidates:
        if c in old_names:
            return c
    lower = {n.lower(): n for n in old_names}
    for c in candidates:
        if c.lower() in lower:
            return lower[c.lower()]
    return None


def original_folder_name(dest, old_names, delim):
    """Which old-account folder a folder on the new account was made from."""
    rest = dest
    for prefix in (DEST_PREFIX,) + LEGACY_PREFIXES:
        if dest.startswith(prefix):
            rest = dest[len(prefix):]
            break
    return resolve_folder_name(rest, old_names, delim)


def _take(counter):
    """Use up one copy from a {folder: copies} counter; returns the folder or None."""
    if not counter:
        return None
    for folder in sorted(counter, key=lambda f: (-counter[f], f)):
        if counter[folder] > 0:
            counter[folder] -= 1
            return folder
    return None


def scan_new_prefix(new, all_new):
    """Fingerprint -> {folder: copies} for the matching folders on the new account."""
    prefixes = (DEST_PREFIX,) + LEGACY_PREFIXES
    folders = [n for n, _ in all_new if n.startswith(prefixes)]
    by_id, by_hdr = {}, {}
    for folder in folders:
        got = scan_headers(new, folder, f"new account '{folder}'", HEADER_FETCH)
        if got is None:
            print(f"  ! could not read '{folder}' on the new account")
            continue
        for info in got.values():
            by_hdr.setdefault(info["hdr_token"], Counter())[folder] += 1
            if info["token"].startswith("id:"):
                by_id.setdefault(info["token"], Counter())[folder] += 1
    return by_id, by_hdr, folders


def move_chunks(old, path, target, entries, results, problems, counter):
    """Move emails (dicts with uid/info/received) out of the selected migrated folder."""
    step = RESTORE_CHUNK if "UIDPLUS" in OLD_CAPS else 1
    for i in range(0, len(entries), step):
        chunk = entries[i:i + step]
        uids = [e["uid"] for e in chunk]
        current = tokens_in_selected(old, uids) or {}
        ok = []
        for e in chunk:
            if current.get(e["uid"]) == e["info"]["token"]:
                ok.append(e)
            else:
                problems[e["uid"]] = f"it is no longer where expected in '{path}' (changed during the process)"
        if not ok:
            continue
        ids = ",".join(str(e["uid"]) for e in ok)
        typ, resp = old.uid("COPY", ids, f'"{target}"')
        if typ != "OK":
            for e in ok:
                problems[e["uid"]] = f"could not copy into '{target}': {resp}"
            continue
        mapping = parse_copyuid_map(resp)
        typ, resp2 = old.uid("STORE", ids, "+FLAGS", "(\\Deleted)")
        if typ != "OK":
            for e in ok:
                problems[e["uid"]] = f"copied into '{target}' but could not be removed from '{path}': {resp2}"
            continue
        if "UIDPLUS" in OLD_CAPS:
            old.uid("EXPUNGE", ids)
        else:
            for e in ok:
                _expunge_one(old, str(e["uid"]))
        for e in ok:
            results.append({"token": e["info"]["token"], "folder": target,
                            "new_uid": mapping.get(e["uid"]), "received": e["received"],
                            "uid": e["uid"]})
        counter[0] += len(ok)
        print(f"  {counter[0]:,} moved so far ...")


def update_records_after_restore(results, validity_of):
    """Keep the progress file and Excel log consistent after emails were moved back."""
    if not results:
        return
    try:
        if STATE_FILE and os.path.exists(STATE_FILE):
            state = load_state()
            want = Counter(r["token"] for r in results)
            for entry in state.values():  # no longer sitting in 'migrated'
                for uid, rec in list(entry["moved"].items()):
                    if want[rec["token"]] > 0:
                        want[rec["token"]] -= 1
                        entry["moved"].pop(uid)
            for r in results:  # copied emails must not be copied again as 'new'
                if r["received"] and r["new_uid"] and validity_of.get(r["folder"]):
                    entry = state.get(r["folder"])
                    if entry is None:
                        entry = state[r["folder"]] = new_entry(validity_of[r["folder"]])
                    if entry["validity"] == validity_of[r["folder"]]:
                        entry["done"].add(r["new_uid"])
            save_state(state)
        if LOG_JSON and os.path.exists(LOG_JSON):
            lg = MigrationLog(LOG_XLSX, LOG_JSON)
            lg.load()
            keys = {}
            for key, row in lg.rows.items():
                keys.setdefault(row["token"], []).append(key)
            for r in results:
                lst = keys.get(r["token"])
                if not lst:
                    continue
                row = lg.rows.pop(lst.pop())
                row.update(updated=lg._now(),
                           old_mailbox=f"Moved back to '{r['folder']}' on the old account")
                if r["received"] is False:
                    row.update(status=STATUS_NOT_SENT,
                               notes="Not found on the new account - moved back so it can be "
                                     "copied again")
                if r["new_uid"]:
                    row.update(key=lg.key(r["folder"], r["new_uid"]), uid=r["new_uid"],
                               old_folder=r["folder"], new_folder=dest_folder_for(r["folder"]),
                               backfilled=False, claimed=True)
                lg.rows[row["key"]] = row
            lg.flush("updated after moving emails back to their original folders")
    except Exception as e:
        print(f"  note: could not update the progress file / Excel log: {e}")


def write_restore_report(path, summary, folder_rows, not_moved):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", start_color="305496", end_color="305496")
    head_font = Font(name="Arial", bold=True, color="FFFFFF")
    body_font = Font(name="Arial")
    bold = Font(name="Arial", bold=True)

    def put(ws, row, col, value, font=body_font, fill=None, wrap=False):
        text = _xl_text(value) if isinstance(value, str) else value
        c = ws.cell(row=row, column=col, value=text)
        if isinstance(text, str) and text.startswith("="):
            c.data_type = "s"
        c.font = font
        if fill:
            c.fill = fill
        c.alignment = Alignment(vertical="top", wrap_text=wrap)

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 60
    row = 1
    for label, value, note in summary:
        put(ws, row, 1, label, bold if (label and value == "" and note == "") else body_font)
        put(ws, row, 2, value)
        put(ws, row, 4, note, wrap=True)
        row += 1
    row += 1
    for col, name in enumerate(["Moved back into this folder", "Emails", "Of which not on the new account"], 1):
        put(ws, row, col, name, head_font, head_fill)
    for folder, count, missing in folder_rows:
        row += 1
        put(ws, row, 1, folder)
        put(ws, row, 2, count)
        put(ws, row, 3, missing)

    if not_moved:
        wn = wb.create_sheet("Not moved")
        cols = [("From", 34), ("Subject", 54), ("Date", 17), ("To", 28),
                ("Message-ID", 36), ("UID in 'migrated'", 16), ("Reason", 70)]
        for col, (name, width) in enumerate(cols, 1):
            put(wn, 1, col, name, head_font, head_fill)
            wn.column_dimensions[get_column_letter(col)].width = width
        for r, values in enumerate(not_moved, 2):
            for col, v in enumerate(values, 1):
                put(wn, r, col, v, wrap=(cols[col - 1][0] in ("Subject", "Reason")))
        wn.freeze_panes = "A2"
        wn.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(not_moved) + 1}"

    tmp = path + ".tmp"
    wb.save(tmp)
    try:
        os.replace(tmp, path)
        return path
    except PermissionError:
        alt = os.path.splitext(path)[0] + time.strftime("_%Y%m%d_%H%M%S") + ".xlsx"
        os.replace(tmp, alt)
        print(f"  ! '{os.path.basename(path)}' is open in Excel, so this was saved as "
              f"'{os.path.basename(alt)}' instead.")
        return alt


def restore_from_migrated(old_pw, new_pw):
    """Move every email in the migrated folder back to the folder it came from."""
    old = connect(OLD_HOST, OLD_USER, old_pw, "OLD")
    try:
        new = connect(NEW_HOST, NEW_USER, new_pw, "NEW")
    except Exception:
        close_sessions(old)
        raise
    try:
        path = find_migrated_folder(old)
        if not path:
            print(f"There is no '{MIGRATED_FOLDER}' folder on the old account, so there is "
                  "nothing to move back.")
            return
        print(f"Reading the '{path}' folder on the old account ...")
        old_infos = scan_headers(old, path, "old account", AUDIT_FETCH)
        if old_infos is None:
            raise RuntimeError(f"could not read the '{path}' folder on the old account")
        total = len(old_infos)
        if total == 0:
            print(f"The '{path}' folder is empty - nothing to move back.")
            return

        old_names = {n for n, _ in list_folders(old)}
        delim = next(iter(FOLDER_DELIMS.values()), "/")
        all_new = list_folders(new)
        print("Working out which folder each email came from ...")
        print("  (using the matching folders on the new account, and the Excel log if there is one)")
        by_id, by_hdr, _ = scan_new_prefix(new, all_new)

        log_folders = {}
        if LOG_JSON and os.path.exists(LOG_JSON):
            lg = MigrationLog(LOG_XLSX, LOG_JSON)
            lg.load()
            for row in lg.rows.values():
                if row.get("old_folder"):
                    log_folders.setdefault(row["token"], []).append(row["old_folder"])

        avail_id = {t: Counter(c) for t, c in by_id.items()}
        avail_hdr = {t: Counter(c) for t, c in by_hdr.items()}
        first_seen = {}
        plan, unknown = {}, []
        for uid in sorted(old_infos):
            info = old_infos[uid]
            tok, htok = info["token"], info["hdr_token"]
            dest = None
            if tok.startswith("id:"):
                dest = _take(avail_id.get(tok))
                if dest:
                    if avail_hdr.get(htok, Counter())[dest] > 0:
                        avail_hdr[htok][dest] -= 1
                elif tok in by_id:               # a second copy of an email already matched
                    dest = first_seen.get(tok) or next(iter(by_id[tok]))
            if dest is None:
                dest = _take(avail_hdr.get(htok))
                if dest is None and htok in by_hdr:
                    dest = first_seen.get(htok) or next(iter(by_hdr[htok]))
            if dest:
                first_seen.setdefault(tok, dest)
                first_seen.setdefault(htok, dest)
                folder = original_folder_name(dest, old_names, delim)
                if folder is None:
                    unknown.append((uid, info, f"it is on the new account in '{dest}', but there is "
                                               "no matching folder on the old account any more"))
                    continue
                plan.setdefault(folder, []).append({"uid": uid, "info": info, "received": True})
            else:
                folder = None
                for name in log_folders.get(tok, []):
                    folder = resolve_folder_name(name, old_names, delim)
                    if folder:
                        break
                if folder is None:
                    unknown.append((uid, info, "it is not on the new account and there is no record "
                                               "of which folder it came from"))
                    continue
                plan.setdefault(folder, []).append({"uid": uid, "info": info, "received": False})

        known = sum(len(v) for v in plan.values())
        print()
        print(f"===== Emails in '{path}': {total:,} =====")
        print(f"Original folder known:   {known:,}")
        for folder in sorted(plan):
            missing = sum(1 for e in plan[folder] if not e["received"])
            extra = f"  ({missing} not on the new account)" if missing else ""
            print(f"    {len(plan[folder]):>7,}  ->  {folder}{extra}")
        print(f"Original folder unknown: {len(unknown):,}  (these are left in '{path}')")
        if not known and not unknown:
            return

        moved_any, results, problems, counter = False, [], {}, [0]
        if known and yes(f"Move the {known:,} email(s) with a known folder back to their "
                         "original folders?"):
            if unknown and yes(f"Also move the {len(unknown):,} email(s) with no known original "
                               "folder into the Inbox?", False):
                for uid, info, _ in unknown:
                    plan.setdefault("INBOX", []).append({"uid": uid, "info": info, "received": None})
                unknown = []
            if old.select(f'"{path}"', readonly=False)[0] != "OK":
                raise RuntimeError(f"could not open '{path}' for changes")
            if not OLD_CAPS:
                try:
                    typ, data = old.capability()
                    OLD_CAPS.update(data[0].decode().upper().split())
                except Exception:
                    pass
            print("Moving the emails ...")
            for folder in sorted(plan):
                move_chunks(old, path, folder, plan[folder], results, problems, counter)
            moved_any = bool(results)

            validity_of = {}
            for folder in {r["folder"] for r in results}:
                if old.select(f'"{folder}"', readonly=True)[0] == "OK":
                    try:
                        validity_of[folder] = old.response("UIDVALIDITY")[1][0].decode()
                    except Exception:
                        pass
            update_records_after_restore(results, validity_of)
        elif known:
            print("OK - nothing was moved.")
        else:
            print("Nothing can be moved back automatically.")

        # report
        by_folder = Counter(r["folder"] for r in results)
        missing_by = Counter(r["folder"] for r in results if r["received"] is False)
        info_of = {e["uid"]: e["info"] for v in plan.values() for e in v}
        info_of.update({u: i for u, i, _ in unknown})
        not_moved = []
        for uid, info, why in unknown:
            not_moved.append([info["from"], info["subject"], info.get("date_hdr", ""), info["to"],
                              info["mid"], uid, why])
        for uid, why in problems.items():
            info = info_of[uid]
            not_moved.append([info["from"], info["subject"], info.get("date_hdr", ""), info["to"],
                              info["mid"], uid, why])
        summary = [
            ("Moving emails back to their original folders", "", ""),
            ("Done on", time.strftime("%Y-%m-%d %H:%M:%S"), ""),
            ("Old account", OLD_USER, f"folder '{path}'"),
            ("", "", ""),
            (f"Emails in '{path}' before", total, ""),
            ("  Moved back to their original folders", len(results),
             "read/unread marks were left as they were" if results else ""),
            ("  Left in the folder (original folder unknown or a problem)", len(not_moved),
             "listed on the 'Not moved' sheet" if not_moved else ""),
        ]
        folder_rows = [(f, by_folder[f], missing_by[f]) for f in sorted(by_folder)]
        saved = write_restore_report(os.path.join(BASE_DIR, RESTORE_REPORT_NAME), summary,
                                     folder_rows, not_moved)
        print()
        print("===== Result =====")
        print(f"Moved back:        {len(results):,}")
        print(f"Left in '{path}':  {len(not_moved):,}")
        print(f"Report: {saved}")
        if moved_any:
            print("Tip: when you next run option 1 (Copy emails), answer NO to 'mark it as read and move "
                  "it into a folder called migrated' unless you want them moved again.")
    finally:
        close_sessions(old, new)


# =============================================================================
# Interactive questions
# =============================================================================
def guess_host(email):
    domain = email.split("@")[-1].lower()
    return PROVIDER_HOSTS.get(domain, "")


def ask(prompt, default=""):
    suffix = f" [{default}]" if default else ""
    while True:
        value = input(f"{prompt}{suffix}: ").strip()
        if value:
            return value
        if default:
            return default
        print("  Please enter a value.")


def ask_email(prompt, default=""):
    while True:
        value = ask(prompt, default)
        if "@" in value and "." in value.split("@")[-1]:
            return value
        print("  That doesn't look like an email address.")


def ask_password(label, host, previous=""):
    print(f"  {PASSWORD_HINTS.get(host, DEFAULT_HINT)}")
    extra = " (Enter = keep previous)" if previous else ""
    while True:
        pw = getpass.getpass(f"  {label} password (typing is hidden){extra}: ").strip()
        if not pw and previous:
            return previous
        if pw:
            if host == "imap.gmail.com":
                pw = pw.replace(" ", "")  # Google shows app passwords in groups of four
            return pw
        print("  Please enter a password.")


def collect_details(prev=None, mode="copy"):
    prev = prev or {}
    print()
    print("--- OLD account (mail is copied FROM here) ---")
    old_user = ask_email("Old email address", prev.get("old_user", ""))
    old_host = ask("Old IMAP server", prev.get("old_host") or guess_host(old_user))
    old_pw = ask_password("Old account", old_host, prev.get("old_pw", ""))

    print()
    print("--- NEW account (mail is copied TO here) ---")
    new_user = ask_email("New email address", prev.get("new_user", ""))
    new_host = ask("New IMAP server", prev.get("new_host") or guess_host(new_user))
    new_pw = ask_password("New account", new_host, prev.get("new_pw", ""))

    choice = "1"
    retry_file = ""
    if mode == "retry":
        print()
        default_file = prev.get("retry_file") or newest_failure_file()
        while True:
            retry_file = ask("Spreadsheet to retry (.xlsx or .csv; you can drag the file "
                             "into this window)", default_file).strip().strip('"').strip("'")
            if os.path.isfile(retry_file):
                break
            print("  File not found, please try again.")
    elif mode == "copy":
        print()
        print("Which old folders should be copied?")
        print("  1) Everything except Trash and Spam")
        print("  2) Inbox only")
        default_choice = "2" if prev.get("inbox_only") else "1"
        choice = ""
        while choice not in ("1", "2"):
            choice = ask("Choose 1 or 2", default_choice)

    move_old = False
    if mode in ("copy", "retry"):
        print()
        move_old = yes(
            f"After copying each email, mark it as read and move it into a folder called "
            f"'{MIGRATED_FOLDER}' on the OLD account?",
            prev.get("move_old", True),
        )

    return {
        "old_user": old_user, "old_host": old_host, "old_pw": old_pw,
        "new_user": new_user, "new_host": new_host, "new_pw": new_pw,
        "inbox_only": choice == "2", "move_old": move_old,
        "mode": mode, "retry_file": retry_file,
    }


def apply_details(d):
    global OLD_HOST, OLD_USER, NEW_HOST, NEW_USER, STATE_FILE, MOVE_OLD
    global LOG_XLSX, LOG_JSON
    MOVE_OLD = d["move_old"]
    OLD_HOST, OLD_USER = d["old_host"], d["old_user"]
    NEW_HOST, NEW_USER = d["new_host"], d["new_user"]
    tag = re.sub(r"[^A-Za-z0-9]+", "_", f"{OLD_USER}_to_{NEW_USER}")
    # "_folders" = the matching-folders layout; kept separate from older one-folder runs
    STATE_FILE = os.path.join(BASE_DIR, f"migrate_state_{tag}_folders.json")
    LOG_XLSX = os.path.join(BASE_DIR, f"migration_log_{tag}.xlsx")
    LOG_JSON = os.path.join(BASE_DIR, f"migration_log_{tag}.json")


def show_review(d):
    print()
    print("=" * 62)
    print("Please check these details:")
    print()
    print(f"  OLD account : {d['old_user']}")
    print(f"     server   : {d['old_host']}")
    print(f"     password : {'*' * 8} ({len(d['old_pw'])} characters)")
    print()
    print(f"  NEW account : {d['new_user']}")
    print(f"     server   : {d['new_host']}")
    print(f"     password : {'*' * 8} ({len(d['new_pw'])} characters)")
    print()
    if d["mode"] == "restore":
        print(f"  Task             : move every email in the '{MIGRATED_FOLDER}' folder on the old account")
        print("                     back to the folder it originally came from")
        print(f"  Result           : {RESTORE_REPORT_NAME}")
        print("  You will be shown what will be moved, and asked before anything is.")
        print("=" * 62)
        return
    if d["mode"] == "audit":
        print(f"  New folders      : those starting '{DEST_PREFIX}' are checked first")
        print(f"  Check            : every email in the '{MIGRATED_FOLDER}' folder on the old account,")
        print("                     against everything on the new account")
        print(f"  Result           : {AUDIT_FILE_NAME}")
        print("  The check only reads. At the end you will be asked whether to move any emails")
        print("  that did NOT arrive back to the old Inbox, marked as unread.")
        print("=" * 62)
        return
    print(f"  New folders      : {DEST_PREFIX}<old folder name>  "
          f"(e.g. {DEST_PREFIX}inbox, {DEST_PREFIX}Sent)")
    if d["mode"] == "retry":
        print(f"  Retry emails from: {d['retry_file']}")
    else:
        print(f"  Copy from        : "
              f"{'Inbox only' if d['inbox_only'] else 'all folders except Trash and Spam'}")
    print("  Copies on the new account are marked as read.")
    print(f"  Excel log        : {os.path.basename(LOG_XLSX)}")
    print(f"                     (updated every {BATCH} emails; red = financial, yellow = school/work,")
    print("                      blue = clubs, orange = other important)")
    if d["move_old"]:
        print(f"  Old account: each copied email is marked as read and moved to '{MIGRATED_FOLDER}'")
    else:
        print("  Old account: left untouched")
    print("=" * 62)


def test_logins(d):
    ok = True
    for label, host, user, pw in (
        ("OLD", d["old_host"], d["old_user"], d["old_pw"]),
        ("NEW", d["new_host"], d["new_user"], d["new_pw"]),
    ):
        try:
            connect(host, user, pw, label).logout()
            print(f"  OK      {label} account login works ({user})")
        except Exception as e:
            ok = False
            print(f"  FAILED  {e}")
    return ok


def yes(prompt, default_yes=True):
    hint = "[Y/n]" if default_yes else "[y/N]"
    answer = input(f"{prompt} {hint}: ").strip().lower()
    if not answer:
        return default_yes
    return answer in ("y", "yes")


def print_power_warning():
    lines = [
        "IMPORTANT - PLEASE READ",
        "",
        "Keep this computer PLUGGED IN, SWITCHED ON and CONNECTED to the",
        "internet until the program says it has finished. A large mailbox",
        "can take several hours. Don't close the laptop lid or this window.",
        "",
        "If you DO need to turn the computer off part-way through:",
        "  1. Press Ctrl+C in this window and wait for it to say 'Stopped'.",
        "     (Closing the window also works, but Ctrl+C is the safest.)",
        "  2. Then shut down or sleep the computer as normal.",
        "  3. Later, run this program again and enter the SAME details.",
        "     It carries on where it stopped, skips emails already copied,",
        "     avoids duplicates, and finishes confirming that every email",
        "     arrived.",
        "",
    ]
    if MOVE_OLD:
        lines += [
            "Nothing is ever permanently deleted. Emails on the old account",
            "are only moved to the 'migrated' folder after they have been",
            "confirmed on the new account.",
        ]
    else:
        lines += ["Nothing is ever permanently deleted. Your old account is",
                  "left untouched."]
    width = max(len(line) for line in lines) + 4
    print()
    print("*" * width)
    for line in lines:
        print("* " + line.ljust(width - 4) + " *")
    print("*" * width)
    print()


def keep_awake():
    """Stop the computer going to sleep while the program runs.

    Returns (release_function, message). Closing a laptop lid can still put it to sleep.
    """
    try:
        if sys.platform.startswith("win"):
            import ctypes
            ES_CONTINUOUS, ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001
            fn = ctypes.windll.kernel32.SetThreadExecutionState
            fn.argtypes = [ctypes.c_uint]
            fn.restype = ctypes.c_uint
            fn(ES_CONTINUOUS | ES_SYSTEM_REQUIRED)
            return (lambda: fn(ES_CONTINUOUS)), "Keeping this computer awake while the program runs."
        if sys.platform == "darwin" and shutil.which("caffeinate"):
            proc = subprocess.Popen(["caffeinate", "-i", "-w", str(os.getpid())])
            time.sleep(0.3)
            if proc.poll() is None:  # still running = the block is in place
                return proc.terminate, "Keeping this computer awake while the program runs."
        if shutil.which("systemd-inhibit") and shutil.which("tail"):
            proc = subprocess.Popen(
                ["systemd-inhibit", "--what=idle:sleep", "--who=MailMigrator",
                 "--why=Copying email", "--mode=block",
                 "tail", f"--pid={os.getpid()}", "-f", "/dev/null"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(0.3)
            if proc.poll() is None:  # still running = the block is in place
                return proc.terminate, "Keeping this computer awake while the program runs."
    except Exception:
        pass
    return (lambda: None), ("Note: could not stop this computer from sleeping automatically. "
                            "Please change your power settings so it doesn't sleep while this runs.")


def main():
    print("=" * 62)
    print(" Mail Migrator - copy all mail from an old account to a new one")
    print()
    print(f" Copyright (c) {COPYRIGHT_YEAR} {COPYRIGHT_HOLDER} ({COPYRIGHT_URL})")
    print(" All rights reserved.")
    print("=" * 62)

    print()
    print("What would you like to do?")
    print("  1) Copy emails (everything, or just the new ones since last time)")
    print("  2) Retry the emails listed in a failed-emails spreadsheet (.xlsx or .csv)")
    print("  3) Check the 'migrated' folder on the old account against the new account, list")
    print("     any emails that did NOT arrive, and (if you agree) move them back to the old")
    print("     Inbox as unread")
    print("  4) Move emails from the 'migrated' folder on the old account back to the")
    print("     folders they originally came from")
    choice = ""
    while choice not in ("1", "2", "3", "4"):
        choice = ask("Choose 1, 2, 3 or 4", "1")
    mode = {"1": "copy", "2": "retry", "3": "audit", "4": "restore"}[choice]

    details = None
    while True:
        details = collect_details(details, mode)
        apply_details(details)
        show_review(details)
        if not yes("Are these details correct?"):
            print("OK, let's enter them again (Enter keeps what you typed before).")
            continue

        print()
        print("Checking both logins...")
        if test_logins(details):
            break
        print()
        if not yes("Re-enter your details and try again?"):
            return

    print()
    if details["mode"] == "audit":
        print("Both logins work. The check itself only READS from your accounts, so it is safe to")
        print("stop with Ctrl+C until the end, where you will be asked before anything is moved.")
        print("It can take several minutes.")
        input("Press Enter to start the check...")
    elif details["mode"] == "restore":
        print("Both logins work. The program will now work out which folder each email in")
        print(f"'{MIGRATED_FOLDER}' came from and show you the plan. Nothing is moved until you say so.")
        print("It can take several minutes.")
        input("Press Enter to start...")
    else:
        print("Both logins work. Nothing has been copied yet.")
        print_power_warning()
        input("Press Enter to count the emails to be copied...")
    print()
    release_awake, awake_note = keep_awake()
    print(awake_note)
    try:
        if details["mode"] == "retry":
            retry_from_file(details["old_pw"], details["new_pw"], details["retry_file"])
        elif details["mode"] == "audit":
            audit_migrated(details["old_pw"], details["new_pw"])
        elif details["mode"] == "restore":
            restore_from_migrated(details["old_pw"], details["new_pw"])
        else:
            run_migration(details["old_pw"], details["new_pw"], details["inbox_only"])
    finally:
        try:
            release_awake()
        except Exception:
            pass


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nStopped. Your progress is saved - run the program again later with the same "
              "details to carry on where it left off.")
    except Exception as e:
        print(f"\nError: {e}")
        if os.environ.get("MAIL_MIGRATOR_DEBUG"):
            traceback.print_exc()
    input("\nPress Enter to close...")
