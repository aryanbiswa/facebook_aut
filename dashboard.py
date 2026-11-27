"""
Local control dashboard for instagram_login.py, organised in campaigns.

    python dashboard.py        (or double-click start_dashboard.bat)

opens http://127.0.0.1:8765 in your browser.

CAMPAIGNS
  The home page lists every campaign (e.g. FoodEscape, Myrtos, STAKD). Add
  or delete campaigns there. Click one to open its page, where you:
    - write / switch on/off its DM message variants (message 1, 2, 3, ...)
      and set how many people get each one before it rotates to the next
    - upload any number of username sheets (.xlsx / .csv). They all add up
      into the campaign's one list -- no merging needed. A username that's
      in several files (or twice in one) is still messaged only once.
    - see its queue (who's next, who's already messaged) and its DM log

SENDING
  On the home page, give each account a DM count per campaign -- e.g.
  joinbulba: 10 for FoodEscape, 20 for STAKD -- and Start. Each account
  works through its campaigns together, interleaved (with 10 / 20 it sends
  about one FoodEscape DM for every two STAKD ones), using the right
  campaign's messages for each person. Several accounts can run at once:
  in a campaign they share one queue, so no username goes to two accounts.

  A username counts as done for a campaign once it's marked sent in one of
  that campaign's sheets or logged as sent here, so later runs never message
  it again for that campaign. (Different campaigns don't block each other.)
  Message rotation is per account per campaign. Saved message changes
  reach running accounts from their next DM.

FOLLOW-UPS
  On a campaign's page, switch follow-ups on, write the follow-up
  message(s) and choose after how many days without a reply it goes out.
  On the home page, the Follow-ups column says how many are due per account;
  give it a number and Start (alone or alongside new DMs). A follow-up goes
  from the account that sent the first DM. Right before sending it, that
  account opens the chat: if the person has answered, the reply is recorded
  and no follow-up is sent. Each person gets at most one follow-up per campaign.

REPLIES
  "Check replies" (per account, home page) goes through that account's
  inbox and records everyone who answered a DM -- shown on each campaign's
  page. Replies found while following up are recorded too. A DM Instagram
  refuses ("This account can't receive your message") is logged as
  "not delivered", never as sent, and never followed up.

Everything is kept on this machine:
  dashboard_settings.json  -- campaigns (messages, which files), delay, headless
  dashboard.db             -- run history and the per-DM log (SQLite)
  target_lists/<campaign>/ -- the username sheets uploaded to each campaign
  target_lists/_removed/   -- files / campaigns you removed (kept, just in case)
"""

import csv
import io
import json
import os
import re
import shutil
import sqlite3
import threading
import time
import traceback
import webbrowser
from collections import deque
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from openpyxl import Workbook, load_workbook
from selenium.common.exceptions import WebDriverException

import instagram_login as ig

HOST, PORT = "127.0.0.1", int(os.environ.get("DM_DASHBOARD_PORT", 8765))
SCRIPT_DIR = Path(__file__).resolve().parent
SETTINGS_PATH = SCRIPT_DIR / "dashboard_settings.json"
DB_PATH = SCRIPT_DIR / "dashboard.db"
HTML_PATH = SCRIPT_DIR / "dashboard.html"
LISTS_DIR = SCRIPT_DIR / "target_lists"
REMOVED_DIR = LISTS_DIR / "_removed"
QUEUE_LIMIT = 500  # rows sent to the page per status, to keep polling light on big lists
# Run "lanes" that aren't campaigns (campaign ids never start with "_").
FOLLOWUPS = "_followups"  # plan key: how many follow-ups an account sends
CHECK = "_check"          # runs.campaign of a reply-check run
LANE_NAMES = {FOLLOWUPS: "Follow-ups", CHECK: "Reply check"}


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ---------- settings (campaigns etc.) ----------

settings_lock = threading.RLock()  # re-entrant, so a read-modify-write can hold it throughout


def normalise_campaign(c):
    c.setdefault("messages", [])
    c.setdefault("per_variant", ig.MESSAGES_PER_VARIANT)
    c.setdefault("lists", [])
    n = len(c["messages"])
    via, on = c.get("message_accounts", []), c.get("message_enabled", [])
    c["message_accounts"] = (via + [[]] * n)[:n]
    c["message_enabled"] = (on + [True] * n)[:n]  # a missing switch means on
    fu = c.setdefault("followup", {})
    fu.setdefault("enabled", False)
    fu.setdefault("days", 3)
    fu.setdefault("messages", [])
    return c


def load_settings():
    with settings_lock:
        settings = json.loads(SETTINGS_PATH.read_text(encoding="utf-8")) if SETTINGS_PATH.exists() else {}
    if "campaigns" not in settings:
        settings = upgrade_old_settings(settings)
    settings.setdefault("delay", 10)
    settings.setdefault("headless", False)
    for c in settings["campaigns"]:
        normalise_campaign(c)
    return settings


def upgrade_old_settings(old):
    """Settings from before campaigns existed: their messages and lists
    become one campaign."""
    lists = [f"{LISTS_DIR.name}/{p.name}" for p in sorted(LISTS_DIR.glob("*.xlsx"))
             if not p.name.startswith("~$")] if LISTS_DIR.exists() else []
    campaign = {"id": "campaign-1", "name": "Campaign 1", "messages": old.get("messages", []),
                "message_accounts": old.get("message_accounts", []),
                "message_enabled": old.get("message_enabled", []),
                "per_variant": old.get("per_variant", ig.MESSAGES_PER_VARIANT), "lists": lists}
    return {"delay": old.get("delay", 10), "headless": old.get("headless", False),
            "campaigns": [campaign] if campaign["messages"] or lists else []}


def save_settings(settings):
    with settings_lock:
        SETTINGS_PATH.write_text(json.dumps(settings, indent=2, ensure_ascii=False), encoding="utf-8")


def mutate_settings(fn):
    """Load, let fn change the settings in place, save -- all under the lock."""
    with settings_lock:
        settings = load_settings()
        result = fn(settings)
        save_settings(settings)
        return result


def get_campaign(settings, cid):
    return next((c for c in settings["campaigns"] if c["id"] == cid), None)


def find_campaign(settings, cid):
    c = get_campaign(settings, cid)
    if c is None:
        raise ValueError("That campaign doesn't exist any more.")
    return c


def clean_messages(campaign):
    """A copy with blank messages dropped, keeping each one's account list and
    on/off switch lined up with it (message_accounts[i] / message_enabled[i]
    belong to messages[i]; [] means every account)."""
    rows = [(m, campaign["message_accounts"][i], campaign["message_enabled"][i])
            for i, m in enumerate(campaign["messages"]) if m.strip()]
    return {**campaign, "messages": [m for m, _, _ in rows],
            "message_accounts": [list(v) for _, v, _ in rows],
            "message_enabled": [bool(e) for _, _, e in rows]}


def message_pool(campaign, account):
    """Indexes of the messages this account sends in a campaign: the
    switched-on ones set to go via it, plus the switched-on ones left on all
    accounts. Call on clean_messages() output."""
    return [i for i, via in enumerate(campaign["message_accounts"])
            if campaign["message_enabled"][i] and (not via or account in via)]


def slugify(name):
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "campaign"


def create_campaign(name):
    name = " ".join(str(name).split())
    if not name:
        raise ValueError("Give the campaign a name.")

    def add(settings):
        if any(c["name"].lower() == name.lower() for c in settings["campaigns"]):
            raise ValueError(f"There's already a campaign called '{name}'.")
        taken = {c["id"] for c in settings["campaigns"]} | {p.name for p in LISTS_DIR.glob("*")}
        cid, n = slugify(name), 2
        while cid in taken or cid.startswith("_"):
            cid, n = f"{slugify(name)}-{n}", n + 1
        settings["campaigns"].append(normalise_campaign({"id": cid, "name": name, "created_at": now()}))
        return cid
    return mutate_settings(add)


def rename_campaign(cid, name):
    name = " ".join(str(name).split())
    if not name:
        raise ValueError("Give the campaign a name.")

    def rename(settings):
        if any(c["name"].lower() == name.lower() and c["id"] != cid for c in settings["campaigns"]):
            raise ValueError(f"There's already a campaign called '{name}'.")
        find_campaign(settings, cid)["name"] = name
    mutate_settings(rename)


def delete_campaign(cid):
    with runs_lock:
        busy = [r.account for r in active_runs.values() if cid in r.plan]
    if busy:
        raise ValueError(f"{', '.join(busy)} is running this campaign -- stop it first.")

    def remove(settings):
        c = find_campaign(settings, cid)
        settings["campaigns"].remove(c)
        return c
    removed = mutate_settings(remove)
    queues.pop(cid, None)
    folder = LISTS_DIR / cid
    if folder.exists():
        REMOVED_DIR.mkdir(parents=True, exist_ok=True)
        shutil.move(str(folder), str(REMOVED_DIR / f"{cid}_{datetime.now():%Y%m%d_%H%M%S}"))
    log(f"Deleted campaign '{removed['name']}' (its files went to target_lists/_removed; DM history is kept).")


# ---------- username lists ----------

def list_path(name):
    """Settings store a list by its path relative to this folder, e.g.
    'target_lists/stakd/creators.xlsx'."""
    path = (SCRIPT_DIR / name).resolve()
    if LISTS_DIR not in path.parents or path.suffix.lower() != ".xlsx":
        raise ValueError(f"Not a username list: {name}")
    return path


def save_uploaded_list(cid, filename, content):
    """Store an uploaded .xlsx / .csv in the campaign's folder (CSV is
    converted to .xlsx), check it has Instagram usernames, and add it to the
    campaign's lists."""
    find_campaign(load_settings(), cid)
    stem, ext = Path(filename).stem, Path(filename).suffix.lower()
    if ext not in (".xlsx", ".csv"):
        raise ValueError("Upload an .xlsx or .csv file (old .xls files: open in Excel and Save As .xlsx).")
    if ext == ".csv":
        text = content.decode("utf-8-sig", errors="replace")
        wb = Workbook()
        for row in csv.reader(io.StringIO(text)):
            wb.active.append(row)
    else:
        try:
            wb = load_workbook(io.BytesIO(content))
        except Exception:
            raise ValueError("That file couldn't be opened as an Excel sheet.")

    headers = [c.value for c in wb.active[1]]
    if not ig.username_sources(wb.active, headers):
        raise ValueError(
            "Couldn't find Instagram usernames. Put a header like 'username' in the first row, "
            "or include a column of instagram.com profile links "
            f"(found: {', '.join(str(h) for h in headers if h) or 'nothing'})."
        )
    folder = LISTS_DIR / cid
    folder.mkdir(parents=True, exist_ok=True)
    safe = ig.safe_folder_name(stem) or "usernames"
    dest = folder / f"{safe}.xlsx"
    if dest.exists():
        dest = folder / f"{safe}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(dest)
    _, ws, headers = ig.open_targets_workbook(dest)
    rows, _, no_handle = ig.target_rows(ws, headers)
    if not rows:
        dest.unlink()
        raise ValueError(
            "No Instagram usernames found in that sheet -- the username column seems to hold "
            "something else (e.g. emails) and there are no instagram.com links."
        )
    name = f"{LISTS_DIR.name}/{cid}/{dest.name}"
    queue = queue_for(cid)
    with queue.lock:
        mutate_settings(lambda s: find_campaign(s, cid)["lists"].append(name))
        queue._load()
    return name, queue.file_stats().get(name, {}), no_handle


def remove_list(cid, name):
    """Takes a file out of the campaign (moved to target_lists/_removed, not
    deleted). Its DM history stays, so nobody in it is messaged again here."""
    queue = queue_for(cid)
    with queue.lock:
        def drop(settings):
            c = find_campaign(settings, cid)
            if name not in c["lists"]:
                raise ValueError("That file isn't in this campaign.")
            c["lists"].remove(name)
        mutate_settings(drop)
        try:
            path = list_path(name)
            if path.exists():
                dest = REMOVED_DIR / cid
                dest.mkdir(parents=True, exist_ok=True)
                target = dest / path.name
                if target.exists():
                    target = dest / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}"
                shutil.move(str(path), str(target))
        except (OSError, ValueError) as e:
            log(f"Removed {name} from the campaign, but couldn't move the file: {e}")
        queue._load()


# ---------- database ----------

def db():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with db() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS runs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                account TEXT NOT NULL,
                started_at TEXT NOT NULL,
                ended_at TEXT,
                requested INTEGER NOT NULL,
                sent INTEGER NOT NULL DEFAULT 0,
                skipped INTEGER NOT NULL DEFAULT 0,
                status TEXT NOT NULL,
                note TEXT
            );
            CREATE TABLE IF NOT EXISTS dms (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                run_id INTEGER NOT NULL,
                account TEXT NOT NULL,
                target TEXT NOT NULL,
                variant INTEGER,
                message TEXT,
                status TEXT NOT NULL,
                reason TEXT,
                at TEXT NOT NULL
            );
            -- What we know of each conversation: they answered ("replied", with
            -- their latest message) or Instagram didn't deliver ("undelivered").
            CREATE TABLE IF NOT EXISTS replies (
                account TEXT NOT NULL,
                target TEXT NOT NULL,
                state TEXT NOT NULL,
                text TEXT,
                at TEXT NOT NULL,
                source TEXT,
                PRIMARY KEY (account, target)
            );
            CREATE TABLE IF NOT EXISTS reply_scans (account TEXT PRIMARY KEY, scanned_at TEXT NOT NULL);
        """)
        # dms.kind: NULL = a campaign's first DM, 'followup' = a follow-up.
        for table, column in (("runs", "list_file"), ("dms", "list_file"), ("runs", "campaign"),
                              ("dms", "campaign"), ("runs", "plan"), ("dms", "kind")):
            if column not in [r["name"] for r in conn.execute(f"PRAGMA table_info({table})")]:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} TEXT")
        conn.execute("CREATE INDEX IF NOT EXISTS dms_campaign ON dms (campaign, status)")
        conn.execute("CREATE INDEX IF NOT EXISTS dms_person ON dms (account, target)")
        # A run still marked active means the dashboard was closed mid-run.
        conn.execute(
            "UPDATE runs SET status='interrupted', ended_at=COALESCE(ended_at, started_at) "
            "WHERE status IN ('running', 'logging in', 'waiting for login', 'stopping', 'waiting', 'checking replies')"
        )


def sent_count_for(account, cid):
    """How many people this account has DM'd in this campaign -- drives its
    own message rotation there."""
    with db() as conn:
        return conn.execute("SELECT COUNT(*) FROM dms WHERE account=? AND campaign=? AND status='sent' "
                            "AND kind IS NULL", (account, cid)).fetchone()[0]


def logged_sent(cid):
    """Everyone this campaign is done with -- including DMs Instagram didn't
    deliver (trying them again would only fail again)."""
    with db() as conn:
        return {r[0] for r in conn.execute(
            "SELECT DISTINCT target FROM dms WHERE campaign=? AND status IN ('sent', 'undelivered')", (cid,))}


def save_reply(account, target, state, text, source):
    """Records what a conversation showed. Keeps the first time a state was
    seen (so 'replied after the follow-up' stays right on later checks)."""
    with db() as conn:
        conn.execute("""
            INSERT INTO replies (account, target, state, text, at, source) VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT (account, target) DO UPDATE SET
                at = CASE WHEN replies.state = excluded.state THEN replies.at ELSE excluded.at END,
                state = excluded.state, text = COALESCE(excluded.text, replies.text), source = excluded.source
        """, (account, target, state, text, now(), source))


# ---------- follow-ups ----------

def followup_messages(campaign):
    return [m.strip() for m in campaign["followup"]["messages"] if m.strip()]


def followups_on(campaign):
    return campaign["followup"]["enabled"] and bool(followup_messages(campaign))


def days_ago(days):
    return (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")


# One row per person an account DM'd in a campaign who hasn't answered,
# wasn't refused by Instagram, and hasn't had a follow-up here yet (a
# browser hiccup doesn't count -- that one's retried).
_AWAITING = """
    SELECT d.account, d.target, MAX(d.at) AS at, d.message FROM dms d
    WHERE d.campaign = ? AND d.kind IS NULL AND d.status = 'sent' {extra}
      AND NOT EXISTS (SELECT 1 FROM replies r WHERE r.account = d.account AND r.target = d.target)
      AND NOT EXISTS (SELECT 1 FROM dms f WHERE f.kind = 'followup' AND f.campaign = d.campaign
                      AND f.account = d.account AND f.target = d.target
                      AND COALESCE(f.reason, '') NOT LIKE 'Browser error%')
    GROUP BY d.account, d.target
"""


def followup_counts(settings):
    """{campaign id: {"due": {account: n}, "waiting": {account: n}}} for
    campaigns with follow-ups on. "waiting" = not answered yet, but the
    first DM is more recent than the campaign's follow-up delay."""
    out = {}
    with db() as conn:
        for c in settings["campaigns"]:
            if not followups_on(c):
                continue
            cut = days_ago(c["followup"]["days"])
            due, waiting = {}, {}
            for r in conn.execute(f"SELECT account, SUM(at <= ?) AS due, SUM(at > ?) AS waiting "
                                  f"FROM ({_AWAITING.format(extra='')}) GROUP BY account", (cut, cut, c["id"])):
                if r["due"]:
                    due[r["account"]] = r["due"]
                if r["waiting"]:
                    waiting[r["account"]] = r["waiting"]
            out[c["id"]] = {"due": due, "waiting": waiting}
    return out


def followups_due(settings, account):
    return sum(v["due"].get(account, 0) for v in followup_counts(settings).values())


def next_followup(account, settings, skip):
    """The follow-up this account should send next: the most recently due
    one across its campaigns (fresher conversations first), skipping the
    (campaign, username) pairs in `skip`."""
    best = None
    with db() as conn:
        for c in settings["campaigns"]:
            if not followups_on(c):
                continue
            rows = conn.execute(_AWAITING.format(extra="AND d.account = ?") + " HAVING MAX(d.at) <= ? ORDER BY at DESC",
                                (c["id"], account, days_ago(c["followup"]["days"])))
            row = next((r for r in rows if (c["id"], r["target"]) not in skip), None)
            if row and (best is None or row["at"] > best["at"]):
                best = {"campaign": c, "target": row["target"], "at": row["at"], "first_text": row["message"]}
    return best


def followups_sent(account, cid):
    with db() as conn:
        return conn.execute("SELECT COUNT(*) FROM dms WHERE account=? AND campaign=? AND kind='followup' "
                            "AND status='sent'", (account, cid)).fetchone()[0]


# ---------- one combined username queue per campaign ----------

class CampaignQueue:
    """All of a campaign's sheets as one list, in upload order, each username
    once. Hands usernames to several accounts at once (each to exactly one)
    and skips anyone already marked sent in any of the sheets or logged as
    sent for this campaign. Picks up files added mid-run."""

    def __init__(self, cid):
        self.cid = cid
        self.lock = threading.RLock()  # file reads / saves (a big sheet takes seconds to save)
        self.mem = threading.Lock()    # the in-memory state below -- never held during file I/O,
                                       # so the dashboard never waits on a save to refresh
        self.claimed = {}  # username -> account, for everything handed out this session
        self.loaded = False
        self.books = {}    # list file -> {"path", "mtime", "wb", "ws", "sent_col", "rows", "no_handle", "error"}
        self.files, self.order, self.rows_for, self.sent = [], [], {}, set()
        self.stats = {}    # list file -> {"users", "new", "no_handle", "error"}

    def _load(self):
        """Call with self.lock held. Re-reads only files that changed on disk
        (e.g. edited in Excel mid-run) or were added / removed."""
        campaign = get_campaign(load_settings(), self.cid)
        files = list(campaign["lists"]) if campaign else []
        changed = not self.loaded or files != self.files
        for f in files:
            book = self.books.get(f)
            try:
                path = list_path(f)
                mtime = path.stat().st_mtime
            except (OSError, ValueError):
                if not book or book.get("error") != "File is missing":
                    self.books[f] = {"rows": [], "no_handle": 0, "mtime": None, "error": "File is missing"}
                    changed = True
                continue
            if book and book.get("mtime") == mtime:
                continue
            try:
                wb, ws, headers = ig.open_targets_workbook(path)
                rows, sent_col, no_handle = ig.target_rows(ws, headers)
                self.books[f] = {"path": path, "mtime": path.stat().st_mtime, "wb": wb, "ws": ws,
                                 "sent_col": sent_col, "rows": rows, "no_handle": no_handle, "error": None}
            except (Exception, SystemExit) as e:
                # Open/locked in Excel, or similar -- keep the last good copy if there is one.
                if book and book.get("wb"):
                    book["error"] = str(e)
                else:
                    self.books[f] = {"rows": [], "no_handle": 0, "mtime": None, "error": str(e)}
            changed = True
        for f in [f for f in self.books if f not in files]:
            del self.books[f]
        if not changed:
            return

        order, rows_for, sheet_sent, stats = [], {}, set(), {}
        for f in files:
            book = self.books[f]
            users, new = [], 0
            for rownums, username, is_sent in book["rows"]:
                users.append(username)
                if username not in rows_for:
                    rows_for[username] = []
                    order.append(username)
                    new += 1
                rows_for[username].append((f, rownums))
                if is_sent:
                    sheet_sent.add(username)
            stats[f] = {"users": users, "new": new, "no_handle": book["no_handle"], "error": book["error"]}
        with self.mem:
            keep = {u for u in self.sent if u in rows_for}  # marks we made that a reload mustn't forget
            self.files, self.order, self.rows_for, self.stats = files, order, rows_for, stats
            self.sent = sheet_sent | keep
            self.loaded = True

    def refresh(self):
        """Pick up file changes for the dashboard -- waits only for the very
        first read; afterwards skips if a save is in progress."""
        if self.lock.acquire(blocking=not self.loaded):
            try:
                self._load()
            finally:
                self.lock.release()

    def claim(self, account):
        with self.lock:
            self._load()
        logged = logged_sent(self.cid)
        with self.mem:
            for username in self.order:
                if username not in self.sent and username not in logged and username not in self.claimed:
                    self.claimed[username] = account
                    return username
        return None

    def mark_sent(self, username, account, note=""):
        """Writes "sent (<account>)" (+ note) into the DM Sent column of every
        sheet in the campaign holding this username. Retries a bit if one's
        open in Excel."""
        with self.mem:
            self.sent.add(username)
        for attempt in range(6):
            try:
                with self.lock:
                    self._load()
                    for f, rownums in self.rows_for.get(username, []):
                        book = self.books.get(f)
                        if not book or not book.get("wb"):
                            continue
                        for r in rownums:
                            book["ws"].cell(row=r, column=book["sent_col"], value=f"sent ({account}){note}")
                        book["wb"].save(book["path"])
                        book["mtime"] = book["path"].stat().st_mtime
                return True
            except PermissionError:
                if attempt == 5:
                    return False
                time.sleep(5)

    def done_set(self):
        logged = logged_sent(self.cid)
        with self.mem:
            return self.sent | logged

    def counts(self):
        self.refresh()
        done = self.done_set()
        with self.mem:
            total = len(self.order)
            sent = sum(1 for u in self.order if u in done)
            no_handle = sum(s["no_handle"] for s in self.stats.values())
            errors = [f"{Path(f).name}: {s['error']}" for f, s in self.stats.items() if s["error"]]
        return {"total": total, "sent": sent, "pending": total - sent, "no_handle": no_handle, "errors": errors}

    def rows(self):
        """[(username, is_done), ...] in queue order."""
        self.refresh()
        done = self.done_set()
        with self.mem:
            return [(u, u in done) for u in self.order]

    def file_stats(self):
        self.refresh()
        done = self.done_set()
        with self.mem:
            return {f: {"usernames": len(s["users"]), "new": s["new"], "dupes": len(s["users"]) - s["new"],
                        "sent": sum(1 for u in s["users"] if u in done), "no_handle": s["no_handle"],
                        "error": s["error"]}
                    for f, s in self.stats.items()}

    def in_flight(self):
        with self.mem:
            return dict(self.claimed)

    def release_claims(self):
        """Run over: usernames skipped this session become claimable again next time."""
        with self.mem:
            self.claimed.clear()


queues = {}  # campaign id -> CampaignQueue
_queues_guard = threading.Lock()


def queue_for(cid):
    with _queues_guard:
        if cid not in queues:
            queues[cid] = CampaignQueue(cid)
        return queues[cid]


# ---------- live runs (one per account) ----------

console = deque(maxlen=1000)
runs_lock = threading.Lock()
active_runs = {}  # account -> Run
drivers = {}      # account -> live webdriver, reused across runs


def log(msg, account=None):
    line = {"t": datetime.now().strftime("%H:%M:%S"), "account": account, "msg": str(msg)}
    console.append(line)
    print(f"[{line['t']}]{f' [{account}]' if account else ''} {line['msg']}")


class Run:
    """One account working through one or more campaigns (and/or follow-ups),
    interleaved -- or, with check=True, going through its inbox for replies."""

    def __init__(self, run_id, account, plan, names, headless, check=False):
        self.id, self.account, self.headless, self.check = run_id, account, headless, check
        self.plan = dict(plan)    # campaign id (or FOLLOWUPS) -> how many asked for, in the order given
        self.names = dict(names)  # campaign id -> name (as it was when the run started)
        self.sent_by = {c: 0 for c in plan}
        self.skipped_by = {c: 0 for c in plan}
        self.ended = {}           # campaign id -> why it stopped before reaching its count
        self.requested = sum(plan.values())
        self.status = "logging in"
        self.started_at = now()
        self.current = self.current_variant = self.current_campaign = None
        self.stop = threading.Event()

    @property
    def sent(self):
        return sum(self.sent_by.values())

    @property
    def skipped(self):
        return sum(self.skipped_by.values())

    def plan_rows(self):
        return [{"id": c, "name": self.names[c], "requested": n, "sent": self.sent_by[c],
                 "skipped": self.skipped_by[c], "ended": self.ended.get(c)} for c, n in self.plan.items()]

    def active_campaigns(self):
        return [c for c in self.plan if c not in self.ended and self.sent_by[c] < self.plan[c]]

    def next_campaign(self):
        """The campaign furthest behind its count, so they roll out together
        (10 + 20 -> roughly one of the first for every two of the second)."""
        active = self.active_campaigns()
        order = list(self.plan)
        return min(active, key=lambda c: (self.sent_by[c] / self.plan[c], order.index(c))) if active else None

    def end_campaign(self, cid, reason):
        self.ended[cid] = reason
        log(f"{self.names[cid]}: {reason}", self.account)
        self.save()

    def set_status(self, status):
        if self.stop.is_set() and status not in ("stopped", "completed", "error"):
            status = "stopping"  # don't let a later step flip a pending stop back to "running"
        self.status = status
        with db() as conn:
            conn.execute("UPDATE runs SET status=? WHERE id=?", (status, self.id))

    def save(self):
        with db() as conn:
            conn.execute("UPDATE runs SET sent=?, skipped=?, plan=? WHERE id=?",
                         (self.sent, self.skipped, json.dumps(self.plan_rows()), self.id))

    def public(self):
        return {"run_id": self.id, "account": self.account, "status": self.status,
                "requested": self.requested, "sent": self.sent, "skipped": self.skipped,
                "started_at": self.started_at, "plan": self.plan_rows(), "check": self.check,
                "current": self.current, "current_variant": self.current_variant,
                "current_campaign": self.current_campaign,
                "current_campaign_name": self.names.get(self.current_campaign),
                "headless": self.headless}

    def record(self, lane, cid, username, status, variant, text, reason, kind=None):
        """Logs one attempt. `lane` is what it counts towards in this run (the
        campaign, or FOLLOWUPS); only "sent" counts towards the number asked for."""
        if status == "sent":
            self.sent_by[lane] += 1
        else:
            self.skipped_by[lane] += 1
        with db() as conn:
            conn.execute(
                "INSERT INTO dms (run_id, account, target, variant, message, status, reason, at, campaign, kind) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (self.id, self.account, username, variant, text, status, reason, now(), cid, kind),
            )
        self.save()


def launch_browser(account, headless=False):
    """Start this account's Chrome and remember it straight away, so a
    failure later in the login step never leaves an orphaned window that
    blocks the next Open / Start."""
    # Frees a profile left locked by an orphaned Chrome and retries by itself.
    driver = ig.build_driver(ig.profile_dir_for(account), headless=headless, log=lambda m: log(m, account))
    driver.dash_headless = headless
    drivers[account] = driver
    return driver


def browser_for(account, headless):
    """This account's live Chrome in the wanted mode -- reuses the open one,
    or closes it and relaunches if it's the other mode (the profile can only
    be used by one Chrome at a time)."""
    driver = drivers.get(account)
    if driver is not None and driver_alive(driver):
        if getattr(driver, "dash_headless", False) == headless:
            return driver
        log(f"Restarting Chrome {'headless' if headless else 'with the window showing'}...", account)
        close_browser(account)
    return launch_browser(account, headless)


def close_browser(account):
    driver = drivers.pop(account, None)
    if driver is not None:
        try:
            driver.quit()
        except Exception:
            pass


def driver_alive(driver):
    try:
        driver.current_window_handle
        return True
    except Exception:
        return False


def browser_error(e, driver):
    """A WebDriverException as a skip reason -- or re-raised if the browser's
    gone / offline, since every next username would fail too."""
    reason = f"Browser error: {(e.msg or str(e)).splitlines()[0]}"
    if "net::err" in reason.lower() or not driver_alive(driver):
        raise e
    return reason


def dm_step(run, driver, cid, settings, rotation):
    """Sends one first DM for campaign `cid`. Returns False (sending nothing)
    if the campaign can't go on in this run."""
    account = run.account
    campaign = get_campaign(settings, cid)
    if campaign is None:
        run.end_campaign(cid, "campaign was deleted -- skipping the rest of it.")
        return False
    campaign = clean_messages(campaign)
    msgs, per = campaign["messages"], campaign["per_variant"]
    pool = message_pool(campaign, account)
    if not pool:
        run.end_campaign(cid, "no switched-on message goes via this account any more -- skipping the rest of it.")
        return False
    username = queue_for(cid).claim(account)
    if username is None:
        run.end_campaign(cid, "no usernames left to message -- upload more to keep going.")
        return False
    idx = pool[ig.variant_index(len(pool), rotation[cid], per)]
    run.current, run.current_variant, run.current_campaign = username, idx + 1, cid
    log(f"-> @{username} ({campaign['name']}, message {idx + 1})", account)

    try:
        reason = ig.send_one(driver, username, msgs[idx], log=lambda m: log(m, account))
    except WebDriverException as e:
        # One flaky page (stale element, slow load...) shouldn't end the whole run.
        reason = browser_error(e, driver)
    if reason and reason.startswith(ig.NOT_DELIVERED):
        # Typed and sent, but Instagram won't deliver it: done with them here
        # (retrying would fail the same way), but it doesn't count as sent.
        log(f"   {reason} -- @{username} never gets it.", account)
        run.record(cid, cid, username, "undelivered", idx + 1, msgs[idx], reason)
        save_reply(account, username, "undelivered", None, "sending")
        queue_for(cid).mark_sent(username, account, " - not delivered")
    elif reason:
        log(f"   {reason} -- skipping @{username}.", account)
        run.record(cid, cid, username, "skipped", None, None, reason)
    else:
        rotation[cid] += 1
        run.record(cid, cid, username, "sent", idx + 1, msgs[idx], None)
        log(f"   Sent {campaign['name']} message {idx + 1} to @{username}.", account)
        if not queue_for(cid).mark_sent(username, account):
            log(f"   WARNING: couldn't write 'sent' for @{username} into the sheet (open in Excel?). "
                "It's still recorded here, so it won't be messaged again.", account)
    return True


def followup_step(run, driver, settings, tried):
    """Sends one follow-up (if the person still hasn't answered). Returns
    False if no follow-up is due any more."""
    account = run.account
    item = next_followup(account, settings, tried)
    if item is None:
        run.end_campaign(FOLLOWUPS, "no more follow-ups due right now.")
        return False
    campaign, username = item["campaign"], item["target"]
    cid = campaign["id"]
    tried.add((cid, username))
    pool = followup_messages(campaign)
    idx = followups_sent(account, cid) % len(pool)  # this account's follow-up messages take turns
    run.names.setdefault(cid, campaign["name"])
    run.current, run.current_variant, run.current_campaign = username, f"follow-up {idx + 1}", cid
    log(f"-> @{username} (follow-up {idx + 1}, {campaign['name']} -- first DM {item['at'][:10]})", account)

    try:
        outcome, detail = ig.follow_up_one(driver, username, item["first_text"], pool[idx],
                                           log=lambda m: log(m, account))
    except WebDriverException as e:
        outcome, detail = "skipped", browser_error(e, driver)
    if outcome == "sent":
        run.record(FOLLOWUPS, cid, username, "sent", idx + 1, pool[idx], None, kind="followup")
        log(f"   Sent {campaign['name']} follow-up {idx + 1} to @{username}.", account)
    elif outcome == "replied":
        save_reply(account, username, "replied", detail, "follow-up check")
        run.record(FOLLOWUPS, cid, username, "replied", None, None, f"Already replied: {detail}", kind="followup")
        log(f"   @{username} already replied (\"{detail[:80]}\") -- no follow-up needed.", account)
    elif outcome == "undelivered":
        save_reply(account, username, "undelivered", None, "follow-up check")
        run.record(FOLLOWUPS, cid, username, "undelivered", None, None,
                   "First DM was never delivered (they only accept messages from people they follow)", kind="followup")
        log(f"   @{username} never got the first DM (Instagram didn't deliver it) -- skipping.", account)
    else:
        run.record(FOLLOWUPS, cid, username, "skipped", None, None, detail, kind="followup")
        log(f"   {detail} -- skipping @{username}.", account)
    return True


def check_replies(run, driver):
    """Goes through this account's inbox and records who answered. Looks
    back to just before the last check (the first time: to its first DM)."""
    account = run.account
    with db() as conn:
        wanted = {r[0] for r in conn.execute(
            "SELECT DISTINCT target FROM dms WHERE account=? AND status IN ('sent', 'undelivered')", (account,))}
        first = conn.execute("SELECT MIN(at) FROM dms WHERE account=? AND status='sent'", (account,)).fetchone()[0]
        last = conn.execute("SELECT scanned_at FROM reply_scans WHERE account=?", (account,)).fetchone()
        known = {(r["target"], r["state"]) for r in conn.execute(
            "SELECT target, state FROM replies WHERE account=?", (account,))}
    if not wanted:
        log("This account hasn't sent any DMs yet -- nothing to check.", account)
        return "nothing to check"
    since = datetime.strptime(last[0] if last else first, "%Y-%m-%d %H:%M:%S") - timedelta(days=1)
    hours = (datetime.now() - since).total_seconds() / 3600
    log(f"Checking the inbox for replies since {since:%d %b %H:%M}"
        + (" (first check -- this can take a while)" if not last else "") + "...", account)
    started = now()
    found, complete = ig.scan_inbox(driver, wanted, hours, log=lambda m: log(m, account),
                                    should_stop=run.stop.is_set)
    new = {u: v for u, v in found.items() if (u, v[0]) not in known}
    for username, (state, text) in found.items():
        save_reply(account, username, state, text, "inbox check")
    if not complete:
        # Didn't get all the way back: the next check starts from the same point again.
        log("   The check didn't get all the way back -- run Check replies again to cover the rest.", account)
    elif not run.stop.is_set():
        with db() as conn:
            conn.execute("INSERT INTO reply_scans (account, scanned_at) VALUES (?, ?) "
                         "ON CONFLICT (account) DO UPDATE SET scanned_at=excluded.scanned_at", (account, started))
    replied = sum(1 for s, _ in new.values() if s == "replied")
    undelivered = len(new) - replied
    summary = f"{replied} new repl{'y' if replied == 1 else 'ies'}, {undelivered} newly found not delivered"
    log(f"Reply check done: {summary}.", account)
    return summary


def run_worker(run, password):
    account = run.account
    headless = run.headless
    final, note = "completed", None

    def waiting_for_login():
        if headless:
            # No window to clear a CAPTCHA / code in -- give up instead of waiting 10 minutes.
            raise RuntimeError("Instagram wants a CAPTCHA / code / 'confirm it's you' check, which can't be "
                               "done headless. Click Open to log in with the window showing, then start again.")
        run.set_status("waiting for login")

    try:
        driver = browser_for(account, headless)
        # Detects on its own whether the account is logged in; if Instagram
        # needs a CAPTCHA / code, it waits until you've done it and carries on.
        ig.login(account, password, None, log=lambda m: log(m, account), driver=driver,
                 should_stop=run.stop.is_set, on_waiting=waiting_for_login)
        if run.check:
            run.set_status("checking replies")
            note = check_replies(run, driver)
        run.set_status("running")

        rotation = {c: sent_count_for(account, c) for c in run.plan if c != FOLLOWUPS}  # this account's own counter per campaign
        tried = set()  # follow-ups attempted this run
        while not run.stop.is_set():
            cid = run.next_campaign()
            if cid is None:
                break
            # Re-read the saved settings before every DM, so switching a message
            # off (or editing it) reaches running accounts from their next DM.
            settings = load_settings()
            if cid == FOLLOWUPS:
                did = followup_step(run, driver, settings, tried)
            else:
                did = dm_step(run, driver, cid, settings, rotation)
            run.current = run.current_variant = run.current_campaign = None
            if not did:
                continue

            if run.active_campaigns() and not run.stop.is_set():
                delay = settings["delay"]
                run.set_status("waiting")
                log(f"   Waiting {delay:g}s before the next one...", account)
                run.stop.wait(delay)
                run.set_status("running")
        if run.stop.is_set():
            final = "stopped"
        elif run.ended:
            note = "; ".join(f"{run.names[c]}: {r}" for c, r in run.ended.items())
            if not run.sent and not run.skipped:
                final = "error"
    except (Exception, SystemExit) as e:
        final = "stopped" if run.stop.is_set() else "error"
        note = str(e) or e.__class__.__name__
        log(("Stopped: " if final == "stopped" else "ERROR: ") + note, account)
        if final == "error":
            traceback.print_exc()
    finally:
        if headless:
            # An invisible Chrome can't be closed by hand and would keep the profile locked.
            close_browser(account)
        run.current = run.current_variant = run.current_campaign = None
        run.status = final
        run.save()
        with db() as conn:
            conn.execute("UPDATE runs SET status=?, ended_at=?, note=? WHERE id=?",
                         (final, now(), note, run.id))
        with runs_lock:
            active_runs.pop(account, None)
            still = {c for r in active_runs.values() for c in r.plan}
        for cid in run.plan:
            if cid not in still and cid != FOLLOWUPS:
                queue_for(cid).release_claims()
        if run.plan:
            summary = ", ".join(f"{run.names[c]} {run.sent_by[c]}/{n}" for c, n in run.plan.items())
            log(f"Run finished ({final}): {summary} sent, {run.skipped} skipped.", account)
        else:
            log(f"Reply check finished ({final}).", account)


def check_run_conflicts(account, accounts):
    if account not in accounts:
        raise ValueError(f"Unknown account '{account}'.")
    if account in active_runs:
        raise ValueError(f"'{account}' is already running.")
    if account in opening:
        raise ValueError(f"'{account}' is still opening its browser -- wait a moment.")


def start_runs(requests):
    """requests: [{"account": ..., "plan": {campaign id or FOLLOWUPS: count, ...}}, ...]
    -- starts each account on its campaigns; accounts share each campaign's queue."""
    accounts = dict(ig.read_accounts(ig.ACCOUNTS_PATH))
    settings = load_settings()
    for r in requests:
        # Follow-ups asked for alongside DMs but none due: send the DMs, leave the follow-ups out.
        if FOLLOWUPS in r["plan"] and len(r["plan"]) > 1 and not followups_due(settings, r["account"]):
            del r["plan"][FOLLOWUPS]
            log("No follow-ups are due right now -- starting just the DMs.", r["account"])
    requests = [r for r in requests if r["plan"]]
    if not requests:
        raise ValueError("Enter how many DMs or follow-ups to send for at least one account.")

    with runs_lock:
        for req in requests:
            a = req["account"]
            check_run_conflicts(a, accounts)
            for cid, count in req["plan"].items():
                if cid == FOLLOWUPS:
                    if count < 1:
                        raise ValueError(f"Enter how many follow-ups '{a}' should send (1 or more).")
                    if not followups_due(settings, a):
                        raise ValueError(f"No follow-ups are due for '{a}' right now.")
                    continue
                campaign = find_campaign(settings, cid)
                if count < 1:
                    raise ValueError(f"Enter how many {campaign['name']} DMs '{a}' should send (1 or more).")
                if not message_pool(clean_messages(campaign), a):
                    raise ValueError(f"{campaign['name']}: no switched-on message goes via '{a}'. Open the campaign "
                                     f"and switch on a message that has '{a}' (or 'All accounts') ticked.")
                if not campaign["lists"]:
                    raise ValueError(f"{campaign['name']} has no username files yet -- open it and upload one.")
                if not queue_for(cid).counts()["pending"]:
                    raise ValueError(f"Everyone in {campaign['name']} has already been messaged -- upload more usernames.")

        if not active_runs:
            console.clear()
        started = []
        for req in requests:
            names = {cid: LANE_NAMES.get(cid) or find_campaign(settings, cid)["name"] for cid in req["plan"]}
            with db() as conn:
                run_id = conn.execute(
                    "INSERT INTO runs (account, started_at, requested, status, campaign) VALUES (?, ?, ?, ?, ?)",
                    (req["account"], now(), sum(req["plan"].values()), "logging in", ",".join(req["plan"])),
                ).lastrowid
            run = Run(run_id, req["account"], req["plan"], names, settings.get("headless", False))
            run.save()
            active_runs[req["account"]] = run
            started.append(run)

    mode = "headless (no browser window)" if settings.get("headless") else "with the browser window showing"
    for run in started:
        plan = ", ".join(f"{run.names[c]} {n}" for c, n in run.plan.items())
        log(f"Run #{run.id} started {mode}: {plan}.", run.account)
        threading.Thread(target=run_worker, args=(run, accounts[run.account]), daemon=True).start()


def start_check(account):
    """Starts a reply check for one account: goes through its inbox, sends nothing."""
    accounts = dict(ig.read_accounts(ig.ACCOUNTS_PATH))
    settings = load_settings()
    with runs_lock:
        check_run_conflicts(account, accounts)
        if not active_runs:
            console.clear()
        with db() as conn:
            run_id = conn.execute(
                "INSERT INTO runs (account, started_at, requested, status, campaign) VALUES (?, ?, 0, ?, ?)",
                (account, now(), "logging in", CHECK)).lastrowid
        run = Run(run_id, account, {}, {}, settings.get("headless", False), check=True)
        run.save()
        active_runs[account] = run
    log(f"Run #{run.id}: checking replies (sends nothing).", account)
    threading.Thread(target=run_worker, args=(run, accounts[account]), daemon=True).start()


opening = set()  # accounts whose Chrome window is being launched by "Open"


def open_account(account):
    """Open this account's Chrome window and log in (credentials are filled
    in; you finish any CAPTCHA / 2FA by hand). Sends no DMs. The window is
    kept and reused by the account's next run. Always opens with the window
    showing, whatever the headless setting -- the point is to see it."""
    accounts = dict(ig.read_accounts(ig.ACCOUNTS_PATH))
    if account not in accounts:
        raise ValueError(f"Unknown account '{account}'.")
    with runs_lock:
        if account in active_runs:
            raise ValueError(f"'{account}' is running -- its window is already open.")
        if account in opening:
            raise ValueError(f"'{account}' is already opening.")
        opening.add(account)
    threading.Thread(target=open_worker, args=(account, accounts[account]), daemon=True).start()


def open_worker(account, password):
    try:
        driver = drivers.get(account)
        if driver is not None and driver_alive(driver) and not getattr(driver, "dash_headless", False):
            # Already open: bring the window to the front, and retry the login if it isn't in.
            driver.minimize_window()
            driver.maximize_window()
            if ig.is_logged_in(driver):
                log("Window is already open and logged in -- brought it to the front.", account)
            else:
                log("Window is open but not logged in -- filling in the login again.", account)
                ig.login(account, password, None, log=lambda m: log(m, account), driver=driver, wait=False)
            return
        log("Opening Chrome for this account (no DMs will be sent)...", account)
        driver = browser_for(account, headless=False)
        # Logs in if needed (fills the form and submits) but doesn't wait on you.
        ig.login(account, password, None, log=lambda m: log(m, account), driver=driver, wait=False)
        if not ig.is_logged_in(driver):
            log("If Instagram asks for a CAPTCHA / code / 'confirm it's you', do it in that window. "
                "The dashboard shows 'logged in' once it's through.", account)
    except Exception as e:
        log(f"ERROR opening the browser: {e}", account)
    finally:
        with runs_lock:
            opening.discard(account)


def browser_states(account_names):
    """'opening' / 'logged in' / 'not logged in' for accounts with a
    dashboard-owned Chrome window that isn't in a run right now."""
    with runs_lock:
        running, busy = set(active_runs), set(opening)
    states = {}
    for a in account_names:
        if a in busy:
            states[a] = "opening"
        elif a not in running and a in drivers:
            if driver_alive(drivers[a]):
                states[a] = "logged in" if ig.is_logged_in(drivers[a]) else "not logged in"
            else:
                drivers.pop(a, None)  # you closed the window
    return states


# ---------- read-only views ----------

def snapshot(cid=None):
    settings = load_settings()
    try:
        account_names = [a for a, _ in ig.read_accounts(ig.ACCOUNTS_PATH)]
    except (Exception, SystemExit):
        account_names = []
    with runs_lock:
        live = [r.public() for r in active_runs.values()]
    names = {**LANE_NAMES, **{c["id"]: c["name"] for c in settings["campaigns"]}}

    today = datetime.now().strftime("%Y-%m-%d")
    with db() as conn:
        stat_rows = conn.execute("""
            SELECT account, SUM(status='sent' AND kind IS NULL) AS sent,
                   SUM(status='sent' AND kind IS NULL AND substr(at, 1, 10)=?) AS today,
                   SUM(status='sent' AND kind='followup') AS followups,
                   SUM(status IN ('skipped', 'undelivered') AND kind IS NULL) AS skipped
            FROM dms GROUP BY account
        """, (today,)).fetchall()
        replied_by_acct = {r[0]: r[1] for r in conn.execute(
            "SELECT account, COUNT(*) FROM replies WHERE state='replied' GROUP BY account")}
        last_check = {r[0]: r[1] for r in conn.execute("SELECT account, scanned_at FROM reply_scans")}
        # People DM'd per campaign who answered / weren't delivered to.
        reply_counts = {r["campaign"]: dict(r) for r in conn.execute("""
            SELECT d.campaign, COUNT(DISTINCT CASE WHEN r.state='replied' THEN d.account || ' ' || d.target END) AS replied,
                   COUNT(DISTINCT CASE WHEN r.state='undelivered' THEN d.account || ' ' || d.target END) AS undelivered
            FROM dms d JOIN replies r ON r.account = d.account AND r.target = d.target
            WHERE d.kind IS NULL AND d.status IN ('sent', 'undelivered') AND d.campaign IS NOT NULL
            GROUP BY d.campaign""")}
        run_rows = conn.execute("SELECT account, COUNT(*) AS runs, MAX(started_at) AS last_run FROM runs GROUP BY account").fetchall()
        runs = [dict(r) for r in conn.execute("SELECT * FROM runs ORDER BY id DESC LIMIT 100")]
        per_campaign = {r["campaign"]: dict(r) for r in conn.execute("""
            SELECT campaign, SUM(status='sent' AND kind IS NULL AND substr(at, 1, 10)=?) AS today, MAX(at) AS last_dm
            FROM dms WHERE campaign IS NOT NULL GROUP BY campaign
        """, (today,))}

    blank = {"sent": 0, "today": 0, "skipped": 0, "followups": 0, "runs": 0, "last_run": None}
    stats = {a: {"account": a, **blank} for a in account_names}
    for r in stat_rows:
        stats.setdefault(r["account"], {"account": r["account"], **blank})
        stats[r["account"]].update(sent=r["sent"] or 0, today=r["today"] or 0, skipped=r["skipped"] or 0,
                                   followups=r["followups"] or 0)
    for r in run_rows:
        stats.setdefault(r["account"], {"account": r["account"], **blank})
        stats[r["account"]].update(runs=r["runs"], last_run=r["last_run"])
    for a, s in stats.items():
        s.update(replied=replied_by_acct.get(a, 0), last_check=last_check.get(a))
    fu_counts = followup_counts(settings)
    for r in runs:
        r["plan"] = json.loads(r["plan"]) if r.get("plan") else None
        r["campaign_names"] = [names.get(c, c) for c in (r.get("campaign") or "").split(",") if c]

    campaigns = []
    for c in settings["campaigns"]:
        counts = queue_for(c["id"]).counts()
        cleaned = clean_messages(c)
        pc = per_campaign.get(c["id"], {})
        campaigns.append({
            "id": c["id"], "name": c["name"], "files": len(c["lists"]), **counts,
            "messages_on": sum(cleaned["message_enabled"]), "messages_total": len(cleaned["messages"]),
            "pools": {a: len(message_pool(cleaned, a)) for a in account_names},
            "running": [r["account"] for r in live if any(p["id"] == c["id"] for p in r["plan"])],
            "today": pc.get("today") or 0, "last_dm": pc.get("last_dm"),
            "replied": (reply_counts.get(c["id"]) or {}).get("replied", 0),
            "followup_on": followups_on(c),
            "followups_due": sum(fu_counts.get(c["id"], {"due": {}})["due"].values()),
        })

    state = {
        "live": sorted(live, key=lambda r: r["account"].lower()),
        "browsers": browser_states(account_names),
        "console": list(console),
        "accounts": account_names,
        "settings": {"delay": settings["delay"], "headless": settings["headless"]},
        "campaigns": campaigns,
        "stats": sorted(stats.values(), key=lambda s: s["account"].lower()),
        "runs": runs,
        # Follow-ups due right now per account, in total and per campaign.
        "followups_due": {a: sum(v["due"].get(a, 0) for v in fu_counts.values()) for a in account_names},
        "followups_by_campaign": {cid_: v["due"] for cid_, v in fu_counts.items()},
    }
    campaign = get_campaign(settings, cid) if cid else None
    if campaign:
        state["campaign"] = campaign_detail(campaign, account_names, live, fu_counts.get(campaign["id"]))
    return state


def campaign_detail(campaign, account_names, live, fu_counts=None):
    cid = campaign["id"]
    queue = queue_for(cid)
    with db() as conn:
        dms = [dict(r) for r in conn.execute(
            "SELECT * FROM dms WHERE campaign=? ORDER BY id DESC LIMIT 1000", (cid,))]
        variant_counts = {r["variant"]: r["n"] for r in conn.execute(
            "SELECT variant, COUNT(*) AS n FROM dms WHERE campaign=? AND status='sent' AND kind IS NULL "
            "GROUP BY variant", (cid,))}
        followup_variant_counts = {r["variant"]: r["n"] for r in conn.execute(
            "SELECT variant, COUNT(*) AS n FROM dms WHERE campaign=? AND status='sent' AND kind='followup' "
            "GROUP BY variant", (cid,))}
        # Latest first DM per username in this campaign, to show who sent it and when in the queue.
        last_dm = {r["target"]: dict(r) for r in conn.execute("""
            SELECT target, account, at, variant, status FROM dms
            WHERE id IN (SELECT MAX(id) FROM dms WHERE campaign=? AND kind IS NULL GROUP BY target)
        """, (cid,))}
        sent_by_acct = {r["account"]: r["n"] for r in conn.execute(
            "SELECT account, COUNT(*) AS n FROM dms WHERE campaign=? AND status='sent' AND kind IS NULL "
            "GROUP BY account", (cid,))}
        # What each conversation in this campaign came to: an answer / not delivered,
        # and the follow-up (if one went out).
        convo = {}
        for r in conn.execute("""
            SELECT d.account, d.target, MAX(d.at) AS dm_at, r.state, r.text, r.at AS seen_at, r.source
            FROM dms d JOIN replies r ON r.account = d.account AND r.target = d.target
            WHERE d.campaign = ? AND d.kind IS NULL AND d.status IN ('sent', 'undelivered')
            GROUP BY d.account, d.target""", (cid,)):
            convo[(r["account"], r["target"])] = dict(r)
        followed = {(r["account"], r["target"]): r["at"] for r in conn.execute(
            "SELECT account, target, MAX(at) AS at FROM dms WHERE campaign=? AND kind='followup' AND status='sent' "
            "GROUP BY account, target", (cid,))}
        first_sent = conn.execute(
            "SELECT COUNT(*) FROM (SELECT DISTINCT account, target FROM dms WHERE campaign=? AND kind IS NULL "
            "AND status IN ('sent', 'undelivered'))", (cid,)).fetchone()[0]

    # Per-account message rotation in this campaign, over the messages each account may send.
    cleaned = clean_messages(campaign)
    per = campaign["per_variant"]
    rotation = []
    for a in sorted(set(account_names) | set(sent_by_acct), key=str.lower):
        c = sent_by_acct.get(a, 0)
        pool = message_pool(cleaned, a)
        rotation.append({
            "account": a, "sent_in_campaign": c, "pool": [i + 1 for i in pool],
            "variant": pool[ig.variant_index(len(pool), c, per)] + 1 if pool else None,
            "block_done": c % per, "per": per,
            "next_variant": pool[ig.variant_index(len(pool), c + (per - c % per), per)] + 1 if pool else None,
        })

    in_flight = {r["current"]: r["account"] for r in live if r["current"] and r["current_campaign"] == cid}
    claimed = queue.in_flight()
    pending, done = [], []
    for username, is_done in queue.rows():
        dm = last_dm.get(username)
        if is_done:
            sent = dm and dm["status"] in ("sent", "undelivered")
            key = (dm["account"], username) if sent else None
            reply = convo.get(key) if key else None
            done.append({"username": username, "sent_by": sent and dm["account"], "at": sent and dm["at"],
                         "variant": sent and dm["variant"],
                         "outcome": "undelivered" if sent and dm["status"] == "undelivered"
                         else reply and reply["state"],
                         "reply": reply and reply["text"], "followed_up": followed.get(key) if key else None})
        else:
            pending.append({"username": username, "sending_by": in_flight.get(username),
                            "claimed_by": claimed.get(username),
                            "last_skip": dm["at"] if dm and dm["status"] == "skipped" else None})
    # Anything claimed this session but not being sent right now was skipped -- not "next".
    upcoming = [p for p in pending if not p["claimed_by"]]
    sending = [p for p in pending if p["sending_by"]]

    stats = queue.file_stats()
    lists = [{"file": f, "name": Path(f).name, **stats.get(f, {})} for f in campaign["lists"]]
    counts = queue.counts()

    # Replies, newest first, and the follow-up numbers.
    replies = sorted(({"username": t, "account": a, "text": r["text"], "seen_at": r["seen_at"], "dm_at": r["dm_at"],
                       "followed_up": followed.get((a, t)), "source": r["source"]}
                      for (a, t), r in convo.items() if r["state"] == "replied"),
                     key=lambda r: r["seen_at"], reverse=True)
    for d in dms:
        r = convo.get((d["account"], d["target"])) if d["kind"] is None else None
        d["outcome"] = r and r["state"]
        d["reply"] = r and r["text"]
        d["followed_up"] = followed.get((d["account"], d["target"])) if d["kind"] is None else None
    fu = campaign["followup"]
    fu_counts = fu_counts or {"due": {}, "waiting": {}}
    followup = {
        "enabled": fu["enabled"], "days": fu["days"], "messages": fu["messages"],
        "variant_counts": followup_variant_counts,
        "due": fu_counts["due"], "waiting": fu_counts["waiting"],
        "stats": {
            "messaged": first_sent,
            "replied": len(replies),
            "undelivered": sum(1 for r in convo.values() if r["state"] == "undelivered"),
            "followed_up": len(followed),
            "replied_after_followup": sum(1 for r in replies if r["followed_up"] and r["seen_at"] > r["followed_up"]),
            "due": sum(fu_counts["due"].values()), "waiting": sum(fu_counts["waiting"].values()),
        },
    }
    return {
        "id": cid, "name": campaign["name"], "per_variant": per,
        "messages": campaign["messages"], "message_accounts": campaign["message_accounts"],
        "message_enabled": campaign["message_enabled"],
        "lists": lists,
        "sheet": {**counts, "pending": len(pending), "sent": len(done)},
        "rotation": rotation,
        "queue": {"upcoming": upcoming[:QUEUE_LIMIT], "sending": sending,
                  "pending": pending[:QUEUE_LIMIT], "sent": done[::-1][:QUEUE_LIMIT]},
        "variant_counts": variant_counts,
        "dms": dms,
        "followup": followup,
        "replies": replies[:QUEUE_LIMIT],
    }


# ---------- HTTP ----------

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass  # keep the console for run logs only

    def send_json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        try:
            self.end_headers()
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionAbortedError, ConnectionResetError):
            pass  # the page was closed / navigated away mid-reply

    def read_body(self):
        length = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(length)

    def do_GET(self):
        url = urlparse(self.path)
        if url.path in ("/", "/index.html"):
            body = HTML_PATH.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif url.path == "/api/state":
            try:
                self.send_json(snapshot(parse_qs(url.query).get("campaign", [None])[0]))
            except Exception as e:
                traceback.print_exc()
                self.send_json({"error": str(e)}, 500)
        else:
            self.send_json({"error": "not found"}, 404)

    def do_POST(self):
        try:
            url = urlparse(self.path)
            query = parse_qs(url.query)
            if url.path == "/api/upload":
                # Raw file bytes in the body; ?campaign=<id>&name=<original filename>
                cid = query.get("campaign", [""])[0]
                filename = query.get("name", ["usernames.xlsx"])[0]
                name, info, no_handle = save_uploaded_list(cid, filename, self.read_body())
                campaign = find_campaign(load_settings(), cid)
                log(f"{campaign['name']}: added {Path(name).name} -- {info.get('usernames', 0)} usernames, "
                    f"{info.get('new', 0)} new to this campaign"
                    + (f", {info['dupes']} already in its other files" if info.get("dupes") else "")
                    + (f"; {no_handle} rows had no Instagram username and were left out." if no_handle else "."))
                return self.send_json({"ok": True, "file": name, "no_handle": no_handle, **info})

            data = json.loads(self.read_body() or b"{}")
            if url.path == "/api/campaigns/create":
                return self.send_json({"ok": True, "id": create_campaign(data.get("name", ""))})
            elif url.path == "/api/campaigns/rename":
                rename_campaign(str(data.get("id", "")), data.get("name", ""))
            elif url.path == "/api/campaigns/delete":
                delete_campaign(str(data.get("id", "")))
            elif url.path == "/api/lists/remove":
                remove_list(str(data.get("campaign", "")), str(data.get("file", "")))
            elif url.path == "/api/settings":
                # One campaign's messages + rotation size.
                cid = str(data.get("campaign", ""))
                messages = [str(m) for m in data.get("messages", [])]
                via = data.get("message_accounts", [])
                on = data.get("message_enabled", [])

                def save_messages(settings):
                    c = find_campaign(settings, cid)
                    c["messages"] = messages
                    c["message_accounts"] = [[str(a) for a in (via[i] if i < len(via) else []) or []]
                                             for i in range(len(messages))]
                    c["message_enabled"] = [bool(on[i]) if i < len(on) else True for i in range(len(messages))]
                    c["per_variant"] = max(1, int(data.get("per_variant", 5)))
                mutate_settings(save_messages)
            elif url.path == "/api/followup":
                # One campaign's follow-up: on/off, after how many days, the message(s).
                cid = str(data.get("campaign", ""))
                days = float(data.get("days", 3))
                if days <= 0:
                    raise ValueError("Follow-ups need to wait at least part of a day.")
                messages = [str(m) for m in data.get("messages", [])]

                def save_followup(settings):
                    find_campaign(settings, cid)["followup"] = {
                        "enabled": bool(data.get("enabled")), "days": days,
                        "messages": [m for m in messages if m.strip()]}
                mutate_settings(save_followup)
            elif url.path == "/api/check":
                start_check(str(data.get("account", "")))
            elif url.path == "/api/delay":
                delay = max(0, float(data.get("delay", 10)))
                mutate_settings(lambda s: s.update(delay=delay))
            elif url.path == "/api/headless":
                # Applies to accounts started afterwards; running ones keep their mode.
                mutate_settings(lambda s: s.update(headless=bool(data.get("headless"))))
            elif url.path == "/api/start":
                start_runs([{"account": str(r.get("account", "")),
                             "plan": {str(c): int(n or 0) for c, n in (r.get("plan") or {}).items() if int(n or 0) > 0}}
                            for r in data.get("runs", [])])
            elif url.path == "/api/stop":
                # {"account": "x"} stops one; no account stops all.
                with runs_lock:
                    targets = [r for a, r in active_runs.items() if not data.get("account") or a == data["account"]]
                for run in targets:
                    run.stop.set()
                    run.set_status("stopping")
                    log("Stop requested -- finishing the current DM, then stopping.", run.account)
            elif url.path == "/api/open":
                open_account(str(data.get("account", "")))
            else:
                return self.send_json({"error": "not found"}, 404)
            self.send_json({"ok": True})
        except (ValueError, SystemExit) as e:
            self.send_json({"error": str(e)}, 400)
        except Exception as e:
            traceback.print_exc()
            self.send_json({"error": str(e)}, 500)


def main():
    url = f"http://{HOST}:{PORT}"
    try:
        server = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError:
        print(f"The dashboard is already running -- opening {url}")
        webbrowser.open(url)
        return
    init_db()
    if SETTINGS_PATH.exists() and "campaigns" not in json.loads(SETTINGS_PATH.read_text(encoding="utf-8")):
        try:
            import migrate_to_campaigns  # one-off: sorts the old single-list setup into campaigns
            migrate_to_campaigns.migrate(SCRIPT_DIR)
        except ImportError:
            pass
    save_settings(load_settings())  # anything still old-style becomes one campaign
    print(f"Dashboard running at {url}  (Ctrl+C here to quit)")
    if not os.environ.get("DM_DASHBOARD_NO_BROWSER"):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down. Any open Chrome windows stay open.")


if __name__ == "__main__":
    main()
