"""
Log into Instagram (picking which account from account_details.xlsx,
columns: "user name", "password"), then send a DM to a batch of usernames
pulled from test_username.xlsx (column: "username"), using the message text
in message_to_send.docx.

Each account gets its OWN persistent Chrome profile folder (under
./chrome_profiles_instagram/<username>/), so their sessions don't collide.
Pick the same account again later and, if it's already logged in, this just
opens straight to its feed instead of logging in again.

FLOW
  1. Asks which account to use, and how many usernames to message this run.
  2. Logs into that account (or reuses its saved session).
  3. Reads test_username.xlsx top to bottom, skipping any row whose "Sent"
     column is already filled in, and takes the next N un-sent rows.
  4. For each one: opens instagram.com/<username>/ (skipping deleted /
     private accounts), clicks Message, types one of the messages from
     message_to_send.docx into the chat popup that opens, sends it, checks
     it actually went out, waits 10 seconds, then marks that row
     "Sent" (saved to the file immediately) before moving to the next username.
     Each paragraph in the doc is a separate message: the first 5 recipients
     get message 1, the next 5 get message 2, then 3, then back to 1. The
     position comes from how many rows are already marked sent, so the
     rotation continues across runs.

ONE-TIME SETUP
    pip install -r requirements.txt

NOTES
  - The Search -> profile -> Message -> compose-box steps are built from
    Instagram's standard, well-established DM UI pattern (Shift+Enter for a
    line break, Enter to send) but were NOT verified live end-to-end the way
    the rest of this project's scripts were -- a safety check in the coding
    tool stepped in right as I was about to click a real "Message" button
    and inspect the send flow on a live profile, since that's a real-world
    action on someone else's account. So: please do a first test run against
    the two rows already in test_username.xlsx (your own test accounts)
    before pointing this at real creators, and tell me what breaks, if
    anything, so I can fix the exact selector.
  - Storing plaintext passwords in an Excel file is inherently insecure --
    anything with file access on this machine can read it.
  - Instagram actively fights automation and can flag Selenium's browser
    fingerprint with a CAPTCHA / "confirm it's you" checkpoint, especially
    on an account's first login here. This script pauses and waits for you
    to clear it by hand when that happens -- it will not try to solve a
    CAPTCHA itself.
  - Instagram's terms restrict automated/bot access, same caveat as the
    Facebook script. Sending a batch of near-identical DMs is also the kind
    of pattern platforms watch for -- go slow, and watch the account for any
    warning/restriction after a run.
"""

import random
import re
import time
from pathlib import Path

import docx
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    ElementNotInteractableException,
    TimeoutException,
    WebDriverException,
)

SCRIPT_DIR = Path(__file__).resolve().parent
IG_PROFILES_DIR = SCRIPT_DIR / "chrome_profiles_instagram"
ACCOUNTS_PATH = SCRIPT_DIR / "account_details.xlsx"
TARGETS_PATH = SCRIPT_DIR / "test_username.xlsx"  # swap this later for the real list
MESSAGE_PATH = SCRIPT_DIR / "message_to_send.docx"
SENT_HEADER = "DM Sent"
MESSAGES_PER_VARIANT = 5  # recipients per message before rotating to the next one

LOGIN_URL = "https://www.instagram.com/accounts/login/"
HOME_URL = "https://www.instagram.com/"


# ---------- accounts / login ----------

def read_accounts(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    headers = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]

    def find_col(*names):
        for name in names:
            if name in headers:
                return headers.index(name) + 1
        return None

    user_col = find_col("user name", "username", "email")
    pass_col = find_col("password", "pass")
    if not user_col or not pass_col:
        raise SystemExit(
            f"Couldn't find username/password columns in {path.name}. "
            f"Found headers: {headers}"
        )

    accounts = []
    for row in range(2, ws.max_row + 1):
        username = ws.cell(row=row, column=user_col).value
        password = ws.cell(row=row, column=pass_col).value
        if username and password:
            accounts.append((str(username).strip(), str(password)))
    if not accounts:
        raise SystemExit(f"No accounts found in {path.name}.")
    return accounts


def choose_account(accounts):
    print("\nWhich account do you want to log into?")
    for i, (username, _) in enumerate(accounts, start=1):
        print(f"  {i}) {username}")
    while True:
        raw = input(f"Enter a number (1-{len(accounts)}): ").strip()
        try:
            choice = int(raw)
        except ValueError:
            print("  Please enter a number.")
            continue
        if 1 <= choice <= len(accounts):
            return accounts[choice - 1]
        print(f"  Please enter a number between 1 and {len(accounts)}.")


def ask_send_count():
    while True:
        raw = input("How many usernames do you want to message this run? ").strip()
        try:
            n = int(raw)
        except ValueError:
            print("  Please enter a whole number.")
            continue
        if n < 1:
            print("  Please enter a number >= 1.")
            continue
        return n


def safe_folder_name(name):
    return "".join(c if c.isalnum() or c in "-_." else "_" for c in name)


def profile_dir_for(username):
    profile_dir = IG_PROFILES_DIR / safe_folder_name(username)
    profile_dir.mkdir(parents=True, exist_ok=True)
    return profile_dir


def _chrome_processes_using(profile_dir):
    """[(pid, is_headless)] for the main Chrome process of every Chrome
    running on this profile folder (Windows)."""
    import json
    import subprocess
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | "
             "Select-Object ProcessId, CommandLine | ConvertTo-Json -Compress"],
            capture_output=True, text=True, timeout=30).stdout.strip()
        procs = json.loads(out) if out else []
    except Exception:
        return []
    if isinstance(procs, dict):
        procs = [procs]
    needle = str(profile_dir).lower().rstrip("\\/")
    return [(p["ProcessId"], "--headless" in (p["CommandLine"] or ""))
            for p in procs
            if needle in (p.get("CommandLine") or "").lower() and "--type=" not in (p["CommandLine"] or "")]


def free_profile(profile_dir, log=print):
    """A Chrome left behind on this profile (e.g. a headless one orphaned when
    the dashboard window was closed mid-run) keeps it locked, and every new
    launch then dies with "DevToolsActivePort file doesn't exist". Closes
    leftover *headless* Chromes (they're invisible, so nobody's using them)
    and clears stale lock files. Returns how many visible windows still hold it."""
    import subprocess
    visible = 0
    for pid, headless in _chrome_processes_using(profile_dir):
        if headless:
            subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True)
            log(f"Closed a leftover hidden Chrome (pid {pid}) that was locking the profile.")
        else:
            visible += 1
    if not visible:
        time.sleep(1.5)
        for name in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
            try:
                (Path(profile_dir) / name).unlink()
            except OSError:
                pass
    return visible


def build_driver(profile_dir, headless=False, log=print):
    """headless=True runs Chrome with no window (nothing on screen, same
    profile / saved login). If Chrome won't start because something still
    holds the profile, frees it and tries once more."""
    try:
        return _start_chrome(profile_dir, headless)
    except WebDriverException as e:
        msg = str(e).lower()
        if not any(s in msg for s in ("devtoolsactiveport", "chrome failed to start", "already in use")):
            raise
        if free_profile(profile_dir, log=log):
            raise RuntimeError(
                "A Chrome window for this account is already open that the dashboard doesn't control "
                "(from an earlier session). Close that window and try again.") from None
        log("Chrome didn't start (profile was locked) -- retrying...")
        return _start_chrome(profile_dir, headless)


def _start_chrome(profile_dir, headless):
    options = Options()
    options.add_argument(f"--user-data-dir={profile_dir}")
    options.add_argument("--profile-directory=Default")
    if headless:
        options.add_argument("--headless=new")
        options.add_argument("--window-size=1920,1080")  # --start-maximized means nothing without a window
    else:
        options.add_argument("--start-maximized")
        options.add_experimental_option("detach", True)  # keep the browser open after the script exits
    return webdriver.Chrome(options=options)


def dismiss_popup(driver, timeout=6):
    """Click a 'Not now' / 'Not Now' button if one shows up (the 'Save
    login info' / 'Turn on notifications' prompts). No-op if absent."""
    xpath = '//*[self::button or @role="button"][contains(translate(., "N", "n"), "not now")]'
    try:
        btn = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((By.XPATH, xpath)))
        btn.click()
        return True
    except TimeoutException:
        return False


def is_logged_in(driver):
    """Instagram sets a `sessionid` cookie only for a logged-in session."""
    try:
        return any(c.get("name") == "sessionid" and c.get("value") for c in driver.get_cookies())
    except Exception:
        return False


# (username field, password field) names -- Instagram currently uses the
# first pair; the second is its older markup, kept in case it comes back.
LOGIN_FIELD_NAMES = [("email", "pass"), ("username", "password")]


def _usable(el):
    """On the page AND visible/enabled -- Instagram renders the inputs a
    moment before they can take clicks or typing."""
    try:
        return el.is_displayed() and el.is_enabled()
    except WebDriverException:
        return False


def find_login_form(driver):
    for user_name, pass_name in LOGIN_FIELD_NAMES:
        users = [e for e in driver.find_elements(By.NAME, user_name) if _usable(e)]
        passes = [e for e in driver.find_elements(By.NAME, pass_name) if _usable(e)]
        if users and passes:
            return users[0], passes[0]
    return None


def fill_field(driver, el, text):
    """Replace whatever is in the input with `text`; True if it stuck."""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    try:
        el.click()
    except (ElementNotInteractableException, ElementClickInterceptedException):
        driver.execute_script("arguments[0].focus();", el)  # something's on top of it
    el.send_keys(Keys.CONTROL, "a")  # clear anything Chrome autofilled
    el.send_keys(Keys.DELETE)
    el.send_keys(text)
    return el.get_attribute("value") == text


def dismiss_cookie_banner(driver):
    """The 'Allow cookies' dialog Instagram shows in some regions blocks the form."""
    xpath = ('//button[contains(., "Allow all cookies") or contains(., "Decline optional cookies") '
             'or contains(., "Only allow essential cookies")]')
    for btn in driver.find_elements(By.XPATH, xpath):
        try:
            btn.click()
            time.sleep(1)
            return
        except WebDriverException:
            continue


def login(username, password, profile_dir, log=print, driver=None, wait=True,
          wait_timeout=600, should_stop=lambda: False, on_waiting=lambda: None):
    """Opens this account's browser and gets it logged in, whatever state it's in:
      - already logged in (saved session): returns straight away
      - login form showing: fills in the username and password and submits
      - then, if `wait`, keeps checking until the login has gone through --
        including while you clear a CAPTCHA / code / "confirm it's you"
        check by hand -- and continues on its own, up to `wait_timeout`s.
    With wait=False it returns right after submitting (the dashboard's
    "Open" button)."""
    if driver is None:
        driver = build_driver(profile_dir)
    driver.get(LOGIN_URL)

    # Logged in -> Instagram redirects away from the login page and the
    # session cookie is there; logged out -> the form shows up. Keep trying
    # until the form is actually usable (it renders before it's clickable).
    submitted = False
    last_error = None
    deadline = time.time() + 30
    while time.time() < deadline:
        if is_logged_in(driver):
            log("Already logged in.")
            return driver
        dismiss_cookie_banner(driver)
        form = find_login_form(driver)
        if form:
            user_field, pass_field = form
            try:
                if fill_field(driver, user_field, username) and fill_field(driver, pass_field, password):
                    pass_field.send_keys(Keys.ENTER)
                    submitted = True
                    break
                last_error = "the text didn't stick in the fields"
            except WebDriverException as e:
                last_error = e.msg or str(e)  # page still settling -- try again
        time.sleep(0.7)

    if submitted:
        log("Filled in the username and password and submitted.")
    else:
        log("Couldn't fill in the login form" + (f" ({last_error.splitlines()[0]})" if last_error else "")
            + " -- log in by hand in the browser window.")

    if not wait:
        return driver

    announced = False
    started = time.time()
    while not is_logged_in(driver):
        if should_stop():
            raise RuntimeError("Stopped while waiting for login.")
        if time.time() - started > wait_timeout:
            raise RuntimeError(f"Still not logged in after {wait_timeout // 60} minutes.")
        if not announced and time.time() - started > 8:
            # Still not in after a few seconds: probably a CAPTCHA / code / checkpoint.
            log("Waiting for the login to finish -- if Instagram shows a CAPTCHA, code or "
                "'confirm it's you' check, complete it in the browser window. "
                "It'll carry on by itself once you're in.")
            on_waiting()
            announced = True
        time.sleep(1)

    log("Logged in.")
    # "Save your login info?" / "Turn on notifications?" -- each a no-op if absent.
    dismiss_popup(driver, timeout=4)
    dismiss_popup(driver, timeout=3)
    return driver


# ---------- message source ----------

def read_messages(path):
    """Each non-empty paragraph in the doc (the numbered 1, 2, 3 list) is
    its own message variant."""
    doc = docx.Document(path)
    messages = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if not messages:
        raise SystemExit(f"{path.name} appears to be empty.")
    return messages


def variant_index(num_messages, sent_so_far, per_variant=MESSAGES_PER_VARIANT):
    """Rotate variants in blocks: first `per_variant` recipients get
    message 1, the next block gets message 2, ... then wrap back to 1."""
    return (sent_so_far // per_variant) % num_messages


# ---------- targets sheet (usernames to message + status tracking) ----------

# Our own tracking column. Only these headers are ever read as "already
# DM'd" -- never a generic "Status" column, which in exported lead sheets
# means something else entirely (e.g. "Not Set" / "Interested").
SENT_HEADERS = ("dm sent", "sent")  # "sent" = what older versions of this script added


def sent_col_index(headers):
    headers_lower = [str(h).strip().lower() if h else "" for h in headers]
    for name in SENT_HEADERS:
        if name in headers_lower:
            return headers_lower.index(name) + 1
    return None


def is_sent_value(value):
    """We only ever write 'sent' / 'sent (<account>)'."""
    return value is not None and str(value).strip().lower().startswith("sent")


def open_targets_workbook(path):
    wb = load_workbook(path)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    if sent_col_index(headers) is None:
        ws.cell(row=1, column=len(headers) + 1, value=SENT_HEADER)
        wb.save(path)
        headers.append(SENT_HEADER)
    return wb, ws, headers


USERNAME_HEADERS = ("username", "user name", "usernames", "test_username",
                    "instagram username", "instagram", "ig username", "ig", "handle", "account")

IG_HANDLE = re.compile(r"[a-z0-9._]{1,30}")
# instagram.com/<these>/... are pages, not profiles.
NOT_PROFILES = {"p", "reel", "reels", "stories", "explore", "accounts", "tv", "direct", "about", "legal", "developer"}


def clean_username(value, link_only=False):
    """'@Some.Name', 'https://www.instagram.com/some.name/?hl=en' -> 'some.name'.
    Returns "" for anything that isn't an Instagram handle (emails, other
    sites, post links, ...). Lowercased because the profile-link match in
    search results is case-sensitive and Instagram's hrefs are lowercase.
    `link_only`: only accept instagram.com links (for general URL columns
    like "Website", where a bare 'foo.com' isn't a handle)."""
    if value is None:
        return ""
    s = str(value).strip()
    low = s.lower()
    if "instagram.com/" in low:
        s = s[low.index("instagram.com/") + len("instagram.com/"):]
        s = s.split("?")[0].split("#")[0].strip("/").split("/")[0]
    elif link_only:
        return ""
    s = s.lstrip("@").strip().lower()
    if not IG_HANDLE.fullmatch(s) or s in NOT_PROFILES or not s.strip("."):
        return ""
    return s


def username_sources(ws, headers, sample=300):
    """Where to look for each row's handle, in order: username-type columns,
    then any column holding instagram.com links (e.g. "Website").
    Returns [(1-based column, link_only), ...]."""
    headers_lower = [str(h).strip().lower() if h else "" for h in headers]
    sent_col = sent_col_index(headers)
    named = [i for i, h in enumerate(headers_lower) if h in USERNAME_HEADERS]
    named += [i for i, h in enumerate(headers_lower)
              if i not in named and any(w in h for w in ("user", "handle", "insta"))]
    linked = set()
    for row in ws.iter_rows(min_row=2, max_row=sample + 1, values_only=True):
        for i, v in enumerate(row):
            if v is not None and "instagram.com/" in str(v).lower():
                linked.add(i)
    sources = [(i + 1, False) for i in named]
    sources += [(i + 1, True) for i in sorted(linked) if i not in named]
    return [(c, lo) for c, lo in sources if c != sent_col]


def target_rows(ws, headers):
    """Every Instagram handle in the sheet, once, in sheet order:
    ([(row_numbers, username, is_sent), ...], sent_col, rows_without_handle).
    row_numbers lists every row holding that handle (duplicates get marked
    together)."""
    sources = username_sources(ws, headers)
    if not sources:
        raise SystemExit(f"Couldn't find a username column or Instagram profile links. Found headers: {headers}")
    sent_col = sent_col_index(headers)
    if sent_col is None:
        raise SystemExit(f"Couldn't find the '{SENT_HEADER}' column. Found headers: {headers}")

    by_user, order, no_handle = {}, [], 0
    for r, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not any(v is not None and str(v).strip() for v in row):
            continue  # blank row
        username = ""
        for col, link_only in sources:
            if col <= len(row):
                username = clean_username(row[col - 1], link_only)
                if username:
                    break
        if not username:
            no_handle += 1
            continue
        sent = sent_col <= len(row) and is_sent_value(row[sent_col - 1])
        if username in by_user:
            by_user[username][0].append(r)
            by_user[username][1] = by_user[username][1] or sent
        else:
            by_user[username] = [[r], sent]
            order.append(username)
    rows = [(by_user[u][0], u, by_user[u][1]) for u in order]
    return rows, sent_col, no_handle


def pending_rows(ws, headers):
    rows, sent_col, _ = target_rows(ws, headers)
    pending = [(r, u) for r, u, sent in rows if not sent]
    return pending, sent_col, len(rows) - len(pending)


# ---------- Instagram UI: search -> profile -> message ----------

def find_clickable_by_aria_label(driver, label, timeout=10):
    """Instagram's icon buttons (Search, Home, Message, ...) are almost
    always an SVG with an aria-label and NO visible text -- find that, then
    walk up to the nearest actually-clickable ancestor (a/button/role)."""
    try:
        el = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.XPATH, f'//*[@aria-label="{label}"]'))
        )
    except TimeoutException:
        return None
    clickable = el
    for _ in range(6):
        if clickable.tag_name in ("a", "button") or clickable.get_attribute("role") in ("link", "button"):
            break
        clickable = clickable.find_element(By.XPATH, "..")
    return clickable


def open_search(driver):
    clickable = find_clickable_by_aria_label(driver, "Search")
    if clickable is None:
        raise RuntimeError("Couldn't find the Search icon in the left nav.")
    driver.execute_script("arguments[0].click();", clickable)


def search_and_open_profile(driver, username, timeout=10):
    open_search(driver)
    try:
        search_input = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.XPATH, '//input[@aria-label="Search input"]'))
        )
    except TimeoutException:
        return False
    driver.execute_script("arguments[0].click();", search_input)
    search_input.send_keys(username)
    try:
        result = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.XPATH, f'//a[contains(@href, "/{username}/")]'))
        )
    except TimeoutException:
        return False
    driver.execute_script("arguments[0].click();", result)
    try:
        WebDriverWait(driver, timeout).until(EC.url_contains(f"/{username}"))
    except TimeoutException:
        pass
    return True


def click_message_button(driver, timeout=10):
    # Primary: on a profile page this is a visibly-labeled button sitting
    # next to "Follow" -- its whole rendered text is exactly "Message".
    # (An aria-label search here was matching an unrelated element, likely
    # the persistent Messages chat-bubble widget in the corner, not this
    # button -- exact text match avoids that ambiguity.)
    xpath = '//*[self::button or @role="button"][normalize-space(.)="Message"]'
    try:
        btn = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((By.XPATH, xpath)))
        driver.execute_script("arguments[0].click();", btn)
        return True
    except TimeoutException:
        pass

    # Fallback: an icon-only variant, in case some profile layouts use that instead.
    clickable = find_clickable_by_aria_label(driver, "Message", timeout=3)
    if clickable is not None:
        driver.execute_script("arguments[0].click();", clickable)
        return True
    return False


_LOWER = 'translate(normalize-space(.), "ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz")'
# Things you can click inside a popup.
_CLICKABLE = ('*[self::button or self::a or @role="button" or @role="radio" or @role="menuitem" '
              'or @role="option" or @role="link" or @tabindex="0"]')
# The compose box, by its specific labels only (not "any editable div", which
# a popup could also contain). Instagram's current composer (a Lexical editor
# in the bottom-right chat popup the Message button opens) carries
# role="textbox" + aria-placeholder="Message..."; the older aria-label /
# textarea versions are kept in case they come back.
_MESSAGE_BOX_XPATH = ('//div[@contenteditable="true"][contains(@aria-placeholder, "Message")]'
                      ' | //div[@contenteditable="true"][contains(@aria-label, "Message")]'
                      ' | //textarea[contains(@placeholder, "Message")]')


def _smallest(elements):
    """XPath text matches include every ancestor of the real button too;
    the one with the least text is the button itself."""
    visible = [e for e in elements if _usable(e)]
    return min(visible, key=lambda e: len(e.text or ""), default=None)


def partnership_popup_open(driver):
    xpath = f'//*[@role="dialog"][contains({_LOWER}, "partnership")]'
    return any(_usable(p) for p in driver.find_elements(By.XPATH, xpath))


def handle_message_type_popup(driver, log=lambda m: None, timeout=8):
    """Some creator / business accounts pop up a choice after you click
    Message: send a *partnership* message or a normal *message request*.
    If that popup shows, pick the message-request option (never anything
    mentioning partnership) and click through a Next / Continue if one
    follows. Returns as soon as the normal message box is there instead.
    Returns True if it handled a popup."""
    popup_xpath = f'//*[@role="dialog"][contains({_LOWER}, "partnership")]'
    choice_xpath = (f'{popup_xpath}//{_CLICKABLE}[contains({_LOWER}, "request")]'
                    f'[not(contains({_LOWER}, "partnership"))][not(contains({_LOWER}, "send"))]')
    # "Send message request"-style labels are the choice itself, so allow
    # those too -- but only if they say "request" and not "partnership".
    choice_xpath_send = (f'{popup_xpath}//{_CLICKABLE}[contains({_LOWER}, "request")]'
                         f'[not(contains({_LOWER}, "partnership"))]')
    # Last resort, if the normal option is just called "Message" / "Regular message".
    choice_xpath_plain = (f'{popup_xpath}//{_CLICKABLE}[contains({_LOWER}, "message")]'
                          f'[not(contains({_LOWER}, "partnership"))][not(contains({_LOWER}, "learn"))]')
    next_xpath = (f'//*[@role="dialog"]//{_CLICKABLE}'
                  f'[{_LOWER}="next" or {_LOWER}="continue" or {_LOWER}="ok" or {_LOWER}="got it"]')

    deadline = time.time() + timeout
    while time.time() < deadline:
        popups = [p for p in driver.find_elements(By.XPATH, popup_xpath) if _usable(p)]
        if not popups:
            if any(_usable(b) for b in driver.find_elements(By.XPATH, _MESSAGE_BOX_XPATH)):
                return False  # no popup -- straight to the message box
            time.sleep(0.4)
            continue

        choice = _smallest(driver.find_elements(By.XPATH, choice_xpath)) or \
            _smallest(driver.find_elements(By.XPATH, choice_xpath_send)) or \
            _smallest(driver.find_elements(By.XPATH, choice_xpath_plain))
        if choice is None:
            time.sleep(0.4)  # popup still animating in
            continue
        label = (choice.text or "").strip().splitlines()[0] if (choice.text or "").strip() else "request"
        try:
            choice.click()
        except WebDriverException:
            driver.execute_script("arguments[0].click();", choice)
        log(f"   Partnership popup -- chose '{label}'.")
        time.sleep(1.2)

        # A confirm step after choosing, if Instagram shows one.
        nxt = _smallest(driver.find_elements(By.XPATH, next_xpath))
        if nxt is not None:
            try:
                nxt.click()
            except WebDriverException:
                driver.execute_script("arguments[0].click();", nxt)
            time.sleep(1.2)
        return True
    return False


def _chat_window_text(box):
    """Text of the chat window around a compose box (its nearest labelled
    ancestor -- the popup, or the thread pane on /direct/)."""
    try:
        window = box.find_elements(By.XPATH, "ancestor::*[@aria-label][1]")
        return (window[0].text if window else "").lower()
    except WebDriverException:
        return ""


def find_message_box(driver, username=None, timeout=12):
    """The visible compose box -- preferring the chat window that names
    `username`, so a leftover popup for someone else is never typed into.
    Never falls back to "any editable div" (that could be a comment box)."""
    def visible_boxes(d):
        boxes = [b for b in d.find_elements(By.XPATH, _MESSAGE_BOX_XPATH) if _usable(b)]
        return boxes or False

    try:
        boxes = WebDriverWait(driver, timeout).until(visible_boxes)
    except TimeoutException:
        return None
    if username:
        mine = [b for b in boxes if username.lower() in _chat_window_text(b)]
        if mine:
            return mine[-1]
        if len(boxes) > 1:
            return None  # several chats open and none clearly theirs -- don't guess
    return boxes[-1]


def human_type(box, text, min_delay=0.03, max_delay=0.12):
    """Types one character at a time with randomized pauses, instead of
    Selenium's default send_keys (which lands the whole string basically
    instantly, like a paste)."""
    for ch in text:
        box.send_keys(ch)
        time.sleep(random.uniform(min_delay, max_delay))


def type_and_send_message(driver, box, text):
    lines = text.split("\n")
    # A real (trusted) click, not a JS one -- same lesson as the Facebook
    # clipboard bug: this contenteditable editor doesn't reliably accept
    # focus/typed input from a JS-triggered click, only a genuine one.
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", box)
    box.click()
    for i, line in enumerate(lines):
        if line:
            human_type(box, line)
        if i < len(lines) - 1:
            ActionChains(driver).key_down(Keys.SHIFT).send_keys(Keys.ENTER).key_up(Keys.SHIFT).perform()
            time.sleep(random.uniform(0.15, 0.4))
    time.sleep(random.uniform(0.3, 0.8))  # brief pause before sending, like a person re-reading
    box.send_keys(Keys.ENTER)
    return message_left_box(driver, box)


def message_left_box(driver, box, timeout=8):
    """True once the compose box has emptied (Instagram clears it when the
    message goes out). Text still sitting there means it never sent."""
    def emptied(_):
        try:
            return not (box.text or "").strip()
        except WebDriverException:
            return True  # the box was re-rendered -- the thread moved on
    try:
        WebDriverWait(driver, timeout).until(emptied)
        return True
    except TimeoutException:
        return False


class InstagramBlocked(RuntimeError):
    """Instagram is rate-limiting / restricting this account -- carrying on
    would only make it worse, so the run stops."""


_BLOCK_PHRASES = ("try again later", "we restrict certain activity", "we limit how often",
                  "action blocked", "your account has been suspended", "confirm it's you")


def check_blocked(driver):
    """Raises InstagramBlocked if a dialog on the page is a block / limit warning."""
    try:
        dialogs = " ".join(e.text for e in driver.find_elements(
            By.XPATH, '//*[@role="dialog" or @role="alertdialog"]')).lower()
    except WebDriverException:
        return
    for phrase in _BLOCK_PHRASES:
        if phrase in dialogs:
            raise InstagramBlocked(f"Instagram says \"{phrase}\" -- stopping so the account isn't pushed further. "
                                   "Check it in the browser and give it a few hours before the next run.")


def open_profile(driver, username, timeout=12):
    """Goes straight to instagram.com/<username>/ (search often doesn't list
    the exact handle in its top results). Returns None once the profile is
    showing, or why it can't be messaged."""
    driver.get(f"https://www.instagram.com/{username}/")
    gone = f'//span[contains({_LOWER}, "this page isn")]'  # "Sorry, this page isn't available."
    loaded = ('//*[self::button or @role="button"][starts-with(normalize-space(.), "Follow") '
              'or normalize-space(.)="Message" or normalize-space(.)="Requested"]')
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: d.find_elements(By.XPATH, gone) or d.find_elements(By.XPATH, loaded))
    except TimeoutException:
        return "Profile page didn't load"
    if driver.find_elements(By.XPATH, gone):
        return "Account doesn't exist any more (deleted, banned or renamed)"
    return None


def is_private_profile(driver):
    return bool(driver.find_elements(
        By.XPATH, '//*[contains(text(), "This account is private") or contains(text(), "This profile is private")]'))


def open_chat(driver, username, log=lambda m: None):
    """Profile -> Message -> (partnership popup) -> the chat with `username`.
    Returns (compose box, None), or (None, why it couldn't). Raises
    InstagramBlocked / RuntimeError (logged out) like send_one."""
    problem = open_profile(driver, username)
    if not is_logged_in(driver):
        raise RuntimeError("Instagram logged this account out. Click Open to log back in, then start again.")
    if problem:
        return None, problem
    time.sleep(random.uniform(1.0, 2.0))

    if not click_message_button(driver):
        check_blocked(driver)
        if is_private_profile(driver):
            return None, "Private account -- Instagram shows no Message button"
        return None, "Couldn't find a Message button"
    time.sleep(1)

    # "Partnership message or message request?" popup on some accounts.
    handle_message_type_popup(driver, log=log)
    if partnership_popup_open(driver):
        return None, "Partnership popup appeared and the message-request option couldn't be picked"

    box = find_message_box(driver, username)
    if box is None:
        check_blocked(driver)
        return None, "Couldn't find the message box"
    return box, None


# Start of the skip reason send_one returns when Instagram took the message
# but says the person can't receive it (they only accept DMs from people
# they follow). Such a DM was never delivered -- it isn't "sent".
NOT_DELIVERED = "Not delivered"
_NOT_DELIVERED_PHRASES = ("can't receive your message", "can’t receive your message")


def send_one(driver, username, text, log=lambda m: None):
    """Opens `username`'s profile and DMs them `text`. Returns None when
    sent, or the reason it had to skip them (starting with NOT_DELIVERED if
    Instagram refused to deliver it). Raises InstagramBlocked if Instagram
    is restricting the account, and RuntimeError if it's logged out."""
    box, problem = open_chat(driver, username, log)
    if problem:
        return problem
    window = chat_window(driver, box)

    sent = type_and_send_message(driver, box, text)
    check_blocked(driver)
    if not sent:
        return "Typed the message but it didn't send (still in the box)"
    if window is not None and _wait_for_not_delivered(driver, window):
        return f"{NOT_DELIVERED} -- they only accept messages from people they follow"
    return None


# ---------- reading a conversation (did they reply?) ----------

def chat_window(driver, box):
    """The chat around a compose box: the bottom-right popup, or the thread
    pane on /direct/ -- the first ancestor tall enough to hold the messages."""
    try:
        return driver.execute_script(
            "let e = arguments[0];"
            "for (let i = 0; i < 40 && e; i++) { if (e.getBoundingClientRect().height > 300) return e; e = e.parentElement; }"
            "return null;", box)
    except WebDriverException:
        return None


# Message bubbles on screen in a chat, oldest first. Ours sit on the right of
# the chat, theirs on the left (bubbles never reach past the middle), so
# "mine" = the bubble's centre is right of the chat's centre. Older messages
# Instagram hasn't rendered (zero size) are left out.
_READ_CHAT_JS = r"""
const win = arguments[0], wb = win.getBoundingClientRect(), mid = wb.left + wb.width / 2;
const out = [];
for (const e of win.querySelectorAll('div[dir="auto"]')) {
  if (!e.closest('[role="presentation"]') || e.parentElement.closest('div[dir="auto"]')) continue;
  const b = e.getBoundingClientRect();
  if (b.width < 1 || b.height < 1) continue;
  out.push([b.top, (b.left + b.right) / 2 > mid, e.innerText || ""]);
}
out.sort((x, y) => x[0] - y[0]);
return {bubbles: out.map(x => [x[1], x[2]]), text: win.innerText || ""};
"""


def read_chat(driver, window):
    """{"bubbles": [(mine, text), ...] oldest first, "text": all the chat's text}"""
    try:
        chat = driver.execute_script(_READ_CHAT_JS, window)
    except WebDriverException:
        return {"bubbles": [], "text": ""}
    return {"bubbles": [(bool(m), t) for m, t in chat["bubbles"]], "text": chat["text"]}


def _wait_for_chat(driver, window, timeout=8):
    """The chat once its messages have rendered (same count twice in a row)."""
    deadline, last = time.time() + timeout, None
    while True:
        chat = read_chat(driver, window)
        n = len(chat["bubbles"])
        if (n and n == last) or time.time() > deadline:
            return chat
        last = n
        time.sleep(0.8)


def _wait_for_not_delivered(driver, window, timeout=3):
    deadline = time.time() + timeout
    while time.time() < deadline:
        text = read_chat(driver, window)["text"].lower()
        if any(p in text for p in _NOT_DELIVERED_PHRASES):
            return True
        time.sleep(0.5)
    return False


def _normalise(text):
    """Letters and digits only -- Instagram renders emoji as images, so they
    drop out of the page text."""
    return re.sub(r"[\W_]+", "", (text or "").lower())


def same_message(shown, ours):
    a, b = _normalise(shown), _normalise(ours)
    n = min(len(a), len(b), 40)
    return n >= 8 and a[:n] == b[:n]


def chat_state(chat, first_text):
    """Whether they answered our DM `first_text` in this chat:
    ("replied", their latest message) / ("undelivered", None) /
    ("no reply", None) / ("unknown", why)."""
    bubbles = chat["bubbles"]
    ours = [i for i, (mine, t) in enumerate(bubbles) if mine and same_message(t, first_text)]
    # Can't place our DM (edited, or scrolled out of view): any message of
    # theirs on screen counts as a reply, so we never chase someone who answered.
    after = [t for mine, t in bubbles[ours[-1] + 1:] if not mine] if ours else [t for mine, t in bubbles if not mine]
    if after:
        return "replied", " ".join(after[-1].split()) or "(a photo / sticker / voice note)"
    if any(p in chat["text"].lower() for p in _NOT_DELIVERED_PHRASES):
        return "undelivered", None
    if not any(mine for mine, _ in bubbles):
        return "unknown", "Couldn't find our DM in the chat"
    return "no reply", None


def follow_up_one(driver, username, first_text, text, log=lambda m: None, send=True):
    """Opens the chat with `username`, checks whether they replied to our DM
    `first_text`, and if they didn't, sends `text`. Returns (outcome, detail):
    ("sent", None) / ("replied", their message) / ("undelivered", None) /
    ("skipped", why) -- and ("no reply", None) with send=False."""
    box, problem = open_chat(driver, username, log)
    if problem:
        return "skipped", problem
    window = chat_window(driver, box)
    if window is None:
        return "skipped", "Couldn't find the chat window"
    state, detail = chat_state(_wait_for_chat(driver, window), first_text)
    if state in ("replied", "undelivered"):
        return state, detail
    if state == "unknown":
        return "skipped", detail
    if not send:
        return "no reply", None
    sent = type_and_send_message(driver, box, text)
    check_blocked(driver)
    if not sent:
        return "skipped", "Typed the follow-up but it didn't send (still in the box)"
    return "sent", None


# ---------- inbox scan: who replied ----------

INBOX_URL = "https://www.instagram.com/direct/inbox/"

# Conversation rows in the inbox list, each as its lines of text, e.g.
# ["Amba", "Would love to hear more", "2h"], or with extras like
# ["Dom", "Yes", "5d", "Unread"] / ["Anthony", "• AI-generated profile", "You: ...", "2h"].
_INBOX_ROWS_JS = r"""
return [...document.querySelectorAll('[role="button"]')].filter(e => {
  const b = e.getBoundingClientRect();
  return b.left < 480 && b.width > 250 && b.height > 30 && (e.innerText || "").includes("·");
}).map(e => e.innerText.split("\n").map(s => s.trim()).filter(s => s && s !== "·"));
"""
_CLICK_ROW_JS = r"""
const row = [...document.querySelectorAll('[role="button"]')].find(e => {
  const b = e.getBoundingClientRect();
  if (b.left >= 480 || b.width <= 250) return false;
  const parts = (e.innerText || "").split("\n").map(s => s.trim()).filter(s => s && s !== "·");
  return parts.join("|") === arguments[0];
});
if (!row) return false;
row.scrollIntoView({block: "center"}); row.click(); return true;
"""
_SCROLL_INBOX_JS = r"""
const rows = [...document.querySelectorAll('[role="button"]')].filter(e => e.getBoundingClientRect().left < 480 && (e.innerText || "").includes("·"));
if (!rows.length) return false;
let p = rows[rows.length - 1].parentElement;
while (p && !(p.scrollHeight > p.clientHeight + 10 && /auto|scroll/.test(getComputedStyle(p).overflowY))) p = p.parentElement;
if (!p) return null;
const before = p.scrollTop;
p.scrollTop += arguments[0];
return [before, p.scrollTop, p.scrollHeight];
"""
_THREAD_USER_JS = r"""
const e = [...document.querySelectorAll('[aria-label^="Open the profile page of"]')]
  .sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top)[0];
return e ? e.getAttribute("aria-label").replace("Open the profile page of", "").trim() : null;
"""
# Previews of a conversation whose latest message is ours.
_OURS_PREVIEW = re.compile(r"^You(:| sent| reacted| replied| unsent| liked| shared| started| missed| called| changed| named| added| removed| left| created)")


def _age_hours(label):
    """Inbox age labels: 'now', '34m', '5h', '2d', '3w', '1y'."""
    m = re.fullmatch(r"(\d+)\s*([mhdwy])", label.strip().lower())
    if label.strip().lower() in ("now", "just now"):
        return 0
    if not m:
        return None
    return int(m.group(1)) * {"m": 1 / 60, "h": 1, "d": 24, "w": 168, "y": 8760}[m.group(2)]


def _parse_inbox_row(parts):
    """A row's lines -> (key, last-message preview, age label, unread). The
    age is the last line that looks like one ('5d'); the preview is the line
    right before it (a trailing 'Unread' and labels like '• AI-generated
    profile' are skipped)."""
    key = "|".join(parts)
    ages = [i for i, p in enumerate(parts) if _age_hours(p) is not None]
    if not ages or ages[-1] < 2:
        return key, "", "", False  # no preview line -- nothing to go on
    i = ages[-1]
    return key, parts[i - 1], parts[i], "unread" in (x.lower() for x in parts[i + 1:])


def _open_inbox_row(driver, key, timeout=6):
    """Clicks a conversation in the inbox list; returns its @username (None
    if it didn't open or isn't a person, e.g. a group)."""
    before = driver.current_url
    if not driver.execute_script(_CLICK_ROW_JS, key):
        return None
    try:
        WebDriverWait(driver, timeout).until(lambda d: d.current_url != before and "/direct/t/" in d.current_url)
    except TimeoutException:
        return None
    time.sleep(0.8)  # the header follows the URL a moment later
    try:
        user = WebDriverWait(driver, timeout).until(lambda d: d.execute_script(_THREAD_USER_JS))
    except TimeoutException:
        return None
    return clean_username(user) or None


def _scroll_inbox(driver, by):
    return driver.execute_script(_SCROLL_INBOX_JS, by)


def _collect_inbox(driver, max_age_hours, log, should_stop, label):
    """Pass 1: scrolls the open inbox list back to `max_age_hours` without
    opening anything (opening conversations along the way makes Instagram
    stop loading older ones), noting each conversation whose latest message
    is theirs. Returns ([(key, preview, unread), ...] in list order, reached)."""
    seen, found, stuck, old_in_a_row, last_age = set(), [], 0, 0, ""
    while not should_stop():
        new = 0
        for parts in driver.execute_script(_INBOX_ROWS_JS):
            key, preview, age, unread = _parse_inbox_row(parts)
            if key in seen:
                continue
            seen.add(key)
            new += 1
            last_age = age or last_age
            if len(seen) % 250 == 0:
                log(f"   {label}: {len(seen)} conversations so far (back to {last_age} ago)...")
            hours = _age_hours(age) if age else None
            # Newest first, so a few in a row past the limit means we're done (one could be pinned).
            old_in_a_row = old_in_a_row + 1 if hours is not None and hours > max_age_hours else 0
            if old_in_a_row >= 3:
                log(f"   {label}: went through {len(seen)} conversations (back to {last_age} ago).")
                return found, True
            if not old_in_a_row and preview and not _OURS_PREVIEW.match(preview):
                found.append((key, preview, unread))
        # Every so often scroll back up a bit, to nudge Instagram into loading more.
        if _scroll_inbox(driver, -1500 if stuck and stuck % 5 == 0 else 700) is None:
            log(f"   {label}: couldn't scroll the list.")
            return found, False
        stuck = 0 if new else stuck + 1
        if stuck >= 25:
            log(f"   {label}: Instagram stopped loading older conversations after {len(seen)} "
                f"(back to {last_age or '?'} ago).")
            return found, False
        time.sleep(1.5)
    return found, False


def scan_inbox(driver, wanted, max_age_hours, log=lambda m: None, should_stop=lambda: False):
    """Goes through the inbox (Primary and General) back to `max_age_hours`
    and finds which of the `wanted` usernames have answered: a conversation
    whose latest message is theirs. (Their message is newer than our DM,
    since our DM is in that conversation.) Opens just those conversations,
    to read the username -- which marks them as seen on Instagram.
    Returns ({username: ("replied", their latest message) or ("undelivered", None)},
    complete) -- complete is False if it couldn't get all the way back."""
    driver.get(INBOX_URL)
    try:
        WebDriverWait(driver, 20).until(lambda d: d.execute_script(_INBOX_ROWS_JS))
    except TimeoutException:
        if not is_logged_in(driver):
            raise RuntimeError("Instagram logged this account out. Click Open to log back in, then try again.")
        log("   The inbox didn't load (or it's empty).")
        return {}, False
    dismiss_popup(driver, timeout=2)
    tabs = [t for t in ("Primary", "General")
            if driver.find_elements(By.XPATH, f'//*[@role="tab"][normalize-space(.)="{t}"]')]
    found, complete = {}, True
    for tab in tabs or [None]:
        label = tab or "Inbox"
        if tab:
            try:
                el = driver.find_element(By.XPATH, f'//*[@role="tab"][normalize-space(.)="{tab}"]')
                driver.execute_script("arguments[0].click();", el)
                time.sleep(2.5)
            except WebDriverException:
                log(f"   Couldn't open the {tab} tab.")
                complete = False
                continue
        candidates, reached = _collect_inbox(driver, max_age_hours, log, should_stop, label)
        complete = complete and reached
        if should_stop():
            return found, False

        # Pass 2: back to the top of the (now loaded) list and down again,
        # opening just those conversations to read who they're with.
        todo = {key: (preview, unread) for key, preview, unread in candidates}
        if todo:
            log(f"   {label}: {len(todo)} conversations end with their message -- checking who they are...")
        _scroll_inbox(driver, -10 ** 7)
        time.sleep(2)
        stuck = 0
        while todo and not should_stop():
            hits = [k for k in (_parse_inbox_row(p)[0] for p in driver.execute_script(_INBOX_ROWS_JS)) if k in todo]
            for key in hits:
                preview, unread = todo.pop(key)
                username = _open_inbox_row(driver, key)
                if not username or username not in wanted or username in found:
                    continue
                if any(p in preview.lower() for p in _NOT_DELIVERED_PHRASES):
                    found[username] = ("undelivered", None)
                else:
                    found[username] = ("replied", preview)
                    log(f"   @{username} replied{' (was unread)' if unread else ''}: {preview[:80]}")
            pos = _scroll_inbox(driver, 700)
            if pos is None:
                break
            stuck = 0 if hits or pos[1] != pos[0] else stuck + 1
            if stuck >= 5:
                break  # bottom of the loaded list
            time.sleep(0.8)
        if todo and not should_stop():
            # Their latest message moved (a new message brings a conversation to the top) --
            # the next check picks those up.
            log(f"   {label}: {len(todo)} couldn't be found again (they moved) -- the next check gets them.")
    return found, complete and not should_stop()


def send_dms(driver, count, messages=None, per_variant=MESSAGES_PER_VARIANT, delay=10,
              log=print, should_stop=lambda: False, on_result=None, targets_path=TARGETS_PATH):
    """Messages the next `count` un-sent usernames in `targets_path`.
    `on_result(username, status, variant_idx, text, reason)` is called for
    every target, with status "sent" or "skipped" -- the dashboard uses it
    for its log."""
    if messages is None:
        messages = read_messages(MESSAGE_PATH)
    on_result = on_result or (lambda *a: None)

    wb, ws, headers = open_targets_workbook(targets_path)
    rows, sent_col, sent_so_far = pending_rows(ws, headers)
    if not rows:
        log(f"No pending (un-sent) usernames left in {targets_path.name}.")
        return

    todo = rows[:count]
    log(f"Sending to {len(todo)} of {len(rows)} pending usernames...")

    for i, (row_num, username) in enumerate(todo):
        if should_stop():
            log("Stop requested -- ending the run.")
            break
        log(f"-> {username}")
        idx = variant_index(len(messages), sent_so_far, per_variant)
        reason = send_one(driver, username, messages[idx])
        if reason:
            log(f"   {reason} -- skipping '{username}'.")
            on_result(username, "skipped", None, None, reason)
            continue
        log(f"   Sent message {idx + 1} to '{username}'.")

        for r in row_num:  # every row holding this username
            ws.cell(row=r, column=sent_col, value="sent")
        wb.save(targets_path)
        sent_so_far += 1
        on_result(username, "sent", idx, messages[idx], None)

        if i < len(todo) - 1:
            log(f"   Waiting {delay}s before the next one...")
            for _ in range(int(delay * 10)):
                if should_stop():
                    break
                time.sleep(0.1)

    log("Done with this batch. Leaving the browser open.")


# ---------- entry point ----------

def main():
    print("Instagram login + DM sender")
    print("=" * 50)
    accounts = read_accounts(ACCOUNTS_PATH)
    username, password = choose_account(accounts)
    count = ask_send_count()
    print(f"\nUsing account: {username}")

    profile_dir = profile_dir_for(username)
    driver = login(username, password, profile_dir)

    send_dms(driver, count)


if __name__ == "__main__":
    main()
