"""
Export creator usernames + emails from Meta's Creator Marketing Hub
(business.facebook.com/creator_marketing_hub) into a CSV file.

RUNNING THIS FILE RUNS THE FULL FILTER SWEEP (see
facebook_creator_hub_filter_sweep.py): it copies your link, then goes through
every Followers, Age and Gender option one at a time. The steps below describe
what happens on each of those pages.

WHAT THIS DOES
  1. Asks how many creators you want to extract.
  2. Opens a dedicated Chrome window and goes straight to the link you paste
     (a creator list, "View saved creators" list, or a search/discovery
     results page -- anywhere that shows creator cards). It waits
     automatically (polling, no keypress needed) until cards are visible --
     log in (including 2FA) yourself if you're asked to.
  3. Scrolls through the page, clicks each creator's "Contact" button ->
     "Copy email address", and records the username + email.
  4. Asks whether to add to an old sheet (you pick which one from the
     exports folder) or create a new one (you name it). Sheets are .csv
     files. Every row is written IMMEDIATELY as each email is copied (not
     batched), so you never lose progress.

ONE-TIME SETUP
    pip install -r requirements.txt

NOTES
  - The Chrome window this launches is a SEPARATE profile from your normal
    Chrome (stored in .\\chrome_profile next to this script). You only need
    to log in + do 2FA once, ever -- the session is saved in that profile
    folder, so future runs skip straight past login.
  - Duplicates are only checked within the sheet you're writing to: a
    username already in THAT file is skipped. Other sheets are ignored.
  - If the CSV is open in Excel while the script runs, Windows locks it; the
    script waits and retries until you close it rather than losing rows.
  - Facebook's Business Suite UI can change without notice, and Meta's
    terms generally restrict automated access -- this drives the browser
    exactly the way you would by hand (you do the login/2FA yourself), but
    there's still a real chance of a bot-detection challenge or selectors
    breaking if Meta changes the page. If a step stops finding elements,
    that's the most likely reason.
"""

import csv
import time
from pathlib import Path

import pyperclip
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
)

SCRIPT_DIR = Path(__file__).resolve().parent
PROFILE_DIR = SCRIPT_DIR / "chrome_profile"
EXPORTS_DIR = SCRIPT_DIR / "exports"

INVALID_FILENAME_CHARS = '<>:"/\\|?*'
CSV_HEADER = ["Username", "Email"]

CONTACT_BTN_XPATH = './/div[@role="button"][contains(., "Contact")]'
COPY_EMAIL_XPATH = '//div[@role="menuitem"][contains(., "Copy email address")]'
CARD_XPATH = '//a[.//div[@role="button"][contains(., "Contact")]]'  # grid view card (what we scrape)
ROW_XPATH = '//tr[.//div[@role="button"][contains(., "Contact")]]'  # list view row (only to detect that view)
ANY_CREATOR_XPATH = f"{CARD_XPATH} | {ROW_XPATH}"

VIEW_TOGGLE_JS = """
    // The grid/list switch next to "Sort by": two role=button divs with
    // aria-pressed. Returns [gridButton, listButton].
    for (const b of document.querySelectorAll('div[role="button"][aria-pressed]')) {
        const pair = b.parentElement && b.parentElement.parentElement
            ? [...b.parentElement.parentElement.querySelectorAll('div[role="button"][aria-pressed]')]
            : [];
        if (pair.length === 2) return pair;
    }
    return null;
"""

CARD_USERNAMES_JS = """
    // First non-blank line of each card's text is the creator's username.
    const snap = document.evaluate(arguments[0], document, null,
        XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null);
    const out = [];
    for (let i = 0; i < snap.snapshotLength; i++) {
        const lines = snap.snapshotItem(i).innerText.split('\\n')
            .map(s => s.replace(/\\u200b/g, '').trim()).filter(Boolean);
        out.push(lines.length ? lines[0] : '');
    }
    return out;
"""


def ask_int(prompt, allow_blank_default=None, min_value=0):
    while True:
        raw = input(prompt).strip()
        if not raw and allow_blank_default is not None:
            return allow_blank_default
        try:
            value = int(raw)
        except ValueError:
            print("  Please enter a whole number.")
            continue
        if value < min_value:
            print(f"  Please enter a number >= {min_value}.")
            continue
        return value


def build_driver():
    PROFILE_DIR.mkdir(exist_ok=True)
    options = Options()
    options.add_argument(f"--user-data-dir={PROFILE_DIR}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--start-maximized")
    return webdriver.Chrome(options=options)


def js_click(driver, element):
    """Click via JS instead of WebDriver's native click. Facebook's UI has
    overlapping layers that make the native click's point-based hit-test fail
    with ElementClickIntercepted even when the element is perfectly clickable.
    NOTE: do not use this for the "Copy email address" click -- Chrome's
    clipboard-write API silently no-ops on JS-triggered clicks because they
    don't carry real user activation. Use real_click for that one."""
    driver.execute_script("arguments[0].click();", element)


def real_click(driver, element):
    """A genuine (trusted) click, required for anything that needs real user
    activation in the browser -- e.g. Chrome's clipboard-write API, which
    silently no-ops on a JS-triggered click. Falls back to scrolling into
    view and retrying once if something else is intercepting the click."""
    try:
        element.click()
    except ElementClickInterceptedException:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", element)
        time.sleep(0.2)
        element.click()


def wait_for_cards_ready(driver, timeout=180):
    """Poll until at least one creator card is visible, instead of blocking on
    a keypress. Covers both cases: session already logged in (persisted
    profile -> near instant) and a fresh profile where you still need to log
    in + do 2FA by hand (you have up to `timeout` seconds to do that)."""
    print("\nWaiting for creators to load (log in now if you're prompted to)...")
    deadline = time.time() + timeout
    last_log = 0.0
    while time.time() < deadline:
        if driver.find_elements(By.XPATH, ANY_CREATOR_XPATH):
            print("Creators loaded.")
            return
        if time.time() - last_log > 15:
            print("  ...still waiting (log in if you're being asked to)")
            last_log = time.time()
        time.sleep(2)
    raise TimeoutException(
        "Timed out waiting for creator cards to appear. Make sure the link you "
        "pasted actually shows a page of creator cards, then re-run the script."
    )


def ask_yes_no(prompt):
    while True:
        ans = input(prompt).strip().lower()
        if ans in ("y", "yes"):
            return True
        if ans in ("n", "no"):
            return False
        print("  Please answer y or n.")


def ask_new_csv_path():
    """Name for a brand-new CSV. Re-asks if it's empty or already taken."""
    while True:
        name = input("What name do you want to give this new sheet? ").strip()
        for ext in (".csv", ".xlsx"):
            if name.lower().endswith(ext):
                name = name[: -len(ext)].strip()
        name = "".join("_" if c in INVALID_FILENAME_CHARS else c for c in name).strip(" .")
        if not name:
            print("  Please enter a name.")
            continue
        path = EXPORTS_DIR / f"{name}.csv"
        if path.exists():
            print(f"  '{path.name}' already exists - pick a different name, or add to it as an old file.")
            continue
        return path


def choose_output_file():
    """Returns (path, is_existing_file). Always asks whether to add to an old
    CSV (and which one) or start a new one."""
    EXPORTS_DIR.mkdir(exist_ok=True)
    existing = sorted(EXPORTS_DIR.glob("*.csv"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not existing:
        print("No old sheets in the exports folder yet - creating a new one.")
        return ask_new_csv_path(), False

    if not ask_yes_no("Do you want to add creators to an old sheet? (y/n): "):
        return ask_new_csv_path(), False

    print("\nOld sheets (most recently changed first):")
    for i, p in enumerate(existing, start=1):
        print(f"  {i}) {p.name}")
    while True:
        raw = input(f"Which one? Enter a number (1-{len(existing)}): ").strip()
        try:
            choice = int(raw)
        except ValueError:
            print("  Please enter a number.")
            continue
        if 1 <= choice <= len(existing):
            return existing[choice - 1], True
        print(f"  Please enter a number between 1 and {len(existing)}.")


def create_csv(path):
    # utf-8-sig so Excel opens it with the right encoding when you double-click it
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f).writerow(CSV_HEADER)


def load_usernames_in_file(path):
    """Usernames already in THIS file only -- that's the only file we de-dup against."""
    if path.stat().st_size == 0:
        create_csv(path)
        return set()
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        next(reader, None)  # header
        return {row[0].strip() for row in reader if row and row[0].strip()}


def append_row(path, row):
    """Append one row and close the file right away, so progress is on disk
    after every creator. If the CSV is open in Excel, Windows locks it --
    wait for it to be closed instead of losing the row."""
    while True:
        try:
            with open(path, "a", newline="", encoding="utf-8") as f:
                csv.writer(f).writerow(row)
            return
        except PermissionError:
            print(f"  Can't write to {path.name} - is it open in Excel? Close it; retrying in 5s...")
            time.sleep(5)


def close_any_menu(driver):
    driver.execute_script("document.body.click();")
    time.sleep(0.2)


def copy_email_for_card(driver, card):
    try:
        contact_btn = card.find_element(By.XPATH, CONTACT_BTN_XPATH)
    except NoSuchElementException:
        return ""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", contact_btn)
    js_click(driver, contact_btn)
    try:
        copy_item = WebDriverWait(driver, 3).until(
            EC.element_to_be_clickable((By.XPATH, COPY_EMAIL_XPATH))
        )
    except TimeoutException:
        close_any_menu(driver)
        return ""  # this creator has no email on file -> only "Message on Instagram" shown
    pyperclip.copy("")  # clear first, so a failed copy shows up as blank, not a stale value
    real_click(driver, copy_item)
    time.sleep(0.3)
    email = pyperclip.paste().strip()
    close_any_menu(driver)
    return email


def ensure_grid_view(driver, timeout=20):
    """Make sure the normal card (grid) view is on -- Facebook remembers the
    last view you used, so if list view was left on, switch it back."""
    pair = driver.execute_script(VIEW_TOGGLE_JS)
    if not pair:
        raise RuntimeError("Couldn't find the grid/list view switch next to 'Sort by'.")
    grid_btn = pair[0]
    if grid_btn.get_attribute("aria-pressed") != "true":
        js_click(driver, grid_btn)
        print("List view was on - switched back to grid view.")
    WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.XPATH, CARD_XPATH)))
    time.sleep(1)
    print("Grid view ready - starting automation.")


def visible_cards(driver):
    """(card element, username) for every creator card currently in the page."""
    cards = driver.find_elements(By.XPATH, CARD_XPATH)
    names = driver.execute_script(CARD_USERNAMES_JS, CARD_XPATH)
    return list(zip(cards, names))


SCROLL_TO_BOTTOM_JS = """
    // The creator grid lives in its own scrolling panel, not the window
    // (the window itself doesn't scroll on this page), so find the nearest
    // scrollable ancestor of a card and scroll THAT to the bottom.
    const cards = document.evaluate(arguments[0], document, null,
        XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null);
    // arguments[1] = "up": scroll back up a couple of screens first (a nudge
    // that re-triggers Facebook's lazy loader when it's gotten stuck).
    let el = cards.snapshotLength ? cards.snapshotItem(cards.snapshotLength - 1) : null;
    let scroller = document.scrollingElement || document.documentElement;
    while (el && el !== document.body) {
        const s = getComputedStyle(el);
        if (/(auto|scroll)/.test(s.overflowY) && el.scrollHeight > el.clientHeight) {
            scroller = el;
            break;
        }
        el = el.parentElement;
    }
    if (arguments[1] === "up") {
        scroller.scrollTop = Math.max(0, scroller.scrollHeight - scroller.clientHeight * 3);
    } else if (arguments[1] === "top") {
        scroller.scrollTop = 0;
    } else {
        scroller.scrollTop = scroller.scrollHeight;
    }
"""

# How long to keep retrying when a scroll loads nothing before deciding we've
# truly hit the end of the list. Duplicates never stop the scroll -- only this.
SCROLL_WAIT_SECONDS = 15
END_OF_LIST_ATTEMPTS = 3  # tries 3 times (~15s each) before calling it the end of the list


def scroll_for_more(driver, dom_seen, timeout=SCROLL_WAIT_SECONDS, nudge=False):
    """Scroll the creator panel to the bottom and wait (up to `timeout`s) for
    a card we haven't seen yet. Returns True if one appeared."""
    if nudge:
        driver.execute_script(SCROLL_TO_BOTTOM_JS, CARD_XPATH, "up")
        time.sleep(1)
    driver.execute_script(SCROLL_TO_BOTTOM_JS, CARD_XPATH, "bottom")
    deadline = time.time() + timeout
    while time.time() < deadline:
        time.sleep(0.5)
        names = driver.execute_script(CARD_USERNAMES_JS, CARD_XPATH)
        if any(n and n not in dom_seen for n in names):
            time.sleep(0.5)  # let the rest of the batch render
            return True
    return False


def scrape_page(driver, out_path, existing_usernames, max_creators=None):
    results = []
    dom_seen = set()  # every username whose card we've encountered this run
    skipped_existing = 0
    stall_rounds = 0
    while True:
        new_cards = [(card, name) for card, name in visible_cards(driver) if name and name not in dom_seen]
        saved_before = len(results)
        for card, username in new_cards:
            if username in dom_seen:
                continue
            dom_seen.add(username)

            if username in existing_usernames:
                skipped_existing += 1
                continue  # already in this sheet

            try:
                email = copy_email_for_card(driver, card)
            except StaleElementReferenceException:
                email = ""
            results.append((username, email))
            append_row(out_path, [username, email])  # persist immediately, every single row
            print(f"  [{len(results)}] {username} -> {email or '(no email available)'}")
            if max_creators and len(results) >= max_creators:
                print(f"  (skipped {skipped_existing} already in this sheet)")
                return results

        if len(results) == saved_before and new_cards:
            print(f"  checked {len(dom_seen)} creators so far ({skipped_existing} already in this sheet) "
                  "- scrolling for more...")

        if scroll_for_more(driver, dom_seen, nudge=stall_rounds > 0):
            stall_rounds = 0
        else:
            stall_rounds += 1
            print(f"  ...nothing new loaded yet, retrying (attempt {stall_rounds}/{END_OF_LIST_ATTEMPTS})")
            if stall_rounds >= END_OF_LIST_ATTEMPTS:
                print("  Reached the end of the list.")
                break

    print(f"  (skipped {skipped_existing} already in this sheet)")
    return results


if __name__ == "__main__":
    # Running this file does the full filter sweep (your link, then every
    # Followers / Age / Gender option), same as running
    # facebook_creator_hub_filter_sweep.py -- this file just holds the shared
    # building blocks it uses.
    from facebook_creator_hub_filter_sweep import main
    main()
