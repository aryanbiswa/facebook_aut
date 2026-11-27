"""
Filter sweep for Meta's Creator Marketing Hub: copies creators (username +
email) from the link you paste, then works through the filter dropdowns on
the page, one checkbox at a time, to get past the ~400-results-per-search
limit.

ORDER
  1. Copies everything from your link as pasted. When the list stops loading
     it retries 3 times, then scrolls back up to the filters.
  2. Opens the Followers dropdown and leaves ONLY the first option ticked
     (Under 10K), copies that whole list; then back to the same dropdown,
     ticks only the next option, copies again ... through all of them.
     Then puts Followers back exactly how your link had it.
  3. Skips Interests (never touched).
  4. Same thing for Age (each age group on its own), then restores Age.
  5. Same thing for Gender (each gender on its own), then restores Gender.
  Countries, Interests, the keyword and "More filters" are never touched.

Everything goes into ONE sheet (new or old, you choose), and a username
already in that sheet -- from before, or from an earlier pass -- is skipped.

Uses the same login profile, grid (card) view, CSV format and email-copy
logic as facebook_creator_hub_export.py (it imports them from there).
"""

import re
import time

from selenium.common.exceptions import StaleElementReferenceException, TimeoutException

import facebook_creator_hub_export as hub

FILTERS_TO_SWEEP = ["Followers", "Age", "Gender"]  # in this order; Interests is skipped on purpose

# --- filter dropdown helpers -------------------------------------------------
# Each filter is a combobox (found through its "Followers"/"Age"/"Gender"
# label) that owns a multi-select listbox of role=option items. Ticking or
# unticking an option applies the filter immediately (no Apply button), and
# the list is redrawn each time, so everything is re-found before each click.

FIND_CONTROL_JS = """
    for (const lab of document.querySelectorAll('label[for]'))
        if (lab.innerText.trim() === arguments[0]) return document.getElementById(lab.getAttribute('for'));
    return null;
"""
OPTIONS_JS = """
    const lb = document.getElementById(arguments[0].getAttribute('aria-owns'));
    if (!lb) return null;
    return [...lb.querySelectorAll('[role="option"]')].map(o => {
        const ids = (o.getAttribute('aria-labelledby') || '').split(' ');
        const lab = ids.map(i => document.getElementById(i)).filter(Boolean).map(e => e.textContent).join(' ');
        return [(lab || o.textContent).replace(/\\s+/g, ' ').trim(), o.getAttribute('aria-selected') === 'true'];
    });
"""
OPTION_AT_JS = """
    const lb = document.getElementById(arguments[0].getAttribute('aria-owns'));
    return lb ? lb.querySelectorAll('[role="option"]')[arguments[1]] : null;
"""


def control(driver, name):
    return driver.execute_script(FIND_CONTROL_JS, name)


def open_menu(driver, name, timeout=15):
    deadline = time.time() + timeout
    while time.time() < deadline:
        c = control(driver, name)
        if c is not None:
            if c.get_attribute("aria-expanded") != "true":
                c.click()
                time.sleep(1)
            c = control(driver, name)
            if c is not None and driver.execute_script(OPTIONS_JS, c):
                return
        time.sleep(0.5)
    raise RuntimeError(f"Couldn't open the {name} dropdown")


def close_menu(driver, name, timeout=15):
    deadline = time.time() + timeout
    while time.time() < deadline:
        c = control(driver, name)
        if c is None or c.get_attribute("aria-expanded") != "true":
            return
        c.click()
        time.sleep(1)
    raise RuntimeError(f"Couldn't close the {name} dropdown")


def read_options(driver, name):
    """[(label, ticked?), ...] -- leaves the dropdown closed."""
    open_menu(driver, name)
    opts = driver.execute_script(OPTIONS_JS, control(driver, name))
    close_menu(driver, name)
    return [(label, bool(sel)) for label, sel in opts]


def set_option(driver, name, index, want):
    for _ in range(6):
        open_menu(driver, name)
        c = control(driver, name)
        if driver.execute_script(OPTIONS_JS, c)[index][1] == want:
            return
        try:
            driver.execute_script(OPTION_AT_JS, c, index).click()
        except StaleElementReferenceException:
            pass
        time.sleep(1.5)
    raise RuntimeError(f"Couldn't {'tick' if want else 'untick'} {name} option #{index + 1}")


def set_selection(driver, name, wanted):
    """Leave exactly the options in `wanted` (indexes) ticked. Ticks first,
    then unticks, so the filter is never left with nothing selected."""
    count = len(read_options(driver, name))
    for i in range(count):
        if i in wanted:
            set_option(driver, name, i, True)
    for i in range(count):
        if i not in wanted:
            set_option(driver, name, i, False)
    close_menu(driver, name)


# --- page state helpers -------------------------------------------------------

def results_signature(driver):
    text = driver.execute_script("return document.body.innerText")
    m = re.search(r"Approximately [\d.,]+K? creators", text)
    cards = hub.visible_cards(driver)
    return (m.group(0) if m else None, cards[0][1] if cards else None)


def wait_for_new_results(driver, before, timeout=20):
    """After a filter change, wait until the page shows different results
    (count or first creator changed), so we don't scrape the old list."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        time.sleep(1)
        if results_signature(driver) != before:
            break
    time.sleep(2)


def scroll_to_top(driver):
    driver.execute_script(hub.SCROLL_TO_BOTTOM_JS, hub.CARD_XPATH, "top")
    time.sleep(1)


# --- the sweep -----------------------------------------------------------------

def run_pass(driver, label, out_path, known, remaining, first=False):
    print(f"\n=== {label} ===")
    try:
        hub.wait_for_cards_ready(driver, timeout=180 if first else 45)
        hub.ensure_grid_view(driver)
    except (TimeoutException, RuntimeError):
        print("  No creators for this selection, moving on.")
        return 0
    results = hub.scrape_page(driver, out_path, known, max_creators=remaining)
    known.update(u for u, _ in results)  # later passes skip what this one saved
    print(f"  Pass done: {len(results)} new")
    return len(results)


def main():
    print("Creator Marketing Hub -> CSV filter sweep")
    print("=" * 50)
    max_creators = hub.ask_int("How many NEW creators do you want in total (across all passes)? ", min_value=1)
    start_url = input("Paste the Facebook Creator Marketing Hub search link, then press Enter: ").strip()
    out_path, is_existing = hub.choose_output_file()

    if is_existing:
        known = hub.load_usernames_in_file(out_path)
        print(f"Adding to {out_path.name} - {len(known)} creators already in it will be skipped.")
    else:
        hub.create_csv(out_path)
        known = set()
        print(f"Created {out_path}")

    driver = hub.build_driver()
    total = 0
    summary = []
    try:
        driver.get(start_url)
        n = run_pass(driver, "Your link as pasted", out_path, known, max_creators, first=True)
        total += n
        summary.append(("Your link as pasted", n))

        for name in FILTERS_TO_SWEEP:
            if total >= max_creators:
                break
            scroll_to_top(driver)
            options = read_options(driver, name)
            original = {i for i, (_, sel) in enumerate(options) if sel}
            print(f"\n##### {name}: {len(options)} options - {[l for l, _ in options]}")

            for i, (label, _) in enumerate(options):
                if total >= max_creators:
                    break
                scroll_to_top(driver)
                before = results_signature(driver)
                set_selection(driver, name, {i})
                wait_for_new_results(driver, before)
                pass_label = f"{name}: {label} (only)"
                n = run_pass(driver, pass_label, out_path, known, max_creators - total)
                total += n
                summary.append((pass_label, n))
                print(f"  Total new so far: {total}")

            # put this filter back the way the link had it before moving on
            scroll_to_top(driver)
            before = results_signature(driver)
            set_selection(driver, name, original)
            wait_for_new_results(driver, before)
            print(f"  {name} restored to your link's setting.")
    finally:
        driver.quit()

    print("\n" + "=" * 50)
    print("Summary (new creators per pass):")
    for label, n in summary:
        print(f"  {label:<34} {n}")
    print(f"\nDone. {total} new creators saved to {out_path}")


if __name__ == "__main__":
    main()
