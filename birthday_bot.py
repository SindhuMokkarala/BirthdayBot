import argparse
import platform
import time
import traceback
from datetime import datetime
import pandas as pd
import schedule

import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager


GROUP_NAME = "No money woo hoo🎉"     # Change this to your WhatsApp group name
EVENTS_FILE = "events.xlsx"  # first sheet: columns name, event_type, date
RUN_TIME = "13:38"               # Daily run time in 24h format
PROFILE_DIR = ".chrome-profile"  # Stores WhatsApp login session locally

# Optional: if WhatsApp changes again, set a stable XPath/CSS for your search <input> here (leave None to auto-detect).
SEARCH_INPUT_OVERRIDE = None  # e.g. '//div[@id="side"]//header//input'


def xpath_string_literal(value: str) -> str:
    """Embed arbitrary text in XPath (handles quotes and unicode)."""
    if "'" not in value:
        return f"'{value}'"
    parts = value.split("'")
    return "concat(" + ", ".join(f"'{p}', \"'\"" for p in parts[:-1]) + f", '{parts[-1]}')"


def _has_non_bmp(text: str) -> bool:
    """ChromeDriver send_keys only supports the Basic Multilingual Plane (no emoji)."""
    return any(ord(c) > 0xFFFF for c in text)


def type_text_unicode(driver, element, text: str) -> None:
    """Type text including emoji; falls back to send_keys when BMP-only."""
    if not text:
        return
    if not _has_non_bmp(text):
        element.send_keys(text)
        return

    tag = element.tag_name.lower()
    if tag in ("input", "textarea"):
        driver.execute_script(
            """
            const el = arguments[0];
            const val = arguments[1];
            const proto = el instanceof HTMLTextAreaElement
                ? HTMLTextAreaElement.prototype
                : HTMLInputElement.prototype;
            const desc = Object.getOwnPropertyDescriptor(proto, "value");
            if (desc && desc.set) {
                desc.set.call(el, val);
            } else {
                el.value = val;
            }
            el.dispatchEvent(new Event("input", { bubbles: true }));
            el.dispatchEvent(new Event("change", { bubbles: true }));
            """,
            element,
            text,
        )
        return

    element.click()
    time.sleep(0.12)
    try:
        driver.execute_cdp_cmd("Input.insertText", {"text": text})
    except Exception:
        driver.execute_script(
            """
            const el = arguments[0];
            const val = arguments[1];
            el.focus();
            document.execCommand("insertText", false, val);
            el.dispatchEvent(new InputEvent("input", { bubbles: true, data: val, inputType: "insertText" }));
            """,
            element,
            text,
        )


def _wait_first(driver, candidates, timeout=25):
    """Return first element that appears; candidates is a list of (By, locator)."""
    end = time.time() + timeout
    last = None
    while time.time() < end:
        for by, loc in candidates:
            try:
                el = driver.find_element(by, loc)
                if el.is_displayed():
                    return el
            except Exception as e:
                last = e
        time.sleep(0.25)
    raise TimeoutError(f"No matching element in {timeout}s; last error: {last}")


def _try_click_search_icon(driver):
    """Open the left-panel search field (many builds hide it until the lens is clicked)."""
    lens_candidates = [
        (By.XPATH, "//div[@id='side']//span[@data-icon='search']"),
        (By.XPATH, "//header//span[@data-icon='search']"),
        (By.XPATH, "//span[@data-icon='search']"),
        (By.XPATH, "//div[@role='button'][contains(@aria-label,'Search')]"),
        (By.XPATH, "//button[contains(@aria-label,'Search')]"),
    ]
    for by, loc in lens_candidates:
        try:
            el = driver.find_element(by, loc)
            if el.is_displayed():
                driver.execute_script("arguments[0].click();", el)
                time.sleep(0.7)
                return True
        except Exception:
            continue
    return False


def _find_search_box_in_side(driver):
    """Last resort: visible search <input> or top contenteditable under #side."""
    try:
        side = driver.find_element(By.ID, "side")
    except Exception:
        return None

    def _best_of(elements):
        best = None
        best_y = None
        for el in elements:
            try:
                if not el.is_displayed():
                    continue
                loc = el.location
                size = el.size
                if size.get("height", 0) < 8:
                    continue
                y = loc.get("y", 1e9)
                if best is None or y < best_y:
                    best, best_y = el, y
            except Exception:
                continue
        return best

    try:
        inputs = side.find_elements(
            By.XPATH,
            ".//input[not(@type) or @type='text' or @type='search' or @type='tel']",
        )
        hit = _best_of(inputs)
        if hit is not None:
            return hit
    except Exception:
        pass

    try:
        divs = side.find_elements(By.XPATH, ".//div[@contenteditable='true']")
        return _best_of(divs)
    except Exception:
        return None


def _clear_contenteditable(el):
    mod = Keys.COMMAND if platform.system() == "Darwin" else Keys.CONTROL
    el.click()
    time.sleep(0.15)
    el.send_keys(mod + "a")
    el.send_keys(Keys.BACKSPACE)


def _clear_search_field(el):
    """WhatsApp uses either a real <input> (new) or contenteditable (older)."""
    el.click()
    time.sleep(0.12)
    if el.tag_name.lower() == "input":
        try:
            el.clear()
        except Exception:
            mod = Keys.COMMAND if platform.system() == "Darwin" else Keys.CONTROL
            el.send_keys(mod + "a")
            el.send_keys(Keys.BACKSPACE)
    else:
        mod = Keys.COMMAND if platform.system() == "Darwin" else Keys.CONTROL
        el.send_keys(mod + "a")
        el.send_keys(Keys.BACKSPACE)


def build_driver():
    options = Options()
    options.binary_location = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
    options.add_argument("--start-maximized")
    options.add_argument("--user-data-dir=.chrome-profile")

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    return driver


def wait_for_whatsapp_login(driver, timeout=120):
    driver.get("https://web.whatsapp.com/")
    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.XPATH, "//div[@id='pane-side']"))
    )


def open_group_chat(driver, group_name):
    # Newer WhatsApp Web uses a real <input> in the left header; older builds use contenteditable.
    search_candidates = []
    if SEARCH_INPUT_OVERRIDE:
        search_candidates.append((By.XPATH, SEARCH_INPUT_OVERRIDE))
    search_candidates.extend(
        [
        (By.CSS_SELECTOR, "div#side header input"),
        (By.XPATH, "//div[@id='side']//header//input"),
        (By.XPATH, "//div[@id='side']//input[contains(@id,'_r_')]"),  # React id prefix; may change
        (
            By.XPATH,
            "//div[@id='side']//input[contains(translate(@aria-label,"
            "'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'search')]",
        ),
        (
            By.XPATH,
            "//div[@id='side']//input[contains(translate(@aria-label,"
            "'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'name or number')]",
        ),
        (By.CSS_SELECTOR, "div#side header div[contenteditable='true'][role='textbox']"),
        (
            By.XPATH,
            "//div[@id='side']//div[@contenteditable='true'][contains(translate(@aria-label,"
            "'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'search')]",
        ),
        (
            By.XPATH,
            "//div[@id='side']//div[@contenteditable='true'][contains(translate(@aria-label,"
            "'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'name or number')]",
        ),
        (By.XPATH, "//div[@id='side']//header//div[@contenteditable='true'][@role='textbox']"),
        (By.XPATH, "//header//div[@contenteditable='true'][@role='textbox']"),
        (By.XPATH, "//div[@id='side']//div[@contenteditable='true'][@role='textbox']"),
        (By.XPATH, "//div[@id='side']//div[@contenteditable='true'][@data-tab='3']"),
        (By.XPATH, "//div[@id='side']//div[@contenteditable='true'][@data-tab='2']"),
        (By.XPATH, "//div[@id='side']//div[@contenteditable='true'][@data-tab='1']"),
        # If the search input is not under #side in your build, these wider fallbacks may still find it:
        (By.XPATH, "//header//input"),
        (By.XPATH, "//input[contains(@id,'_r_')]"),
        ]
    )

    search_box = None
    try:
        search_box = _wait_first(driver, search_candidates, timeout=12)
    except TimeoutError:
        pass

    if search_box is None:
        _try_click_search_icon(driver)
        try:
            search_box = _wait_first(driver, search_candidates, timeout=22)
        except TimeoutError:
            search_box = _find_search_box_in_side(driver)

    if search_box is None:
        raise TimeoutError(
            "Could not find the WhatsApp Web search field. "
            "Try setting WhatsApp to English UI, or update selectors for your layout."
        )
    WebDriverWait(driver, 30).until(EC.element_to_be_clickable(search_box))
    _clear_search_field(search_box)
    type_text_unicode(driver, search_box, group_name)
    time.sleep(2.5)

    title_lit = xpath_string_literal(group_name)
    group_candidates = [
        (By.XPATH, f"//div[@role='row']//span[@title={title_lit}]"),
        (By.XPATH, f"//span[@title={title_lit}]"),
        (By.XPATH, f"//div[@role='listitem']//span[contains(@title, {title_lit})]"),
    ]
    group = _wait_first(driver, group_candidates, timeout=30)
    WebDriverWait(driver, 25).until(EC.element_to_be_clickable(group))
    group.click()
    time.sleep(1.0)


def get_message_box(driver):
    msg_candidates = [
        (By.XPATH, "//div[@id='main']//footer//div[@contenteditable='true'][@role='textbox']"),
        (By.XPATH, "//div[@id='main']//footer//div[@contenteditable='true'][@data-tab='10']"),
        (By.XPATH, "//div[@id='main']//footer//div[@contenteditable='true'][@data-tab='9']"),
        (By.XPATH, "//div[@id='main']//footer//div[@contenteditable='true'][@data-tab='11']"),
        (By.XPATH, "//footer//div[@contenteditable='true'][@role='textbox']"),
        (By.XPATH, "//footer//div[@contenteditable='true'][@data-tab='10']"),
    ]
    return _wait_first(driver, msg_candidates, timeout=45)


def send_message(driver, message):
    box = get_message_box(driver)
    box.click()
    type_text_unicode(driver, box, message)
    box.send_keys(Keys.ENTER)


def load_today_events(path):
    # pip install openpyxl — required for .xlsx
    df = pd.read_excel(path, engine="openpyxl", sheet_name=0)
    df.columns = df.columns.str.strip()
    df["date"] = pd.to_datetime(df["date"], dayfirst=True, errors="coerce")
    df = df.dropna(subset=["name", "date"])
    today = datetime.now()

    matches = df[
        (df["date"].dt.month == today.month) &
        (df["date"].dt.day == today.day)
    ].copy()

    return matches


def build_group_message(events_df):
    if events_df.empty:
        return None

    lines = ["🎉 Today's celebrations 🎉", ""]

    for _, row in events_df.iterrows():
        name = str(row["name"]).strip()
        event_type = str(row["event_type"]).strip().lower()

        if event_type == "birthday":
            lines.append(f"🎂 Happy Birthday, {name}!")
        elif event_type == "anniversary":
            lines.append(f"💐 Happy Anniversary, {name}!")
        else:
            lines.append(f"✨ Best wishes to {name} on {event_type}!")

    return "\n".join(lines)


def job():
    print(f"[{datetime.now()}] Checking events...")
    events = load_today_events(EVENTS_FILE)
    message = build_group_message(events)

    if not message:
        print("No birthdays or anniversaries today.")
        return

    driver = None
    try:
        driver = build_driver()
        wait_for_whatsapp_login(driver)
        open_group_chat(driver, GROUP_NAME)
        send_message(driver, message)
        print("Message sent successfully.")
    except Exception as e:
        print(f"Error: {e}")
        traceback.print_exc()
    finally:
        time.sleep(5)
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="WhatsApp Web birthday/anniversary bot (internal schedule or --once for cron/launchd)."
    )
    parser.add_argument(
        "--once",
        action="store_true",
        help="Run one check/send cycle and exit (use with cron, launchd, systemd timers).",
    )
    args = parser.parse_args()

    if args.once:
        job()
        raise SystemExit(0)

    print("Starting WhatsApp Birthday/Anniversary Bot...")
    print("First run will require WhatsApp QR login.")
    schedule.every().day.at(RUN_TIME).do(job)

    while True:
        schedule.run_pending()
        time.sleep(1)