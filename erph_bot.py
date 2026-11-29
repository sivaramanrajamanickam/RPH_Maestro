import json
import os
import random
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.request
from datetime import datetime, time as dtime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

import gsheet_sync

APP_URL = "https://www.appsheet.com/start/4b240be1-4ccd-4180-bc86-cdb4d57d6871"
EXCEL_FILE = "erph_data.xlsx"
LESSON_SHEET = "Lessons"
TIMETABLE_SHEET = "Timetable"
PROFILE_DIR = Path("profiles/erph_session").resolve()

# --- GitHub Actions / cloud settings ---------------------------------------
IS_CI = os.getenv("CI", "").lower() == "true"
AUTH_STATE = Path("auth.json")          # saved Google login (made by save_login.py)
ARTIFACT_DIR = Path("artifacts")        # failure screenshots, uploaded by the workflow
MY_TZ = ZoneInfo("Asia/Kuala_Lumpur")
# Optional AI matching (any provider with an OpenAI-compatible API). OFF unless AI_API_KEY, AI_MODEL
# and AI_BASE_URL are ALL provided from outside the code (GitHub secret/variables or environment).
# Text of the dropdown option a teacher picks later, e.g. "[Teacher to select]". Adjust to the exact wording.
PLACEHOLDER_RE = re.compile(r"teacher.*select|guru.*pilih|pilih.*guru", re.I)
STRONG_MATCH = 0.75   # word overlap that is trusted without asking AI
OK_MATCH = 0.50       # word overlap accepted when AI is unavailable
BOT_VERSION = "2026-11-29b"   # printed at the start of every run so you can tell which file is running
DEBUG_SCREENSHOTS = os.getenv("DEBUG_SCREENSHOTS", "").strip().lower() in ("1", "true", "yes")
MAX_FAIL_STREAK = 2   # stop the run after this many failed rows in a row (avoids piling up junk records)
SYNC_STALL_RESEND_MS = 30000   # if the unsynced count does not drop for this long, press Sync again


def _sync_wait_ms():
    try:
        return max(0, int(os.getenv("SYNC_WAIT_SECONDS") or 180)) * 1000
    except ValueError:
        return 180000


CI_EXTRA_SYNC_MS = _sync_wait_ms()      # max wait for sync before the browser closes on GitHub (nobody presses ENTER)

FIRST_RUN_LOGIN = False
DEBUG_MODE = False
HEADLESS = False

DEFAULT_TIMEOUT = 20000
NAV_TIMEOUT = 45000

STATUS_DONE = "DONE"
STATUS_FAILED = "FAILED"

TIMETABLE_REQUIRED_COLUMNS = [
    "SlotID",
    "Date",
    "Day",
    "StartTime",
    "EndTime",
    "Form",
    "ClassName",
    "SelectedLessonID",
]
TIMETABLE_STATUS_COLUMNS = ["Status", "ProcessedAt", "Message"]

LOGIN_REQUIRED_MESSAGE = (
    "Google login is required. Locally: set FIRST_RUN_LOGIN = True and run once. "
    "On GitHub: re-run save_login.py and update the AUTH_STATE_B64 secret."
)


def clean(value):
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("_x000D_", "\n")
    text = text.replace("\u00A0", " ")
    text = text.replace("\u200B", "")
    text = text.replace("\u200C", "")
    text = text.replace("\u200D", "")
    text = text.replace("\ufeff", "")
    return re.sub(r"\s+", " ", text).strip()


def clean_multiline(value):
    """Like clean(), but keeps line breaks and blank lines (for Objektif, Aktiviti PdPC, etc.)."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("_x000D_\n", "\n").replace("_x000D_", "\n")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    for invisible in ("\u200B", "\u200C", "\u200D", "\ufeff"):
        text = text.replace(invisible, "")
    lines = [re.sub(r"[ \t\u00A0]+", " ", line).strip() for line in text.split("\n")]
    text = "\n".join(lines)
    text = re.sub(r"\n{3,}", "\n\n", text)  # keep at most one blank line in a row
    return text.strip()


def log(message):
    print(message, flush=True)


def normalize_for_match(value):
    text = clean(value).casefold()
    replacements = {
        "&": " and ",
        "–": "-",
        "—": "-",
        "’": "'",
        "‘": "'",
        "“": '"',
        "”": '"',
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = re.sub(r"[^\w\s.]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_description_without_code(value):
    text = normalize_for_match(value)
    return re.sub(r"^\d+(?:\.\d+)+\s*", "", text).strip()


def extract_standard_code(value):
    match = re.search(r"\d+(?:\.\d+)+", clean(value))
    return match.group(0) if match else ""


def is_helper_option_text(value):
    text = normalize_for_match(value)
    if not text:
        return True
    return any(text.startswith(prefix) for prefix in (
        "use ", "add ", "create ", "search for ", "no match", "no matches"
    ))


def normalize_excel_date(value):
    if not clean(value):
        return ""
    for kwargs in ({"format": "mixed", "dayfirst": True}, {"dayfirst": True}):
        try:
            date_value = pd.to_datetime(value, errors="coerce", **kwargs)
            if pd.notna(date_value):
                return date_value.strftime("%Y-%m-%d")
        except Exception:
            pass
    return clean(value)


def visible_button_names(page, limit=25):
    """Names of the buttons currently on screen (for diagnosing a stuck step). Never raises."""
    names = []
    try:
        items = page.locator("button:visible, [role='button']:visible")
        for i in range(min(items.count(), 40)):
            item = items.nth(i)
            text = clean(item.inner_text(timeout=500) or item.get_attribute("aria-label") or "")
            if text:
                names.append(text[:40])
    except Exception:
        pass
    return names[:limit]


_STEP = {"n": 0}


def debug_step(page, name):
    """Numbered screenshot of the current screen. Only when debug is on, so normal runs keep exact timing."""
    if not DEBUG_SCREENSHOTS:
        return
    _STEP["n"] += 1
    save_screenshot(page, f"step_{_STEP['n']:02d}_{name}")


def page_header(page):
    """First few lines of text on screen (the app's title bar etc.), for the log. Never raises."""
    try:
        text = page.locator("body").inner_text(timeout=2000)
        lines = [clean(line) for line in text.split("\n") if clean(line)]
        return " | ".join(lines[:6])[:160]
    except Exception:
        return "?"


def read_sync_status(page):
    """Read AppSheet's own 'Sync status' panel, e.g. {'unsynced': 1, 'last': '9 minutes ago'}.
    When nothing is waiting, AppSheet shows 'Sync complete' and NO 'Unsynced changes' line: that means 0.
    While it is busy ('Syncing...') there is no count either, so None is returned and the caller keeps waiting."""
    try:
        text = page.locator("body").inner_text(timeout=3000)
    except Exception:
        return None
    last = re.search(r"Last sync:\s*([^\n]+)", text)
    last = last.group(1).strip() if last else "?"
    unsynced = re.search(r"Unsynced changes:\s*(\d+)", text)
    if unsynced:
        return {"unsynced": int(unsynced.group(1)), "last": last}
    if re.search(r"Sync complete", text, re.I):
        return {"unsynced": 0, "last": last}
    if re.search(r"Syncing", text, re.I):
        # AppSheet is busy right now and shows no count. This is NOT 'panel closed': do not press Sync again.
        return {"unsynced": None, "busy": True, "last": last}
    return None


def sync_panel_snapshot(page):
    """A few lines of the Sync status panel text, for the log when the status cannot be read. Never raises."""
    try:
        text = page.locator("body").inner_text(timeout=2000)
        lines = [clean(line) for line in text.split("\n") if clean(line)]
        if "Sync status" in lines:
            start = lines.index("Sync status")
            return " | ".join(lines[start:start + 6])[:200]
        return "panel not open; page starts: " + " | ".join(lines[:4])[:150]
    except Exception:
        return "?"


def sync_status_now(page):
    status = read_sync_status(page)
    if status is None and try_sync_now(page):  # panel closed: open it again and re-read
        pause(page, 1500)
        status = read_sync_status(page)
    return status


def wait_for_sync(page, max_ms):
    """Wait until AppSheet reports 0 unsynced changes (or max_ms passes). Replaces a blind final wait.
    While AppSheet says 'Syncing...' the bot only waits (pressing Sync again could restart or close it).
    If the unsynced count does not drop for SYNC_STALL_RESEND_MS and AppSheet is NOT busy, press Sync again.
    Returns True only when the count reached 0."""
    status = sync_status_now(page)
    log(f"Sync status: {status}")
    waited = 0
    last_count = status.get("unsynced") if status else None
    stalled_ms = 0
    next_report_ms = 30000
    while waited < max_ms:
        if status is not None and status.get("unsynced") == 0:
            log("All changes are synced.")
            return True
        step = min(5000, max_ms - waited)
        pause(page, step)
        waited += step
        status = sync_status_now(page)
        count = status.get("unsynced") if status else None
        busy = bool(status and status.get("busy"))
        if busy:
            stalled_ms = 0                      # AppSheet is working: just wait
        elif count is not None and count == last_count:
            stalled_ms += step
            if stalled_ms >= SYNC_STALL_RESEND_MS:
                log(f"Sync made no progress for {stalled_ms // 1000}s ({status}); pressing Sync again.")
                try_sync_now(page)
                stalled_ms = 0
        else:
            stalled_ms = 0
        if count is not None:
            last_count = count
        if waited >= next_report_ms:            # progress line every 30s, so the log shows what AppSheet says
            next_report_ms += 30000
            log(f"  ...still waiting ({waited // 1000}s): {status if status is not None else sync_panel_snapshot(page)}")
    log(f"Sync status after waiting {waited // 1000}s: {status}")
    if status is None:
        log(f"Last Sync panel text: {sync_panel_snapshot(page)}")
    unsynced_now = status.get("unsynced") if status else None
    if unsynced_now:
        log(f"WARNING: {unsynced_now} change(s) were still not synced when the run ended.")
    return unsynced_now == 0


def try_sync_now(page):
    """Best effort: press AppSheet's own Sync button if one is visible. Harmless if there is none."""
    try:
        button = page.get_by_role("button", name=re.compile(r"^\s*sync\b", re.I)).first
        if button.count() and button.is_visible():
            click_fast(button)
            log("Pressed Sync")
            return True
    except Exception:
        pass
    return False


def close_sync_panel(page):
    """AppSheet's 'Sync status' bottom sheet stays open after Sync is pressed and greys out / blocks the
    page behind it. Close it (Escape first, then a click on the grey area). Never raises."""
    try:
        sheet = page.get_by_text("Sync status", exact=True).first
        if not (sheet.count() and sheet.is_visible()):
            return
        page.keyboard.press("Escape")
        pause(page, 400)
        if sheet.is_visible():
            page.mouse.click(60, 200)   # the grey area outside the sheet
            pause(page, 400)
    except Exception:
        pass


def save_screenshot(page, name):
    try:
        ARTIFACT_DIR.mkdir(exist_ok=True)
        safe = re.sub(r"[^\w.-]", "_", name)
        page.screenshot(path=str(ARTIFACT_DIR / f"{safe}.png"), full_page=True)
    except Exception:
        pass


def now_seconds():
    return time.monotonic()


def pause(page, milliseconds):
    page.wait_for_timeout(milliseconds)


def ensure_timetable_status_columns():
    workbook = load_workbook(EXCEL_FILE)
    if TIMETABLE_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Sheet {TIMETABLE_SHEET!r} was not found in {EXCEL_FILE}.")
    worksheet = workbook[TIMETABLE_SHEET]
    headers = [clean(cell.value) for cell in worksheet[1]]
    existing = set(headers)
    changed = False
    for column in TIMETABLE_STATUS_COLUMNS:
        if column not in existing:
            worksheet.cell(row=1, column=worksheet.max_column + 1, value=column)
            changed = True
    if changed:
        workbook.save(EXCEL_FILE)
        log("Added Status, ProcessedAt, and/or Message columns to Timetable.")


def get_timetable_header_map(workbook):
    worksheet = workbook[TIMETABLE_SHEET]
    return {
        clean(cell.value): index + 1
        for index, cell in enumerate(worksheet[1])
        if clean(cell.value)
    }


def update_timetable_status(slot_id, status, message=""):
    slot_id = clean(slot_id)
    if not slot_id:
        return
    workbook = load_workbook(EXCEL_FILE)
    if TIMETABLE_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Sheet {TIMETABLE_SHEET!r} was not found in {EXCEL_FILE}.")
    worksheet = workbook[TIMETABLE_SHEET]
    header_map = get_timetable_header_map(workbook)
    missing = [column for column in ["SlotID", *TIMETABLE_STATUS_COLUMNS] if column not in header_map]
    if missing:
        raise RuntimeError(f"Missing Timetable columns: {', '.join(missing)}")
    row_number = None
    for row in range(2, worksheet.max_row + 1):
        if clean(worksheet.cell(row=row, column=header_map["SlotID"]).value) == slot_id:
            row_number = row
            break
    if row_number is None:
        raise RuntimeError(f"SlotID {slot_id!r} was not found in Timetable.")
    worksheet.cell(row=row_number, column=header_map["Status"], value=status)
    processed_at = datetime.now(MY_TZ).strftime("%Y-%m-%d %H:%M:%S")
    worksheet.cell(row=row_number, column=header_map["ProcessedAt"], value=processed_at)
    worksheet.cell(row=row_number, column=header_map["Message"], value=clean(message)[:500])
    workbook.save(EXCEL_FILE)
    if gsheet_sync.enabled():
        try:
            gsheet_sync.push_status(slot_id, status, processed_at, clean(message)[:500])
        except Exception as error:
            log(f"WARNING: could not write status to Google Sheet: {error}")
    log(f"Timetable updated: SlotID={slot_id}, Status={status}")


def load_jobs():
    if gsheet_sync.enabled():
        gsheet_sync.pull(EXCEL_FILE, LESSON_SHEET, TIMETABLE_SHEET, TIMETABLE_STATUS_COLUMNS)
    ensure_timetable_status_columns()
    lessons = pd.read_excel(EXCEL_FILE, sheet_name=LESSON_SHEET)
    timetable = pd.read_excel(EXCEL_FILE, sheet_name=TIMETABLE_SHEET)
    lessons.columns = [clean(column) for column in lessons.columns]
    timetable.columns = [clean(column) for column in timetable.columns]

    if lessons.empty:
        raise RuntimeError("The Lessons sheet is empty.")
    if timetable.empty:
        raise RuntimeError("The Timetable sheet is empty.")
    if "LessonID" not in lessons.columns:
        raise RuntimeError("The Lessons sheet must contain a LessonID column.")

    missing_columns = [column for column in TIMETABLE_REQUIRED_COLUMNS if column not in timetable.columns]
    if missing_columns:
        raise RuntimeError(f"The Timetable sheet is missing: {', '.join(missing_columns)}")

    for column in TIMETABLE_STATUS_COLUMNS:
        if column not in timetable.columns:
            timetable[column] = ""
    timetable = timetable.copy()
    timetable["Date"] = timetable["Date"].apply(normalize_excel_date)

    lesson_map = {
        clean(row.get("LessonID")): row.copy()
        for _, row in lessons.iterrows()
        if clean(row.get("LessonID"))
    }

    jobs = []
    for _, row in timetable.iterrows():
        slot = row.copy()
        slot_id = clean(slot.get("SlotID"))
        lesson_id = clean(slot.get("SelectedLessonID"))
        status = clean(slot.get("Status")).upper()
        if status == STATUS_DONE:
            log(f"Skipping DONE SlotID={slot_id}")
            continue
        if not lesson_id:
            log(f"Skipping SlotID={slot_id}: SelectedLessonID is blank")
            continue
        lesson = lesson_map.get(lesson_id)
        if lesson is None:
            message = f"LessonID {lesson_id!r} was not found in Lessons."
            log(f"Skipping SlotID={slot_id}: {message}")
            update_timetable_status(slot_id, STATUS_FAILED, message)
            continue
        jobs.append((slot.copy(), lesson.copy()))

    if not jobs:
        log("No pending timetable rows were found. Nothing to do.")
    return jobs


def set_timeouts(page):
    page.set_default_timeout(DEFAULT_TIMEOUT)
    page.set_default_navigation_timeout(NAV_TIMEOUT)


def launch_context(playwright):
    if IS_CI:
        if not AUTH_STATE.exists():
            raise RuntimeError("auth.json is missing. Add the AUTH_STATE_B64 secret (see README).")
        browser = playwright.chromium.launch(
            channel="chrome",
            headless=HEADLESS,  # runs headed inside xvfb in the workflow
            args=["--no-first-run", "--disable-blink-features=AutomationControlled"],
        )
        return browser.new_context(
            storage_state=str(AUTH_STATE),
            viewport={"width": 1440, "height": 900},
            locale="en-MY",
            timezone_id="Asia/Kuala_Lumpur",
        )
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    return playwright.chromium.launch_persistent_context(
        user_data_dir=str(PROFILE_DIR),
        channel="chrome",
        headless=HEADLESS,
        viewport={"width": 1440, "height": 900},
        args=[
            "--start-maximized",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-blink-features=AutomationControlled",
        ],
    )


def get_working_page(context):
    if context.pages:
        page = context.pages[0]
        page.bring_to_front()
        return page
    page = context.new_page()
    page.bring_to_front()
    return page


def get_popup(page):
    candidates = [
        page.locator("[role='dialog']:visible").last,
        page.locator("[data-testid='list-select-popup']:visible").last,
    ]
    for candidate in candidates:
        try:
            if candidate.count() and candidate.is_visible():
                return candidate
        except Exception:
            pass
    return None


def close_popup(page):
    try:
        page.keyboard.press("Escape")
        pause(page, 150)
    except Exception:
        pass


def wait_for_any_loading_to_finish(page, timeout=8000):
    selectors = [
        ".loading:visible",
        ".loader:visible",
        ".spinner:visible",
        "[role='progressbar']:visible",
        "[data-testid*='loading']:visible",
        "[data-testid*='spinner']:visible",
        ".appsheet-loading:visible",
        ".appsheet-spinner:visible",
    ]
    deadline = now_seconds() + timeout / 1000
    while now_seconds() < deadline:
        if not any(page.locator(selector).count() for selector in selectors):
            return
        pause(page, 200)


WEEK_FIELD_TESTIDS = ("MINGGU-list-select", "ID MINGGU-list-select")


def week_form_open(page):
    """True while a form that has the MINGGU (week) selector is on screen."""
    for testid in WEEK_FIELD_TESTIDS:
        field = page.get_by_test_id(testid).first
        try:
            if field.count() and field.is_visible():
                return True
        except Exception:
            pass
    return False


def wait_for_create_rph_form(page, timeout=15000):
    deadline = now_seconds() + timeout / 1000
    while now_seconds() < deadline:
        if week_form_open(page):
            return True
        pause(page, 250)
    return False


def wait_for_week_form_closed(page, timeout=10000):
    deadline = now_seconds() + timeout / 1000
    while now_seconds() < deadline:
        if not week_form_open(page):
            return True
        pause(page, 300)
    return False


def cancel_open_form(page):
    """Press Cancel on the form that is open (used if a save is refused, e.g. the week already exists)."""
    try:
        button = page.get_by_role("button", name="Cancel", exact=True).first
        if button.count() and button.is_visible():
            click_fast(button)
            pause(page, 800)
            return True
    except Exception:
        pass
    return False


def wait_after_save(page):
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    wait_for_any_loading_to_finish(page, timeout=8000)
    pause(page, 800)


def scroll_to(locator):
    locator.scroll_into_view_if_needed(timeout=4000)


def click_fast(locator, timeout=5000):
    scroll_to(locator)
    try:
        locator.click(timeout=timeout)
    except Exception:
        locator.click(timeout=timeout, force=True)


def click_my_erph(page):
    card = page.get_by_test_id("div-with-input-handling").filter(
        has=page.get_by_text("MY eRPH", exact=True), visible=True
    ).first
    card.wait_for(state="visible", timeout=15000)
    click_fast(card)
    pause(page, 1200)
    log("Opened MY eRPH")


def click_teacher(page):
    teacher_name = "SIVARAMAN A/L P RAJAMANICKAM"
    card = page.get_by_test_id("div-with-input-handling").filter(
        has=page.get_by_text(teacher_name, exact=True), visible=True
    ).first
    card.wait_for(state="visible", timeout=15000)
    click_fast(card)
    pause(page, 1500)
    log("Opened teacher profile")


def go_to_teacher_page(page):
    """Reload the app and open MY eRPH -> teacher profile (the screen that lists the weeks and has 'Add')."""
    page.goto(APP_URL, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    if "accounts.google.com" in page.url.lower():
        save_screenshot(page, "login_required")
        raise RuntimeError(LOGIN_REQUIRED_MESSAGE)
    click_my_erph(page)
    click_teacher(page)


def click_add(page):
    """Press 'Add' on the teacher page. The teacher page is a long list (blank rows first, the M-weeks at
    the very bottom), so the Add button may only be on screen after scrolling. Try as-is, then the bottom,
    then the top."""
    button = page.get_by_role("button", name="Add", exact=True).first
    already_visible = False
    try:
        already_visible = button.count() > 0 and button.is_visible()
    except Exception:
        pass
    if not already_visible:
        for mode, wait_ms in (("bottom", 9000), ("top", 6000)):
            scroll_lists(page, mode)
            pause(page, 600)
            try:
                button.wait_for(state="visible", timeout=wait_ms)
                break
            except PlaywrightTimeoutError:
                continue
        else:
            save_screenshot(page, "add_button_missing")
            raise RuntimeError(
                f"The Add button was not found on the teacher page. Buttons on screen: {visible_button_names(page)}"
            )
    click_fast(button)
    if not wait_for_create_rph_form(page, timeout=15000):
        raise RuntimeError("Create RPH form did not appear after clicking Add.")
    log("Opened Create RPH form")


def fill_textbox(page, label, value, multiline=False):
    value = clean_multiline(value) if multiline else clean(value)
    if not value:
        return
    box = page.get_by_role("textbox", name=label).first
    box.wait_for(state="visible", timeout=10000)
    scroll_to(box)
    box.fill(value, timeout=6000)
    log(f"Filled {label}")


def collect_visible_option_buttons(root):
    items = []
    buttons = root.locator("button:visible, [role='button']:visible")
    for index in range(buttons.count()):
        try:
            button = buttons.nth(index)
            raw = clean(button.inner_text())
            if not raw or is_helper_option_text(raw):
                continue
            items.append({
                "button": button,
                "raw": raw,
                "norm": normalize_for_match(raw),
                "code": extract_standard_code(raw),
                "desc": normalize_description_without_code(raw),
            })
        except Exception:
            pass
    return items


def get_popup_search(root):
    candidates = [
        root.locator("input:visible").first,
        root.get_by_role("textbox").first,
    ]
    for search in candidates:
        try:
            if search.count() and search.is_visible():
                return search
        except Exception:
            pass
    return None


def search_popup(page, root, search_term, settle_ms=600):
    search = get_popup_search(root)
    if search is None:
        return False
    search.click(timeout=2500)
    search.fill(search_term, timeout=2500)
    pause(page, settle_ms)
    return True


def token_score(expected, actual):
    expected_tokens = set(normalize_for_match(expected).split())
    actual_tokens = set(normalize_for_match(actual).split())
    if not expected_tokens:
        return 0.0
    return len(expected_tokens & actual_tokens) / len(expected_tokens)


def choose_matching_option(root, expected_value, field_name, min_fuzzy=0.70):
    expected_raw = clean(expected_value)
    expected_norm = normalize_for_match(expected_raw)
    expected_code = extract_standard_code(expected_raw)
    options = collect_visible_option_buttons(root)

    if expected_code:
        for item in options:
            if item["code"] == expected_code or item["raw"] == expected_code:
                click_fast(item["button"], timeout=4000)
                log(f"{field_name}: selected code {item['raw']!r}")
                return True

    for item in options:
        if item["norm"] == expected_norm:
            click_fast(item["button"], timeout=4000)
            log(f"{field_name}: selected exact {item['raw']!r}")
            return True

    for item in options:
        if expected_norm and (expected_norm in item["norm"] or item["norm"] in expected_norm):
            click_fast(item["button"], timeout=4000)
            log(f"{field_name}: selected contains match {item['raw']!r}")
            return True

    best = None
    best_score = 0.0
    for item in options:
        score = token_score(expected_raw, item["desc"] or item["norm"])
        if score > best_score:
            best, best_score = item, score
    if best and best_score >= min_fuzzy:
        click_fast(best["button"], timeout=4000)
        log(f"{field_name}: selected fuzzy match {best['raw']!r} ({best_score:.2f})")
        return True
    return False


def select_list_option(page, testid, value, must_confirm=False, allow_search=True):
    value = clean(value)
    if not value:
        return True

    close_popup(page)
    opener = page.get_by_test_id(testid).first
    opener.wait_for(state="visible", timeout=10000)
    click_fast(opener)
    pause(page, 400)
    popup = get_popup(page)
    root = popup if popup else page

    if choose_matching_option(root, value, testid):
        pause(page, 350)
        close_popup(page)
        return True

    if allow_search and search_popup(page, root, extract_standard_code(value) or value):
        popup = get_popup(page)
        root = popup if popup else page
        if choose_matching_option(root, value, testid):
            pause(page, 350)
            close_popup(page)
            return True

    visible_options = [item["raw"] for item in collect_visible_option_buttons(root)]
    close_popup(page)
    raise RuntimeError(
        f"Could not select {value!r} for {testid}. Visible options: {visible_options!r}"
    )


def is_english_subject(value):
    return "english" in normalize_for_match(value)


def is_ppki_english_option(value):
    normalized = normalize_for_match(value)
    return "english" in normalized and "ppki" in normalized


def select_english_subject(page):
    """Fast, safe subject selection: search ENG and never choose English PPKI."""
    testid = "Subjek-list-select"
    close_popup(page)
    opener = page.get_by_test_id(testid).first
    opener.wait_for(state="visible", timeout=10000)
    click_fast(opener)
    pause(page, 350)

    popup = get_popup(page)
    root = popup if popup else page
    if not search_popup(page, root, "ENG", settle_ms=700):
        close_popup(page)
        raise RuntimeError("The Subjek popup search box was not found.")

    popup = get_popup(page)
    root = popup if popup else page
    options = collect_visible_option_buttons(root)

    # Only select a general English option. English PPKI is permanently excluded.
    exact = [item for item in options if item["norm"] == "english"]
    starts_with = [
        item for item in options
        if item["norm"].startswith("english") and not is_ppki_english_option(item["raw"])
    ]
    contains = [
        item for item in options
        if "english" in item["norm"] and not is_ppki_english_option(item["raw"])
    ]

    for choices, rule in ((exact, "exact English"), (starts_with, "English non-PPKI"), (contains, "first English non-PPKI")):
        if choices:
            chosen = choices[0]
            click_fast(chosen["button"], timeout=4000)
            pause(page, 500)
            close_popup(page)
            log(f"Subject selected ({rule}): {chosen['raw']!r}")
            return True

    visible_options = [item["raw"] for item in options]
    close_popup(page)
    raise RuntimeError(
        "No safe English subject was found after searching 'ENG'. "
        f"Visible filtered results: {visible_options!r}"
    )


def select_subject(page, subject_value):
    subject_value = clean(subject_value)
    if is_english_subject(subject_value):
        return select_english_subject(page)
    return select_list_option(page, "Subjek-list-select", subject_value, allow_search=True)


def skill_group_from_sk(value):
    raw = clean(value)
    lead = re.match(r"\s*(\d+)", raw)
    if lead:
        return {
            "1": "listening",
            "2": "speaking",
            "3": "reading",
            "4": "writing",
            "5": "literature",
        }.get(lead.group(1))
    text = normalize_for_match(raw)
    if "listening" in text:
        return "listening"
    if "speaking" in text or "communicate" in text:
        return "speaking"
    if "reading" in text:
        return "reading"
    if "writing" in text or "print and digital media" in text:
        return "writing"
    if "literature" in text:
        return "literature"
    return None


def choose_topic_based_on_sk(root, sk_value):
    group = skill_group_from_sk(sk_value)
    priorities = {
        "listening": ["listening skills", "1 0", "1 1", "1 2", "1 3"],
        "speaking": ["speaking skills", "2 0", "2 1", "2 2", "2 3", "2 4"],
        "reading": ["reading skills", "3 0", "3 1", "3 2"],
        "writing": ["writing skills", "4 0", "4 1", "4 2"],
        "literature": ["literature in action", "5 0", "5 1", "5 2", "5 3"],
    }
    for needle in priorities.get(group, []):
        for item in collect_visible_option_buttons(root):
            if needle in item["norm"]:
                click_fast(item["button"], timeout=4000)
                log(f"Topic selected by SK fallback: {item['raw']!r}")
                return True
    return False


def select_topic_with_sk_fallback(page, topic_value, sk_value):
    topic_value = clean(topic_value)
    testid = "Tema/Bidang/Tajuk-list-select"
    close_popup(page)
    opener = page.get_by_test_id(testid).first
    opener.wait_for(state="visible", timeout=10000)
    click_fast(opener)
    pause(page, 400)
    popup = get_popup(page)
    root = popup if popup else page

    if topic_value and choose_matching_option(root, topic_value, testid, min_fuzzy=0.60):
        close_popup(page)
        return True
    if topic_value and search_popup(page, root, extract_standard_code(topic_value) or topic_value):
        popup = get_popup(page)
        root = popup if popup else page
        if choose_matching_option(root, topic_value, testid, min_fuzzy=0.60):
            close_popup(page)
            return True
    if choose_topic_based_on_sk(root, sk_value):
        close_popup(page)
        return True
    visible = [item["raw"] for item in collect_visible_option_buttons(root)][:40]
    save_screenshot(page, "topic_failed")
    close_popup(page)
    raise RuntimeError(f"Could not select topic {topic_value!r}. Visible options: {visible!r}")


def select_sp(page, value, testid, field_name):
    value = clean(value)
    if not value:
        return True
    return select_list_option(page, testid, value, must_confirm=False, allow_search=True)


def parse_time(value):
    """Any time value -> (hour, minute) in 24h, or None.
    Accepts text (7.40, 7:40, 07:40, 1.20, 1:20pm), Excel/pandas time or datetime cells, and numbers
    (7.4 = a time typed as 7.40 into a number cell; 0.3194 = a real time value as a fraction of a day).
    School times without am/pm: hours 1-6 are afternoon (1.20 = 13:20)."""
    if isinstance(value, (datetime, dtime)):      # pandas Timestamp is a datetime
        hour, minute, suffix = value.hour, value.minute, None
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        if value != value:                          # NaN
            return None
        if value >= 1:                              # typed 7.40 -> stored 7.4 (hours.minutes)
            hour = int(value + 1e-9)
            minute = int(round((value - hour) * 100))
        else:                                       # real time value (fraction of a day)
            hour, minute = divmod(int(round(value * 1440)), 60)
        suffix = None
    else:
        match = re.search(r"(\d{1,2})[:.](\d{2})\s*(am|pm)?", clean(value).lower())
        if not match:
            return None
        hour, minute, suffix = int(match.group(1)), int(match.group(2)), match.group(3)
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        return None
    if suffix == "pm" and hour != 12:
        hour += 12
    elif suffix == "am" and hour == 12:
        hour = 0
    elif suffix is None and 1 <= hour <= 6:
        hour += 12
    return hour, minute


def select_time_option(page, testid, time_value, start_time_value=None):
    requested = parse_time(time_value)
    if requested is None:
        return select_list_option(page, testid, time_value, allow_search=True)
    requested_minutes = requested[0] * 60 + requested[1]
    start = parse_time(start_time_value) if start_time_value is not None else None
    start_minutes = start[0] * 60 + start[1] if start else None

    close_popup(page)
    opener = page.get_by_test_id(testid).first
    opener.wait_for(state="visible", timeout=10000)
    click_fast(opener)
    pause(page, 400)
    popup = get_popup(page)
    root = popup if popup else page

    candidates = []
    for item in collect_visible_option_buttons(root):
        parsed = parse_time(item["raw"])
        if parsed is None:
            continue
        minutes = parsed[0] * 60 + parsed[1]
        if minutes == requested_minutes and (start_minutes is None or minutes > start_minutes):
            candidates.append(item)
    if candidates:
        click_fast(candidates[0]["button"], timeout=4000)
        pause(page, 300)
        close_popup(page)
        log(f"{testid}: selected {candidates[0]['raw']!r}")
        return True

    # Never guess a time with a text match ("7.40" would also match "17.40"): fail the row with a clear message.
    shown = [item["raw"] for item in collect_visible_option_buttons(root)][:30]
    close_popup(page)
    raise RuntimeError(
        f"{testid}: no option equals {time_value!r} ({requested[0]:02d}:{requested[1]:02d}). Visible: {shown!r}"
    )


# ---------------------------------------------------------------------------
# Week list handling.
# The "week" is the ACADEMIC week written in the Lessons sheet (e.g. M12). It has nothing to do with the
# calendar date in the Timetable, so any date can be filed under any academic week.
# The teacher page lists every week and only draws the rows near the visible part. The list is sorted with
# BLANK rows first, so the M-weeks sit at the very bottom: the list must be scrolled (bottom first) before
# a week such as M43 or M12 can be found and clicked.
# ---------------------------------------------------------------------------
BUTTON_SELECTOR = "button:visible, [role='button']:visible"
ANY_WEEK_RE = re.compile(r"^\s*M\d+(?!\w)", re.I)

_SCROLL_JS = """
(mode) => {
  let moved = 0;
  for (const el of document.querySelectorAll('*')) {
    if (el.scrollHeight <= el.clientHeight + 20) continue;
    const overflow = getComputedStyle(el).overflowY;
    if (overflow !== 'auto' && overflow !== 'scroll') continue;
    const box = el.getBoundingClientRect();
    if (box.width < 50 || box.height < 50) continue;
    const before = el.scrollTop;
    el.scrollTop = mode === 'top' ? 0 : mode === 'bottom' ? el.scrollHeight : before + Math.max(300, el.clientHeight * 0.8);
    if (el.scrollTop !== before) moved++;
  }
  return moved;
}
"""


def normalize_week(value):
    """The app names weeks M1, M2 ... M41. Accept '12', '12.0', 'M12', 'm 12', 'Week 12' and return 'M12'."""
    text = clean(value)
    if not text:
        return ""
    match = re.fullmatch(r"(?:m|minggu|week|wk)?\s*0*(\d+)(?:\.0+)?", text, flags=re.I)
    if match:
        return f"M{int(match.group(1))}"
    return text


def week_pattern(week_value):
    """Matches a week button whose text STARTS with this week. 'M12' never matches 'M120' or 'M1'."""
    number = re.fullmatch(r"M(\d+)", normalize_week(week_value), flags=re.I)
    core = rf"M?{number.group(1)}" if number else re.escape(normalize_week(week_value))
    return re.compile(rf"^\s*{core}(?!\w)", re.I)


def week_buttons(page, pattern):
    return page.locator(BUTTON_SELECTOR).filter(has_text=pattern)


FORWARD_RE = re.compile(r"arrow|next|continue|open", re.I)   # exactly what the original bot pressed after saving
# Never press the 'Open File (LINK)' buttons inside the list, nor the MINGGU column header (that one only sorts).
SKIP_EXPAND_RE = re.compile(r"open file|^\s*MINGGU", re.I)


def expand_week_list(page):
    """The weeks list can stay hidden until an 'arrow' button is pressed. This is the same click the
    original bot made after saving (first button matching arrow|next|continue|open), except that the
    'Open File (LINK)' buttons and the MINGGU column header (a sort toggle) are never chosen."""
    try:
        button = page.get_by_role("button", name=FORWARD_RE).filter(has_not_text=SKIP_EXPAND_RE).first
        if button.count() and button.is_visible():
            label = clean(button.inner_text(timeout=1000) or button.get_attribute("aria-label") or "")
            click_fast(button)
            pause(page, 1200)
            log(f"Pressed {label!r} to show the week list")
            return True
    except Exception as error:
        log(f"Could not press the week-list arrow: {error}")
    return False


def week_names_summary(page):
    """How many week buttons exist in the page and which ones (for the log). Never raises."""
    try:
        texts = [clean(t)[:6] for t in week_buttons(page, ANY_WEEK_RE).all_inner_texts()]
    except Exception:
        texts = []
    if not texts:
        return "no week buttons in the page"
    return f"{len(texts)} week buttons in the page, from {texts[0]!r} to {texts[-1]!r}: {texts[:60]}"


def wait_for_week_list(page, timeout=12000):
    """Wait until at least one week button shows. The M-weeks are at the very bottom of the list, so the
    list is scrolled to the bottom early. If it is still empty after a moment, press the 'arrow' once
    (never the MINGGU header), and later press Sync once (then close its panel, which would otherwise
    cover the page)."""
    start = now_seconds()
    deadline = start + timeout / 1000
    scrolled = False
    tried_expand = False
    synced = False
    while now_seconds() < deadline:
        try:
            if week_buttons(page, ANY_WEEK_RE).count():
                return True
        except Exception:
            pass
        elapsed = now_seconds() - start
        if not scrolled and elapsed > 1.0:
            scrolled = True
            scroll_lists(page, "bottom")
            pause(page, 700)
            continue
        if not tried_expand and elapsed > 2.5:
            tried_expand = True
            expand_week_list(page)
            continue
        if tried_expand and not synced and elapsed > timeout / 1000 * 0.6:
            synced = True          # the list can stay empty until AppSheet has synced the new week
            if try_sync_now(page):
                pause(page, 1500)
                close_sync_panel(page)
            scroll_lists(page, "bottom")
            pause(page, 700)
            continue
        pause(page, 300)
    return False


def scroll_lists(page, mode):
    """Scroll every scrollable panel on screen ('top', 'bottom' or 'down'). Returns how many actually moved."""
    try:
        return int(page.evaluate(_SCROLL_JS, mode) or 0)
    except Exception:
        return 0


def find_week_button(page, week_value, max_scrolls=40):
    """Return the visible button for this academic week, scrolling the list as needed. None if not found.
    Blank rows can fill the top of the list, so the very bottom is tried first, then the top, then a
    step-by-step scroll. The search only stops when the list truly stops moving."""
    pattern = week_pattern(week_value)
    matches = week_buttons(page, pattern)

    def current():
        try:
            if matches.count():
                button = matches.first
                if button.is_visible():
                    return button
        except Exception:
            pass
        return None

    found = current()
    if found is not None:
        return found

    for mode in ("bottom", "top"):
        scroll_lists(page, mode)
        pause(page, 700)
        found = current()
        if found is not None:
            return found

    last_signature, stagnant = None, 0
    for _ in range(max_scrolls):
        moved = scroll_lists(page, "down")
        if not moved:
            try:  # fallback for lists that only react to a real mouse wheel
                page.mouse.move(700, 600)
                page.mouse.wheel(0, 700)
            except Exception:
                pass
        pause(page, 450)
        found = current()
        if found is not None:
            return found
        try:
            texts = week_buttons(page, ANY_WEEK_RE).all_inner_texts()
        except Exception:
            texts = []
        signature = (len(texts), texts[0] if texts else "", texts[-1] if texts else "")
        if moved or signature != last_signature:   # still scrolling or changing = not at the end yet
            stagnant = 0
        else:
            stagnant += 1
        last_signature = signature
        if stagnant >= 4:  # the list stopped moving and changing: we reached the end
            break
    return None


def open_week_and_start_form(page, week_button, week_value):
    """Click the week, then 'Catat eRPH Anda' / 'Create RPH', and wait for the form."""
    try:
        clicked_name = clean(week_button.inner_text(timeout=1000))[:80]
    except Exception:
        clicked_name = "?"
    click_fast(week_button)
    pause(page, 900)
    log(f"Clicked week button {clicked_name!r}. Screen now starts: {page_header(page)}")
    debug_step(page, "week_page")

    create_button = page.get_by_role("button", name=re.compile(r"Catat eRPH Anda|Create RPH", re.I)).first
    try:
        create_button.wait_for(state="visible", timeout=10000)
    except PlaywrightTimeoutError:
        save_screenshot(page, f"create_button_missing_{week_value}")
        raise RuntimeError(
            f"Opened week {week_value!r} but the Create RPH button was not found. "
            f"Buttons on screen: {visible_button_names(page)}"
        )
    click_fast(create_button)
    if not wait_for_create_rph_form(page, timeout=15000):
        raise RuntimeError(f"The RPH form did not appear for week {week_value!r}.")
    debug_step(page, "rph_form")


def select_week_and_open_final_form(page, week_value):
    """Add a new academic week, save it, then open that week and its RPH form."""
    week_value = normalize_week(week_value)
    if not week_value:
        raise RuntimeError("Week is blank in the Lessons sheet.")

    week_selector = None
    for testid in WEEK_FIELD_TESTIDS:
        candidate = page.get_by_test_id(testid).first
        try:
            if candidate.count() and candidate.is_visible():
                week_selector = candidate
                break
        except Exception:
            pass
    if week_selector is None:
        raise RuntimeError("MINGGU selector was not found.")

    click_fast(week_selector)
    pause(page, 350)
    popup = get_popup(page)
    if popup is None:
        raise RuntimeError("MINGGU popup was not found.")
    if not search_popup(page, popup, week_value, settle_ms=600):
        raise RuntimeError("MINGGU search box was not found.")

    popup = get_popup(page)
    root = popup if popup else page
    if not choose_matching_option(root, week_value, "MINGGU-list-select", min_fuzzy=1.0):
        visible = [item["raw"] for item in collect_visible_option_buttons(root)][:40]
        save_screenshot(page, f"week_{week_value}")
        close_popup(page)
        raise RuntimeError(f"Could not select week {week_value!r}. Visible options: {visible!r}")
    pause(page, 500)
    debug_step(page, "week_selected")

    save_btn = page.get_by_test_id("footer-button-save").first
    save_btn.wait_for(state="visible", timeout=10000)
    click_fast(save_btn)
    wait_after_save(page)
    debug_step(page, "after_week_save")

    # The week form must be gone before we look for the week button. If it is still open, the save was
    # refused (for example the week already exists), so cancel it and open the existing week instead.
    if not wait_for_week_form_closed(page, timeout=10000):
        log(f"The week form is still open after Save (week {week_value!r} may already exist); cancelling it.")
        save_screenshot(page, f"week_form_stuck_{week_value}")
        cancel_open_form(page)
        if not wait_for_week_form_closed(page, timeout=6000):
            raise RuntimeError(
                f"The week form stayed open after Save and could not be cancelled. "
                f"Buttons on screen: {visible_button_names(page)}"
            )

    wait_for_week_list(page, timeout=14000)
    log(f"After saving: {week_names_summary(page)}")
    debug_step(page, "week_list")

    week_button = find_week_button(page, week_value)
    if week_button is None:
        save_screenshot(page, f"week_button_missing_{week_value}")
        raise RuntimeError(
            f"After saving, week {week_value!r} was not found in the week list even after scrolling. "
            f"{week_names_summary(page)}. Buttons on screen: {visible_button_names(page)}"
        )

    open_week_and_start_form(page, week_button, week_value)


def open_existing_week(page, week_value):
    """If this academic week already has an entry (made by an earlier row or run), open it instead of
    adding the week again. Returns False, without touching anything, if the week is not in the list."""
    week_value = normalize_week(week_value)
    if not week_value:
        return False
    wait_for_week_list(page, timeout=8000)
    button = find_week_button(page, week_value, max_scrolls=40)
    if button is None:
        log(f"No existing {week_value!r} entry yet ({week_names_summary(page)}); it will be added.")
        return False
    open_week_and_start_form(page, button, week_value)
    log(f"Opened existing week {week_value!r}")
    return True


def click_save(page):
    button = page.get_by_test_id("footer-button-save").first
    button.wait_for(state="visible", timeout=10000)
    click_fast(button)
    wait_after_save(page)
    log("RPH saved")
    if DEBUG_SCREENSHOTS:  # off by default; shows what the app displays right after each save
        save_screenshot(page, f"saved_{int(time.time())}")


def start_next_rph(page):
    wait_after_save(page)
    candidates = [
        page.get_by_role("button", name=re.compile(r"Catat eRPH Anda", re.I)).first,
        page.get_by_role("button", name=re.compile(r"Create RPH", re.I)).first,
        page.get_by_role("button", name=re.compile(r"Tambah.*RPH|New.*RPH", re.I)).first,
        page.get_by_role("button", name="Add", exact=True).first,
    ]
    last_error = None
    for candidate in candidates:
        try:
            if candidate.count() == 0 or not candidate.is_visible():
                continue
            click_fast(candidate)
            if wait_for_create_rph_form(page, timeout=12000):
                log("Opened next Create RPH form")
                return
        except Exception as error:
            last_error = error
    raise RuntimeError(f"Could not start the next RPH. Last error: {last_error}")


_AI_CACHE = {}


def ai_settings():
    return (
        os.getenv("AI_API_KEY", "").strip(),
        os.getenv("AI_MODEL", "").strip(),
        os.getenv("AI_BASE_URL", "").strip().rstrip("/"),
    )


def ai_choose_option(field_name, wanted, context, option_texts):
    """Optional: ask a language model which dropdown option fits best.
    Returns (index or None, short status text) so the log and the Message column show what happened."""
    api_key, model, base_url = ai_settings()
    if not (api_key and model and base_url):
        return None, ""  # AI is off; nothing to report
    if not option_texts:
        return None, "AI not asked: no options"
    shown = [clean(text)[:200] for text in option_texts[:60]]
    cache_key = (field_name, clean(wanted).lower(), tuple(shown))
    if cache_key in _AI_CACHE:
        log(f"AI answer reused for {field_name} {wanted!r}")
        return _AI_CACHE[cache_key]
    numbered = "\n".join(f"{i}. {text}" for i, text in enumerate(shown, start=1))
    prompt = (
        "You are helping fill a Malaysian secondary-school lesson plan (eRPH, KSSM curriculum).\n"
        f"Field: {field_name}\n"
        f"What the teacher wrote: {wanted or '(blank)'}\n"
        f"Lesson context: {clean(context)[:800] or '(none)'}\n\n"
        f"Dropdown options:\n{numbered}\n\n"
        "Reply with ONLY the number of the option that means the same thing as the teacher's text "
        "(or, if the text is blank, the best fit for the lesson context). "
        "Reply NONE if no option is a genuinely good fit. Do not guess."
    )
    log(f"AI asked ({model}): {field_name} {wanted!r} against {len(shown)} options")
    answer = None
    for attempt in range(4):
        try:
            request = urllib.request.Request(
                f"{base_url}/chat/completions",
                data=json.dumps({"model": model, "messages": [{"role": "user", "content": prompt}]}).encode(),
                headers={
                    "Content-Type": "application/json",
                    "Authorization": f"Bearer {api_key}",
                    "User-Agent": "erph-bot/1.0",
                },
            )
            with urllib.request.urlopen(request, timeout=30) as response:
                data = json.load(response)
            answer = str(data["choices"][0]["message"]["content"] or "").strip()
            break
        except urllib.error.HTTPError as error:
            if error.code in (429, 503) and attempt < 3:  # provider busy / rate limit: wait, then retry
                retry_after = error.headers.get("Retry-After", "") if error.headers else ""
                wait = min(int(retry_after), 45) if retry_after.isdigit() else 15 * (attempt + 1)
                log(f"AI busy (HTTP {error.code}); waiting {wait}s then trying again")
                time.sleep(wait)
                continue
            log(f"AI matching skipped for {field_name}: {error}")
            return None, f"AI error: {str(error)[:60]}"
        except Exception as error:
            log(f"AI matching skipped for {field_name}: {error}")
            return None, f"AI error: {str(error)[:60]}"
    log(f"AI replied for {field_name}: {answer[:60]!r}")
    if "NONE" in answer.upper():
        _AI_CACHE[cache_key] = (None, f"AI checked {len(shown)} options: no good fit")
        return _AI_CACHE[cache_key]
    match = re.search(r"\d+", answer)
    if not match:
        return None, f"AI reply unclear: {answer[:30]!r}"
    index = int(match.group(0)) - 1
    if 0 <= index < len(shown):
        _AI_CACHE[cache_key] = (index, "")
        return _AI_CACHE[cache_key]
    return None, "AI picked an invalid number"


def pick_any_option(page, testid, wanted, field_name, notes, context=""):
    """When the normal match fails or the cell is blank, choose in this order:
    1) a very close text match, 2) the AI's pick (if enabled), 3) a reasonable text match,
    4) the 'teacher to select' option, 5) the weak/random last resort."""
    wanted = clean(wanted)
    close_popup(page)
    opener = page.get_by_test_id(testid).first
    opener.wait_for(state="visible", timeout=10000)
    click_fast(opener)
    pause(page, 400)
    popup = get_popup(page)
    root = popup if popup else page
    options = collect_visible_option_buttons(root)
    if not options:
        close_popup(page)
        raise RuntimeError(f"{field_name}: the dropdown has no options to pick from.")

    placeholders = [item for item in options if PLACEHOLDER_RE.search(item["raw"])]
    real = [item for item in options if not PLACEHOLDER_RE.search(item["raw"])]

    # "Fact or Fiction (Part 2/3)" should match "Fact or Fiction": ignore the "(Part n/m)" label when scoring.
    wanted_scored = re.sub(r"\(\s*part\s*\d+\s*(?:/|of)\s*\d+\s*\)", "", wanted, flags=re.I).strip() or wanted
    best, best_score = None, 0.0
    if wanted:
        for item in real:
            score = token_score(wanted_scored, item["desc"] or item["norm"])
            if score > best_score:
                best, best_score = item, score

    chosen, how, ai_status = None, "", ""
    if best is not None and best_score >= STRONG_MATCH:
        chosen, how = best, f"close text match {best_score:.0%}"
    if chosen is None and real:
        index, ai_status = ai_choose_option(field_name, wanted_scored, context, [item["raw"] for item in real])
        if index is not None:
            chosen, how = real[index], "AI match"
    suffix = f"; {ai_status}" if ai_status else ""
    if chosen is None and best is not None and best_score >= OK_MATCH:
        chosen, how = best, f"text match {best_score:.0%}{suffix}"
    if chosen is None and placeholders:
        chosen, how = placeholders[0], f"no close match, teacher to select{suffix}"
    if chosen is None and best is not None:
        chosen, how = best, f"weak text match {best_score:.0%}{suffix}"
    if chosen is None:
        chosen, how = random.choice(real or options), f"random, nothing similar{suffix}"

    click_fast(chosen["button"], timeout=4000)
    pause(page, 350)
    close_popup(page)
    note = f"{field_name}: {wanted or '(empty)'!r} -> {chosen['raw']!r} ({how})"
    notes.append(note)
    log(f"AUTO-PICKED {note}")
    return True


def select_with_fallback(page, testid, value, field_name, notes, optional=False, context=""):
    """Normal selection first; if the cell is empty or has no match, auto-pick from the dropdown.
    optional=True leaves an empty cell empty (used for SK2 / SP2)."""
    value = clean(value)
    if not value and optional:
        return True
    if value:
        try:
            return select_list_option(page, testid, value, allow_search=True)
        except Exception:
            log(f"{field_name}: no match for {value!r}; picking the closest option instead.")
    return pick_any_option(page, testid, value, field_name, notes, context)


def select_topic_with_fallback(page, topic_value, sk_value, notes, context=""):
    try:
        return select_topic_with_sk_fallback(page, topic_value, sk_value)
    except Exception:
        log(f"Topic: no match for {clean(topic_value)!r}; picking the closest option instead.")
        return pick_any_option(page, "Tema/Bidang/Tajuk-list-select", topic_value, "Topic", notes, context)


def fill_erph_form(page, timetable, lesson):
    notes = []  # records every value the bot had to choose on its own
    close_popup(page)
    log(f"Filling SlotID={clean(timetable.get('SlotID'))}")

    log(f"Tarikh to enter: {timetable.get('Date')} (academic week {clean(lesson.get('Week'))})")
    fill_textbox(page, "Tarikh", timetable.get("Date"))
    select_time_option(page, "Masa Mula-list-select", timetable.get("StartTime"))
    select_time_option(
        page,
        "Masa Tamat-list-select",
        timetable.get("EndTime"),
        start_time_value=timetable.get("StartTime"),
    )
    select_list_option(page, "Tingkatan-list-select", timetable.get("Form"))
    select_list_option(page, "Nama Kelas-list-select", timetable.get("ClassName"))

    # English uses the special fast and PPKI-safe selector.
    select_subject(page, lesson.get("Subject", "English"))

    context = (
        f"Subject: {clean(lesson.get('Subject'))}. Form: {clean(timetable.get('Form'))}. "
        f"Topic: {clean(lesson.get('Topic'))}. SK: {clean(lesson.get('SK'))}. "
        f"Objective: {clean(lesson.get('Objective'))}. Activities: {clean(lesson.get('Activities'))[:500]}"
    )
    select_topic_with_fallback(page, lesson.get("Topic"), lesson.get("SK"), notes, context)

    # Topic, SK and SP are always filled (auto-picked if blank or unmatched).
    # SK2 and SP2 may stay empty; if they have a value that does not match, the closest is used.
    select_with_fallback(page, "SK-list-select", lesson.get("SK"), "SK", notes, context=context)
    select_with_fallback(page, "SP-list-select", lesson.get("SP"), "SP", notes, context=context)
    select_with_fallback(page, "SK2-list-select", lesson.get("SK2"), "SK2", notes, optional=True, context=context)
    select_with_fallback(page, "SP2-list-select", lesson.get("SP2"), "SP2", notes, optional=True, context=context)

    fill_textbox(page, "Objektif", lesson.get("Objective"), multiline=True)
    fill_textbox(page, "Kriteria Kejayaan", lesson.get("SuccessCriteria"), multiline=True)
    fill_textbox(page, "Aktiviti PdPC", lesson.get("Activities"), multiline=True)
    fill_textbox(page, "Refleksi", lesson.get("Reflection"), multiline=True)

    language = clean(lesson.get("Language"))
    if language:
        select_list_option(page, "Pilih Bahasa-list-select", language)
    log("Form filled successfully")
    return notes


def main():
    jobs = load_jobs()
    if not jobs:
        return
    failed = 0
    done_count = 0
    sync_failed = False
    log(f"Bot version {BOT_VERSION} | max sync wait {CI_EXTRA_SYNC_MS // 1000}s | debug screenshots {'ON' if DEBUG_SCREENSHOTS else 'OFF'}")
    _key, _model, _url = ai_settings()
    _missing = [name for name, value in (("AI_API_KEY", _key), ("AI_MODEL", _model), ("AI_BASE_URL", _url)) if not value]
    log(f"AI matching: ON (model {_model})" if not _missing else f"AI matching: OFF (not set: {', '.join(_missing)})")
    with sync_playwright() as playwright:
        context = None
        try:
            context = launch_context(playwright)
            page = get_working_page(context)
            set_timeouts(page)

            if FIRST_RUN_LOGIN:
                page.goto(APP_URL, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
                input("Log in manually in Chrome, then press ENTER here to close the test run...")
                return

            go_to_teacher_page(page)

            total = len(jobs)
            needs_full_start = True     # True = the next row must open its academic week from the teacher page
            current_week = None         # academic week whose RPH form we are currently working in
            at_teacher_page = True
            fail_streak = 0
            for index, (timetable, lesson) in enumerate(jobs, start=1):
                slot_id = clean(timetable.get("SlotID"))
                lesson_id = clean(timetable.get("SelectedLessonID"))
                week = normalize_week(lesson.get("Week"))
                log("=" * 72)
                log(f"PROCESSING {index}/{total}: SlotID={slot_id}, LessonID={lesson_id}, Week={week!r}")
                try:
                    # A different academic week needs its own entry, whatever the date is.
                    if not needs_full_start and week != current_week:
                        log(f"Academic week changes {current_week!r} -> {week!r}; returning to the teacher page.")
                        try_sync_now(page)
                        pause(page, 3000)
                        go_to_teacher_page(page)
                        at_teacher_page = True
                        needs_full_start = True

                    if needs_full_start:
                        if not at_teacher_page:
                            go_to_teacher_page(page)
                            at_teacher_page = True
                        if not open_existing_week(page, week):
                            click_add(page)
                            select_week_and_open_final_form(page, week)
                        at_teacher_page = False
                        needs_full_start = False
                        current_week = week
                    else:
                        start_next_rph(page)

                    notes = fill_erph_form(page, timetable, lesson)
                    if DEBUG_MODE:
                        input("Review the completed form, then press ENTER to save...")
                    click_save(page)
                    done_message = "Submitted successfully"
                    if notes:
                        done_message += " | AUTO-PICKED: " + " ; ".join(notes)
                    update_timetable_status(slot_id, STATUS_DONE, done_message)
                    done_count += 1
                    fail_streak = 0
                    pause(page, 800)
                except Exception as error:
                    message = clean(str(error))
                    log(f"FAILED SlotID={slot_id}: {message}")
                    log(f"PAGE: {page_header(page)} | BUTTONS: {visible_button_names(page)}")
                    failed += 1
                    fail_streak += 1
                    save_screenshot(page, f"failed_{slot_id}")
                    update_timetable_status(slot_id, STATUS_FAILED, message)
                    close_popup(page)
                    needs_full_start = True
                    current_week = None
                    at_teacher_page = False
                    try:  # go back to the teacher screen so the next row starts clean
                        go_to_teacher_page(page)
                        at_teacher_page = True
                    except Exception as recover_error:
                        log(f"Recovery after failure did not complete: {recover_error}")
                    if fail_streak >= MAX_FAIL_STREAK:
                        log(f"STOPPING: {fail_streak} rows failed in a row. Remaining rows were left untouched.")
                        break
                    continue

            # Placed outside the 'for' loop: runs once all rows are processed
            log("=" * 72)
            if done_count == 0:
                log("No row was filled successfully; skipping the final sync wait.")
            else:
                log(f"{done_count} row(s) filled. Allowing 5s initial buffer for AppSheet sync...")
                pause(page, 5000)
                if IS_CI:
                    try_sync_now(page)
                    save_screenshot(page, "final_state")  # shows what the app looked like at the end
                    if CI_EXTRA_SYNC_MS > 0:               # SYNC_WAIT_SECONDS=0 skips this wait
                        if not wait_for_sync(page, CI_EXTRA_SYNC_MS):
                            sync_failed = True
                            save_screenshot(page, "sync_failed_state")
                            log("ERROR: AppSheet did not finish syncing. Some entries may be missing on the site.")
                else:
                    input("Browser is kept open for syncing. Verify data, then press ENTER to close Chrome...")
            if failed:
                log(f"{failed} row(s) FAILED. See the Message column in Timetable.")
            if failed or sync_failed:
                sys.exit(1)

        except PlaywrightTimeoutError as error:
            log(f"PLAYWRIGHT TIMEOUT: {error}")
            raise
        finally:
            if context:
                context.close()


if __name__ == "__main__":
    main()
