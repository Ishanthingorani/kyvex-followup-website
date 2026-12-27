import os
import re
import time
import random
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright

# ---------- CHANGE ONLY THIS PART ----------
EXCEL_FILE = "customers.xlsx"
NAME_COLUMN = "Name"
EMAIL_COLUMN = "Email"
PHONE_COLUMN = "Phone number"
STATUS_COLUMN = "Status"
MESSAGE = (
    "Hello Sir/Madam,\n"
    "Just following up on your inquiry. Please let me know if you're still interested or need any details, pricing, or assistance.\n"
    "Looking forward to your response.\n"
    "Thank you."
)
SEND_FOR_REAL = True
COOLDOWN_HOURS = 3
MAX_PER_RUN = 10
DELAY_MIN = 0
DELAY_MAX = 0
SKIP_NAMES = ["me"]
SKIP_REPORT_FOLDER = r"C:\Users\kripl\OneDrive\Desktop\FOLLOW-UP BOT - Copy"
SKIP_REPORT_FILE = "skipped_report.xlsx"
# --------------------------------------------

COOLDOWN = timedelta(hours=COOLDOWN_HOURS)
SKIP_REPORT = os.path.join(SKIP_REPORT_FOLDER, SKIP_REPORT_FILE)
SKIP_HEADINGS = ["Date & Time", "Name", "Email", "Phone", "Excel Row", "Reason"]

try:
    os.makedirs(SKIP_REPORT_FOLDER, exist_ok=True)
except Exception as folder_error:
    print("Could not create the report folder:", folder_error)

pending_skips = []
warned_about_report = False


def flush_skips():
    """Save the skipped customers into skipped_report.xlsx. If the file is open, try again later."""
    global pending_skips, warned_about_report
    if not pending_skips:
        return
    try:
        if os.path.exists(SKIP_REPORT):
            report_wb = load_workbook(SKIP_REPORT)
            report_ws = report_wb.active
        else:
            report_wb = Workbook()
            report_ws = report_wb.active
            report_ws.title = "Skipped"
            report_ws.append(SKIP_HEADINGS)
            widths = [18, 28, 30, 16, 11, 70]
            for i, w in enumerate(widths, start=1):
                report_ws.column_dimensions[chr(64 + i)].width = w
        for row_data in pending_skips:
            report_ws.append(row_data)
        report_wb.save(SKIP_REPORT)
        pending_skips = []
        warned_about_report = False
    except PermissionError:
        if not warned_about_report:
            print("  NOTE: " + SKIP_REPORT_FILE + " is open in Excel. Close it and the bot will save the skipped list.")
            warned_about_report = True
    except Exception as save_error:
        if not warned_about_report:
            print("  NOTE: could not save the skipped report:", save_error)
            warned_about_report = True


def add_skip(lead, reason):
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    pending_skips.append([stamp, lead["name"], lead["email"], lead["phone"], lead["row"], reason])
    flush_skips()


def clean(value):
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    if text.lower() in ("none", "nan", "-"):
        return ""
    return text


def phone_key(value):
    digits = re.sub(r"\D", "", clean(value))
    if len(digits) >= 10:
        return digits[-10:]
    return ""


def parse_sent_time(text):
    match = re.search(r"(\d{4}-\d{2}-\d{2} \d{2}:\d{2})", text)
    if not match:
        return None
    try:
        return datetime.strptime(match.group(1), "%Y-%m-%d %H:%M")
    except ValueError:
        return None


def keys_of(lead):
    keys = []
    if lead["phone"]:
        keys.append("phone:" + lead["phone"])
    if lead["email"]:
        keys.append("email:" + lead["email"])
    return keys


wb = load_workbook(EXCEL_FILE)
ws = wb.active
print("Sheet being read:", ws.title)

headers = {}
for c in ws[1]:
    if c.value:
        headers[str(c.value).strip()] = c.column

if NAME_COLUMN not in headers:
    raise SystemExit("Column '" + NAME_COLUMN + "' not found. Your headings are: " + str(list(headers)))

name_col = headers[NAME_COLUMN]
email_col = headers.get(EMAIL_COLUMN)
phone_col = headers.get(PHONE_COLUMN)
if email_col is None:
    print("Note: email column not found, email check is OFF.")
if phone_col is None:
    print("Note: phone column not found, phone check is OFF.")

if STATUS_COLUMN in headers:
    status_col = headers[STATUS_COLUMN]
else:
    status_col = ws.max_column + 1
    ws.cell(row=1, column=status_col, value=STATUS_COLUMN)

all_rows = []
last_sent = {}
for row in range(2, ws.max_row + 1):
    name = clean(ws.cell(row=row, column=name_col).value)
    if not name:
        continue
    lead = {}
    lead["row"] = row
    lead["name"] = name
    lead["email"] = ""
    lead["phone"] = ""
    if email_col:
        lead["email"] = clean(ws.cell(row=row, column=email_col).value).lower()
    if phone_col:
        lead["phone"] = phone_key(ws.cell(row=row, column=phone_col).value)
    lead["status"] = clean(ws.cell(row=row, column=status_col).value)
    lead["sent_at"] = None
    if lead["status"].lower().startswith("sent"):
        lead["sent_at"] = parse_sent_time(lead["status"])
    if lead["sent_at"]:
        for key in keys_of(lead):
            if key not in last_sent or lead["sent_at"] > last_sent[key]:
                last_sent[key] = lead["sent_at"]
    all_rows.append(lead)


def recently_messaged(lead):
    now = datetime.now()
    if lead["sent_at"] and now - lead["sent_at"] < COOLDOWN:
        return True
    for key in keys_of(lead):
        if key in last_sent and now - last_sent[key] < COOLDOWN:
            return True
    return False


leads = []
permanent_skips = 0
for lead in all_rows:
    if lead["name"].lower() in SKIP_NAMES:
        add_skip(lead, "Name is in your skip list")
        continue
    if lead["status"].lower().startswith("sent") and lead["sent_at"] is None:
        permanent_skips += 1
        add_skip(lead, "Status says Sent but has no time (clear the Status cell to message them again)")
        continue
    leads.append(lead)

print("")
print("Leads to consider:", len(leads))
if permanent_skips:
    print("Skipped", permanent_skips, "rows marked Sent with no time (clear the Status cell to re-message them).")
if SEND_FOR_REAL:
    print("Mode: REAL SENDING")
else:
    print("Mode: TEST (not sending)")
print("Cooldown:", COOLDOWN_HOURS, "hours | Max this run:", MAX_PER_RUN)
print("Skipped customers are saved in:", SKIP_REPORT)


def words_of(text):
    return re.findall(r"\w+", text.lower())


def card_text(item):
    try:
        return item.inner_text(timeout=2000)
    except Exception:
        return ""


def name_matches(words_in_card, wanted):
    for w in wanted:
        found = False
        for cw in words_in_card:
            if cw.startswith(w):
                found = True
                break
        if not found:
            return False
    return True


def find_matches(page, name, seconds=20):
    wanted = words_of(name)
    end = time.time() + seconds
    while time.time() < end:
        items = page.locator('[id^="contact-"]')
        best = []
        others = []
        for i in range(items.count()):
            text = card_text(items.nth(i))
            lines = [l for l in text.split("\n") if l.strip()]
            first_line_words = []
            if lines:
                first_line_words = words_of(lines[0])
            if name_matches(first_line_words, wanted):
                best.append(i)
            elif name_matches(words_of(text), wanted):
                others.append(i)
        if best or others:
            return best + others
        time.sleep(0.5)
    return []


def debug_report(page, number):
    items = page.locator('[id^="contact-"]')
    count = items.count()
    print("  DEBUG: the bot sees", count, "result cards on screen.")
    for i in range(min(count, 5)):
        print("   card", i + 1, ":", card_text(items.nth(i)).replace("\n", " | ")[:90])
    try:
        page.screenshot(path="debug_" + str(number) + ".png")
        print("  DEBUG: screenshot saved as debug_" + str(number) + ".png")
    except Exception:
        pass


def click_card(page, position):
    item = page.locator('[id^="contact-"]').nth(position)
    item.scroll_into_view_if_needed()
    time.sleep(0.5)
    try:
        item.click(timeout=5000)
    except Exception:
        try:
            item.click(force=True, timeout=5000)
        except Exception:
            item.evaluate("el => el.click()")
    try:
        page.locator("#massage-text").wait_for(state="visible", timeout=10000)
        time.sleep(1.5)
        return True
    except Exception:
        return False


def screen_text(page):
    try:
        text = page.locator("#conversationAreaContainer").inner_text(timeout=3000)
        if text.strip():
            return text
    except Exception:
        pass
    return page.locator("body").inner_text()


def verify(page, lead):
    if not lead["email"] and not lead["phone"]:
        return None, "No email or phone in Excel for this lead"
    text = screen_text(page)
    digits = re.sub(r"\D", "", text)
    if lead["email"] and lead["email"] in text.lower():
        return True, "Email matched"
    if lead["phone"] and lead["phone"] in digits:
        return True, "Phone matched"
    return False, "Email/phone from Excel NOT found on screen"


def box_text(box):
    try:
        return box.input_value().strip()
    except Exception:
        try:
            return box.inner_text().strip()
        except Exception:
            return ""


SEND_SELECTORS = [
    'button:text-is("Send")',
    '#conversationAreaContainer >> text=/^send$/i',
    '[id*="send" i]',
    '[class*="send" i]',
]


def send_message(page):
    box = page.locator("#massage-text")
    clicked = False
    for selector in SEND_SELECTORS:
        try:
            target = page.locator(selector).first
            if target.is_visible(timeout=1500):
                target.click(timeout=3000)
                clicked = True
                break
        except Exception:
            continue
    if not clicked:
        box.click()
        box.press("Enter")
    time.sleep(2)
    return box_text(box) == ""


def log(line):
    with open("verification_log.txt", "a", encoding="utf-8") as f:
        f.write(datetime.now().strftime("%Y-%m-%d %H:%M") + " | " + line + "\n")


results = {"sent": 0, "typed": 0, "skipped": 0, "cooldown": 0, "failed": 0}
stop_run = False

with sync_playwright() as p:
    context = p.chromium.launch_persistent_context("bot_profile", headless=False)
    page = context.new_page()
    page.goto("https://www.indiamart.com")
    time.sleep(5)

    try:
        page.get_by_role("link", name="Lead Manager").click()
        time.sleep(5)
    except Exception:
        print("")
        print("Could not open Lead Manager by itself.")
        print("Log in (first time only) and open Lead Manager in the browser window.")
        input("When you can see the search box, press Enter here... ")

    for number, lead in enumerate(leads, start=1):
        if MAX_PER_RUN and results["sent"] + results["typed"] >= MAX_PER_RUN:
            print("")
            print("Reached MAX_PER_RUN (" + str(MAX_PER_RUN) + "). Stopping.")
            break

        name = lead["name"]

        if recently_messaged(lead):
            print("")
            print("[" + str(number) + "/" + str(len(leads)) + "] " + name + ": messaged within the last " + str(COOLDOWN_HOURS) + " hours, skipping.")
            log(name + " | SKIPPED | messaged within last " + str(COOLDOWN_HOURS) + " hours")
            add_skip(lead, "Messaged within the last " + str(COOLDOWN_HOURS) + " hours")
            results["cooldown"] += 1
            continue

        try:
            print("")
            print("[" + str(number) + "/" + str(len(leads)) + "] Searching: " + name)
            search = page.get_by_role("textbox", name="Name, Product, City, Company")
            search.click()
            search.fill("")
            time.sleep(0.5)
            search.press_sequentially(name, delay=60)
            search.press("Enter")
            time.sleep(2)

            candidates = find_matches(page, name)
            if not candidates:
                print("  SKIPPED: no result with this name found by the bot")
                debug_report(page, number)
                log(name + " | SKIPPED | no name match")
                add_skip(lead, "No result with this name found on IndiaMART (the customer may have changed their name)")
                results["skipped"] += 1
                continue

            verified = False
            reason = ""
            opened_ok = False
            for position in candidates:
                opened_ok = click_card(page, position)
                if not opened_ok:
                    continue
                verified, reason = verify(page, lead)
                print("  Checked result", position + 1, ":", reason)
                if verified:
                    break

            if not opened_ok:
                print("  SKIPPED: chat did not open")
                debug_report(page, number)
                log(name + " | SKIPPED | chat did not open")
                add_skip(lead, "Chat did not open after clicking the customer")
                results["skipped"] += 1
                continue

            if verified is not True:
                if verified is False:
                    status = "NOT VERIFIED"
                    skip_reason = "Not verified: the email/phone from your Excel was not found on the customer's screen (could be a different person with the same name)"
                else:
                    status = "NO DATA TO VERIFY"
                    skip_reason = "No email or phone in your Excel for this customer, so the bot could not verify who it is"
                print("  SKIPPED:", status)
                log(name + " | SKIPPED | " + status + " | " + reason)
                add_skip(lead, skip_reason)
                results["skipped"] += 1
                continue

            box = page.locator("#massage-text")
            box.click()
            box.fill(MESSAGE)

            if not SEND_FOR_REAL:
                print("  VERIFIED. Typed message (TEST MODE, not sent).")
                log(name + " | VERIFIED | " + reason + " | typed, not sent (test mode)")
                results["typed"] += 1
                continue

            if send_message(page):
                print("  SENT.")
                now = datetime.now()
                ws.cell(row=lead["row"], column=status_col, value="Sent " + now.strftime("%Y-%m-%d %H:%M"))
                wb.save(EXCEL_FILE)
                for key in keys_of(lead):
                    last_sent[key] = now
                lead["sent_at"] = now
                log(name + " | SENT | " + reason)
                results["sent"] += 1
                if DELAY_MAX > 0:
                    wait = random.randint(DELAY_MIN, DELAY_MAX)
                    print("  Waiting", wait, "seconds before the next one...")
                    time.sleep(wait)
            else:
                print("  STOPPED: could not confirm the message was sent.")
                debug_report(page, number)
                log(name + " | UNSURE | send not confirmed, run stopped")
                add_skip(lead, "Could not confirm the message was sent. Please check this customer on IndiaMART")
                results["failed"] += 1
                stop_run = True
                break

        except PermissionError:
            print("  STOPPED: could not save the Excel file. Close it in Excel and run again.")
            log(name + " | STOPPED | Excel file was open")
            break
        except Exception as error:
            print("  FAILED:", error)
            debug_report(page, number)
            log(name + " | FAILED | " + str(error))
            add_skip(lead, "Error while processing: " + str(error)[:150])
            results["failed"] += 1

    print("")
    print("==== FINISHED ====")
    print("Sent:", results["sent"])
    if not SEND_FOR_REAL:
        print("Typed only (test mode):", results["typed"])
    print("Skipped (messaged within", COOLDOWN_HOURS, "hours):", results["cooldown"])
    print("Skipped (other reasons):", results["skipped"])
    print("Failed:", results["failed"])
    if stop_run:
        print("The run was stopped early because a send could not be confirmed. Check IndiaMART before running again.")
    print("Details are in verification_log.txt")
    print("Skipped customers and reasons are in:", SKIP_REPORT)
    flush_skips()
    context.close()