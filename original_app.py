import json
import os
import queue
import random
import re
import threading
import time
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

BASE = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE = os.path.join(BASE, "settings.json")
PROFILE_DIR = os.path.join(BASE, "bot_profile")
LOG_FILE = os.path.join(BASE, "verification_log.txt")

DEFAULTS = {
    "excel_file": "",
    "message_count": 1,
    "messages": [
        "Hello Sir/Madam,\nJust following up on your inquiry. Please let me know if you're still interested or need any details, pricing, or assistance.\nLooking forward to your response.\nThank you."
    ],
    "max_per_run": 10,
    "cooldown_hours": 3,
    "gap_customers": 0,
    "gap_messages": 2,
    "skip_names": "me",
    "test_mode": True,
    "name_col": "Name",
    "email_col": "Email",
    "phone_col": "Phone number",
    "status_col": "Status",
}


def load_settings():
    data = dict(DEFAULTS)
    try:
        with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
            saved = json.load(f)
        data.update(saved)
    except Exception:
        pass
    return data


def save_settings(data):
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass


# ---------------- helper functions ----------------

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


def find_matches(page, name, stop, seconds=20):
    wanted = words_of(name)
    end = time.time() + seconds
    while time.time() < end and not stop.is_set():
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


def write_log_file(line):
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(datetime.now().strftime("%Y-%m-%d %H:%M") + " | " + line + "\n")
    except Exception:
        pass


# ---------------- the bot (runs in the background) ----------------

class BotRunner(threading.Thread):
    def __init__(self, settings, ui_queue):
        threading.Thread.__init__(self, daemon=True)
        self.s = settings
        self.q = ui_queue
        self.stop = threading.Event()
        self.ask_event = threading.Event()

    def say(self, text):
        self.q.put(("log", text))

    def log(self, line):
        write_log_file(line)

    def ask(self, text):
        self.ask_event.clear()
        self.q.put(("ask", text))
        self.ask_event.wait()

    def run(self):
        try:
            self.main_job()
        except Exception as error:
            self.say("ERROR: " + str(error))
        finally:
            self.q.put(("done", None))

    def sleep_checking_stop(self, seconds):
        end = time.time() + seconds
        while time.time() < end and not self.stop.is_set():
            time.sleep(0.2)

    def main_job(self):
        s = self.s
        messages = s["messages"][: s["message_count"]]
        total_msgs = len(messages)
        cooldown = timedelta(hours=s["cooldown_hours"])
        skip_names = [x.strip().lower() for x in s["skip_names"].split(",") if x.strip()]

        wb = load_workbook(s["excel_file"])
        ws = wb.active
        self.say("Excel sheet: " + ws.title)

        headers = {}
        for c in ws[1]:
            if c.value:
                headers[str(c.value).strip()] = c.column

        if s["name_col"] not in headers:
            self.say("Column '" + s["name_col"] + "' not found. Your headings are: " + str(list(headers)))
            return

        name_col = headers[s["name_col"]]
        email_col = headers.get(s["email_col"])
        phone_col = headers.get(s["phone_col"])
        if email_col is None:
            self.say("Note: email column not found, email check is OFF.")
        if phone_col is None:
            self.say("Note: phone column not found, phone check is OFF.")

        if s["status_col"] in headers:
            status_col = headers[s["status_col"]]
        else:
            status_col = ws.max_column + 1
            ws.cell(row=1, column=status_col, value=s["status_col"])

        all_rows = []
        last_sent = {}
        for row in range(2, ws.max_row + 1):
            name = clean(ws.cell(row=row, column=name_col).value)
            if not name:
                continue
            lead = {"row": row, "name": name, "email": "", "phone": ""}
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
            if lead["sent_at"] and now - lead["sent_at"] < cooldown:
                return True
            for key in keys_of(lead):
                if key in last_sent and now - last_sent[key] < cooldown:
                    return True
            return False

        leads = []
        permanent_skips = 0
        for lead in all_rows:
            if lead["name"].lower() in skip_names:
                continue
            if lead["status"].lower().startswith("sent") and lead["sent_at"] is None:
                permanent_skips += 1
                continue
            leads.append(lead)

        self.say("Customers to consider: " + str(len(leads)))
        if permanent_skips:
            self.say("Skipped " + str(permanent_skips) + " rows marked 'Sent' with no time (clear the Status cell to message them again).")
        if s["test_mode"]:
            self.say("MODE: TEST (nothing will be sent)")
        else:
            self.say("MODE: REAL SENDING, " + str(total_msgs) + " message(s) per customer")

        results = {"sent": 0, "typed": 0, "skipped": 0, "cooldown": 0, "failed": 0}
        stop_run = False

        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(PROFILE_DIR, headless=False)
            try:
                page = context.new_page()
                page.goto("https://www.indiamart.com")
                time.sleep(5)

                try:
                    page.get_by_role("link", name="Lead Manager").click()
                    time.sleep(5)
                except Exception:
                    self.ask("Could not open Lead Manager by itself.\n\nIn the browser window: log in (first time only) and open Lead Manager.\n\nWhen you can see the search box, click OK here.")

                for number, lead in enumerate(leads, start=1):
                    if self.stop.is_set():
                        self.say("Stopped by you.")
                        break
                    if s["max_per_run"] and (results["sent"] + results["typed"]) >= s["max_per_run"]:
                        self.say("Reached the maximum for this run (" + str(s["max_per_run"]) + "). Stopping.")
                        break

                    name = lead["name"]

                    if recently_messaged(lead):
                        self.say("[" + str(number) + "/" + str(len(leads)) + "] " + name + ": messaged within the last " + str(s["cooldown_hours"]) + " hours, skipping.")
                        self.log(name + " | SKIPPED | messaged within cooldown")
                        results["cooldown"] += 1
                        continue

                    try:
                        self.say("[" + str(number) + "/" + str(len(leads)) + "] Searching: " + name)
                        search = page.get_by_role("textbox", name="Name, Product, City, Company")
                        search.click()
                        search.fill("")
                        time.sleep(0.5)
                        search.press_sequentially(name, delay=60)
                        search.press("Enter")
                        time.sleep(2)

                        candidates = find_matches(page, name, self.stop)
                        if not candidates:
                            self.say("   Skipped: no result with this name found")
                            self.log(name + " | SKIPPED | no name match")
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
                            self.say("   Checked result " + str(position + 1) + ": " + reason)
                            if verified:
                                break

                        if not opened_ok:
                            self.say("   Skipped: chat did not open")
                            self.log(name + " | SKIPPED | chat did not open")
                            results["skipped"] += 1
                            continue

                        if verified is not True:
                            if verified is False:
                                status = "NOT VERIFIED"
                            else:
                                status = "NO DATA TO VERIFY"
                            self.say("   Skipped: " + status)
                            self.log(name + " | SKIPPED | " + status + " | " + reason)
                            results["skipped"] += 1
                            continue

                        box = page.locator("#massage-text")
                        box.click()
                        box.fill(messages[0])

                        if s["test_mode"]:
                            self.say("   VERIFIED. Test mode: typed message 1 of " + str(total_msgs) + ", not sent.")
                            self.log(name + " | VERIFIED | " + reason + " | test mode, not sent")
                            results["typed"] += 1
                            self.sleep_checking_stop(3)
                            continue

                        sent_count = 0
                        failed_send = False
                        for index, text in enumerate(messages, start=1):
                            if index > 1:
                                self.sleep_checking_stop(s["gap_messages"])
                                box = page.locator("#massage-text")
                                box.click()
                                box.fill(text)
                            if send_message(page):
                                sent_count += 1
                                self.say("   Sent message " + str(index) + " of " + str(total_msgs))
                            else:
                                failed_send = True
                                break

                        if sent_count > 0:
                            now = datetime.now()
                            status_text = "Sent " + now.strftime("%Y-%m-%d %H:%M")
                            if total_msgs > 1:
                                status_text += " (" + str(sent_count) + " of " + str(total_msgs) + ")"
                            ws.cell(row=lead["row"], column=status_col, value=status_text)
                            wb.save(s["excel_file"])
                            for key in keys_of(lead):
                                last_sent[key] = now
                            lead["sent_at"] = now
                            self.log(name + " | SENT " + str(sent_count) + "/" + str(total_msgs) + " | " + reason)
                            results["sent"] += 1

                        if failed_send:
                            self.say("   STOPPED: could not confirm a message was sent. Please check IndiaMART for this customer.")
                            self.log(name + " | UNSURE | send not confirmed, run stopped")
                            results["failed"] += 1
                            stop_run = True
                            break

                        if s["gap_customers"] > 0:
                            wait = random.uniform(s["gap_customers"], s["gap_customers"] * 1.5)
                            self.say("   Waiting " + str(int(wait)) + " seconds before the next customer...")
                            self.sleep_checking_stop(wait)

                    except PermissionError:
                        self.say("   STOPPED: could not save the Excel file. Close it in Excel and start again.")
                        self.log(name + " | STOPPED | Excel file was open")
                        break
                    except Exception as error:
                        self.say("   Failed: " + str(error))
                        self.log(name + " | FAILED | " + str(error))
                        results["failed"] += 1
            finally:
                try:
                    context.close()
                except Exception:
                    pass

        self.say("")
        self.say("==== FINISHED ====")
        self.say("Customers messaged: " + str(results["sent"]))
        if s["test_mode"]:
            self.say("Typed only (test mode): " + str(results["typed"]))
        self.say("Skipped (messaged recently): " + str(results["cooldown"]))
        self.say("Skipped (other reasons): " + str(results["skipped"]))
        self.say("Failed: " + str(results["failed"]))
        if stop_run:
            self.say("The run stopped early. Check IndiaMART before starting again.")


# ---------------- the window ----------------

class App:
    def __init__(self, root):
        self.root = root
        root.title("Follow-up Bot")
        root.geometry("780x860")
        self.s = load_settings()
        self.q = queue.Queue()
        self.runner = None
        self.boxes = []
        self.build()
        self.root.after(200, self.poll)
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    def build(self):
        pad = {"padx": 10, "pady": 5}

        top = ttk.LabelFrame(self.root, text="1. Your Excel file")
        top.pack(fill="x", **pad)
        self.excel_var = tk.StringVar(value=self.s["excel_file"])
        ttk.Entry(top, textvariable=self.excel_var, width=70).pack(side="left", padx=8, pady=8)
        ttk.Button(top, text="Browse...", command=self.browse).pack(side="left", padx=4)

        msg = ttk.LabelFrame(self.root, text="2. Messages (sent one after another to each customer)")
        msg.pack(fill="x", **pad)
        row = ttk.Frame(msg)
        row.pack(fill="x", padx=8, pady=4)
        ttk.Label(row, text="How many messages to send each customer:").pack(side="left")
        self.count_var = tk.StringVar(value=str(self.s["message_count"]))
        spin = ttk.Spinbox(row, from_=1, to=10, width=4, textvariable=self.count_var, command=self.on_count_change)
        spin.pack(side="left", padx=8)
        spin.bind("<FocusOut>", lambda e: self.on_count_change())
        spin.bind("<Return>", lambda e: self.on_count_change())
        self.msg_frame = ttk.Frame(msg)
        self.msg_frame.pack(fill="x", padx=8, pady=4)
        self.set_message_boxes(self.s["message_count"], self.s["messages"])

        st = ttk.LabelFrame(self.root, text="3. Settings")
        st.pack(fill="x", **pad)
        self.max_var = tk.StringVar(value=str(self.s["max_per_run"]))
        self.cool_var = tk.StringVar(value=str(self.s["cooldown_hours"]))
        self.gapc_var = tk.StringVar(value=str(self.s["gap_customers"]))
        self.gapm_var = tk.StringVar(value=str(self.s["gap_messages"]))
        self.skip_var = tk.StringVar(value=self.s["skip_names"])
        self.test_var = tk.BooleanVar(value=self.s["test_mode"])
        rows = [
            ("Most customers to message in one run (0 = everyone)", self.max_var),
            ("Don't message the same customer again for (hours)", self.cool_var),
            ("Seconds to wait between customers (0 = no wait)", self.gapc_var),
            ("Seconds to wait between messages to the same customer", self.gapm_var),
            ("Names to skip (separate with commas)", self.skip_var),
        ]
        for i, (label, var) in enumerate(rows):
            ttk.Label(st, text=label).grid(row=i, column=0, sticky="w", padx=8, pady=3)
            ttk.Entry(st, textvariable=var, width=18).grid(row=i, column=1, sticky="w", padx=8, pady=3)
        ttk.Checkbutton(st, text="TEST MODE (types the message but does NOT send)", variable=self.test_var).grid(
            row=len(rows), column=0, columnspan=2, sticky="w", padx=8, pady=6)

        col = ttk.LabelFrame(self.root, text="4. Column headings in your Excel (change only if yours are different)")
        col.pack(fill="x", **pad)
        self.name_var = tk.StringVar(value=self.s["name_col"])
        self.email_var = tk.StringVar(value=self.s["email_col"])
        self.phone_var = tk.StringVar(value=self.s["phone_col"])
        self.status_var = tk.StringVar(value=self.s["status_col"])
        items = [("Name", self.name_var), ("Email", self.email_var), ("Phone", self.phone_var), ("Status", self.status_var)]
        for i, (label, var) in enumerate(items):
            ttk.Label(col, text=label).grid(row=0, column=i * 2, padx=(8, 2), pady=6)
            ttk.Entry(col, textvariable=var, width=14).grid(row=0, column=i * 2 + 1, padx=(0, 8), pady=6)

        btns = ttk.Frame(self.root)
        btns.pack(fill="x", **pad)
        self.start_btn = ttk.Button(btns, text="START", command=self.start)
        self.start_btn.pack(side="left", padx=6)
        self.stop_btn = ttk.Button(btns, text="STOP", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=6)

        self.log_box = scrolledtext.ScrolledText(self.root, height=12, state="disabled", wrap="word")
        self.log_box.pack(fill="both", expand=True, **pad)

    def browse(self):
        path = filedialog.askopenfilename(title="Choose your Excel file", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.excel_var.set(path)

    def on_count_change(self):
        try:
            n = int(self.count_var.get())
        except ValueError:
            n = 1
        n = max(1, min(10, n))
        self.count_var.set(str(n))
        if n != len(self.boxes):
            self.set_message_boxes(n)

    def set_message_boxes(self, n, texts=None):
        if texts is None:
            old = [b.get("1.0", "end").rstrip("\n") for b in self.boxes]
        else:
            old = texts
        for w in self.msg_frame.winfo_children():
            w.destroy()
        self.boxes = []
        for i in range(n):
            ttk.Label(self.msg_frame, text="Message " + str(i + 1)).grid(row=2 * i, column=0, sticky="w")
            t = tk.Text(self.msg_frame, height=4, width=88, wrap="word")
            t.grid(row=2 * i + 1, column=0, pady=(0, 6), sticky="ew")
            if i < len(old):
                t.insert("1.0", old[i])
            self.boxes.append(t)

    def collect(self):
        try:
            texts = [b.get("1.0", "end").strip() for b in self.boxes]
            data = {
                "excel_file": self.excel_var.get().strip(),
                "message_count": len(self.boxes),
                "messages": texts,
                "max_per_run": int(self.max_var.get()),
                "cooldown_hours": float(self.cool_var.get()),
                "gap_customers": float(self.gapc_var.get()),
                "gap_messages": float(self.gapm_var.get()),
                "skip_names": self.skip_var.get(),
                "test_mode": bool(self.test_var.get()),
                "name_col": self.name_var.get().strip(),
                "email_col": self.email_var.get().strip(),
                "phone_col": self.phone_var.get().strip(),
                "status_col": self.status_var.get().strip(),
            }
        except ValueError:
            messagebox.showerror("Check your settings", "Please type only numbers in the number boxes.")
            return None
        return data

    def write_log(self, text):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def start(self):
        data = self.collect()
        if data is None:
            return
        if not data["excel_file"] or not os.path.exists(data["excel_file"]):
            messagebox.showerror("Excel file", "Please choose your Excel file first (click Browse).")
            return
        for i, text in enumerate(data["messages"], start=1):
            if not text:
                messagebox.showerror("Messages", "Message " + str(i) + " is empty. Type something in it.")
                return
        if not data["test_mode"]:
            ok = messagebox.askyesno(
                "Real sending",
                "TEST MODE is OFF.\n\nThe bot will really send " + str(data["message_count"]) +
                " message(s) to each customer.\n\nIs your Excel file closed? Continue?")
            if not ok:
                return
        save_settings(data)
        self.s = data
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.write_log("---- Starting ----")
        self.runner = BotRunner(data, self.q)
        self.runner.start()

    def stop(self):
        if self.runner:
            self.runner.stop.set()
            self.runner.ask_event.set()
            self.write_log("Stopping after the current step...")

    def finish(self):
        self.start_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")

    def poll(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == "log":
                    self.write_log(data)
                elif kind == "ask":
                    messagebox.showinfo("Action needed", data)
                    if self.runner:
                        self.runner.ask_event.set()
                elif kind == "done":
                    self.finish()
        except queue.Empty:
            pass
        self.root.after(200, self.poll)

    def on_close(self):
        data = self.collect()
        if data:
            save_settings(data)
        if self.runner:
            self.runner.stop.set()
            self.runner.ask_event.set()
        self.root.destroy()


root = tk.Tk()
App(root)
root.mainloop()