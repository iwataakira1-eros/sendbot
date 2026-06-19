import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import uiautomation as auto
from openpyxl import load_workbook
from pynput import keyboard
from pynput.keyboard import Controller, Key

KEY_DELAY = 1.0
ROUND_DELAY = 1.0
START_DELAY = 1.0
COMPOSE_TARGET = "compose"
MAX_TABS_TO_COMPOSE = 100
REQUIRED_COLUMNS = ("email", "subject", "body")


class MailBot:
    def __init__(self):
        self.rows = []
        self.kb = Controller()
        self.worker = None
        self.stop_event = threading.Event()
        self.next_round = 1  # round to (re)start from; set on stop so Start resumes

        self.root = tk.Tk()
        self.root.title("Mail Bot")
        self.root.geometry("460x240")
        self.root.resizable(False, False)

        frm = ttk.Frame(self.root, padding=14)
        frm.pack(fill="both", expand=True)

        ttk.Button(frm, text="Select XLSX...", command=self.pick_xlsx).grid(row=0, column=0, sticky="w")
        self.file_label = ttk.Label(frm, text="No file selected", foreground="#666")
        self.file_label.grid(row=0, column=1, padx=(10, 0), sticky="w")

        ttk.Label(
            frm,
            text="Hotkeys:  Alt+S = start    Alt+E = stop",
            foreground="#444",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(14, 0))

        ttk.Label(
            frm,
            text="Focus the target window BEFORE pressing Alt+S.",
            foreground="#888",
        ).grid(row=2, column=0, columnspan=2, sticky="w")

        self.status_var = tk.StringVar(value="Idle")
        ttk.Label(frm, textvariable=self.status_var, foreground="#0a7").grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(14, 0)
        )

        btn_frame = ttk.Frame(frm)
        btn_frame.grid(row=4, column=0, columnspan=2, sticky="w", pady=(14, 0))
        ttk.Button(btn_frame, text="Start  (Alt+S)", command=self.start).pack(side="left")
        ttk.Button(btn_frame, text="Stop  (Alt+E)", command=self.stop).pack(side="left", padx=(10, 0))
        ttk.Button(btn_frame, text="Restart", command=self.restart).pack(side="left", padx=(10, 0))

        self.hotkeys = keyboard.GlobalHotKeys(
            {"<alt>+s": self.start, "<alt>+e": self.stop}
        )
        self.hotkeys.start()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def pick_xlsx(self):
        path = filedialog.askopenfilename(
            title="Select XLSX",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            row_iter = ws.iter_rows(values_only=True)
            try:
                header_row = next(row_iter)
            except StopIteration:
                header_row = ()
            header = [str(c).strip() if c is not None else "" for c in header_row]
            rows = []
            for raw in row_iter:
                if not raw or all(c is None or str(c).strip() == "" for c in raw):
                    continue
                row = {}
                for i, name in enumerate(header):
                    if not name:
                        continue
                    value = raw[i] if i < len(raw) else None
                    row[name] = "" if value is None else str(value)
                rows.append(row)
            wb.close()
        except Exception as e:
            messagebox.showerror("XLSX error", str(e))
            return

        if not rows:
            messagebox.showerror("XLSX error", "Sheet has no data rows.")
            return
        missing = [c for c in REQUIRED_COLUMNS if c not in header]
        if missing:
            messagebox.showerror(
                "XLSX error",
                f"Missing required column(s): {', '.join(missing)}.\n"
                f"Expected header columns: {', '.join(REQUIRED_COLUMNS)}.",
            )
            return

        self.rows = rows
        self.next_round = 1  # new file -> start fresh
        self.file_label.config(text=f"{Path(path).name}  ({len(rows)} rows)")

    def set_status(self, text):
        self.root.after(0, lambda: self.status_var.set(text))

    def start(self):
        if self.worker and self.worker.is_alive():
            return
        if not self.rows:
            messagebox.showwarning("No file", "Select an XLSX file first.")
            return

        n = len(self.rows)
        start_round = self.next_round
        if start_round < 1 or start_round > n:
            start_round = 1
            self.next_round = 1
        self.stop_event.clear()
        self.worker = threading.Thread(target=self.run_bot, args=(start_round, n), daemon=True)
        self.worker.start()

    def stop(self):
        if self.worker and self.worker.is_alive():
            self.stop_event.set()
            self.set_status("Stopping...")

    def restart(self):
        threading.Thread(target=self._restart, daemon=True).start()

    def _restart(self):
        if self.worker and self.worker.is_alive():
            self.stop_event.set()
            self.set_status("Restarting...")
            self.worker.join(timeout=5.0)
        self.next_round = 1  # Restart always begins from round 1
        self.root.after(0, self.start)

    def tap(self, key):
        self.kb.press(key)
        self.kb.release(key)
        time.sleep(KEY_DELAY)

    def tap_n(self, key, n):
        for _ in range(n):
            if self.stop_event.is_set():
                return False
            self.tap(key)
        return True

    def focused_name(self):
        try:
            el = auto.GetFocusedControl()
            return ((el.Name if el else "") or "").strip()
        except Exception:
            return ""

    def tab_until_compose(self):
        for i in range(MAX_TABS_TO_COMPOSE + 1):
            if self.stop_event.is_set():
                return False
            name = self.focused_name()
            if name.lower() == COMPOSE_TARGET:
                self.set_status(f"Compose focused after {i} tab(s)")
                return True
            if i == MAX_TABS_TO_COMPOSE:
                break
            self.tap(Key.tab)
        self.set_status(f"Compose not found within {MAX_TABS_TO_COMPOSE} tabs")
        return False

    def type_text(self, text):
        if text is None:
            return True
        for ch in str(text):
            if self.stop_event.is_set():
                return False
            self.kb.type(ch)
        time.sleep(KEY_DELAY * 2)
        return True

    def run_bot(self, start_round, n):
        if start_round > 1:
            self.set_status(f"Resuming at round {start_round}/{n} in {START_DELAY:.1f}s - focus target window, release Alt")
        else:
            self.set_status(f"Starting in {START_DELAY:.1f}s - focus target window, release Alt")
        time.sleep(START_DELAY)
        if self.stop_event.is_set():
            self.set_status(f"Stopped - press Start to resume at round {self.next_round}")
            return

        for i in range(start_round, n + 1):
            # Remember the in-progress round; if we stop now, Start resumes here.
            self.next_round = i
            if self.stop_event.is_set():
                self.set_status(f"Stopped - press Start to resume at round {i}")
                return
            row = self.rows[i - 1]
            self.set_status(f"Round {i}/{n}: tabbing to Compose...")
            if not self.tab_until_compose():
                return

            self.set_status(f"Round {i}/{n}: {row.get('email', '')}")
            self.tap(Key.enter)
            if not self.type_text(row.get("email")):
                break
            self.tap(Key.tab)
            self.tap(Key.tab)
            if not self.type_text(row.get("subject")):
                break
            self.tap(Key.tab)
            if not self.type_text(row.get("body")):
                break
            self.tap(Key.tab)
            self.tap(Key.enter)

            if i < n:
                time.sleep(ROUND_DELAY)

        if self.stop_event.is_set():
            self.set_status(f"Stopped - press Start to resume at round {self.next_round}")
        else:
            self.next_round = 1  # finished all rounds -> next Start begins fresh
            self.set_status(f"Done - {n} rounds")

    def on_close(self):
        self.stop_event.set()
        try:
            self.hotkeys.stop()
        except Exception:
            pass
        self.root.destroy()

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    MailBot().run()


