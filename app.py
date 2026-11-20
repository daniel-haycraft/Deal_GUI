"""
Desktop Tools
-------------
One window for every drag and drop automation. Pick the automation at the top,
drop a file, get the finished file saved next to the original.

Adding an automation: put a new .py file in the automations folder with

    NAME = "Shown in the dropdown"
    DROP_HINT = "Drop a ... file here"
    SCOPE = "the HubSpot scope it needs"

    def process_file(path, token, log):
        ...
        return out_path, stats

It shows up in the dropdown the next time the app opens. Nothing here changes.

Token: lives in a .env file next to this script as HUBSPOT_TOKEN=xxxx
(the app asks for it on first run and creates the file for you).

Run without the window:
    python app.py "Contact Matcher" path\\to\\file.xlsx
"""

import importlib
import os
import pkgutil
import sys
import threading
import traceback
from pathlib import Path

import automations
from shared.hubspot_client import APP_DIR, TokenError, load_token, save_token

APP_TITLE = "Desktop Tools"
ERROR_LOG = APP_DIR / "desktop_tools_error.log"


def load_automations():
    """Return ({NAME: module}, [problems]) for every usable file in automations/."""
    found, problems = {}, []
    for info in sorted(pkgutil.iter_modules(automations.__path__), key=lambda i: i.name):
        if info.name.startswith("_"):
            continue
        try:
            module = importlib.import_module(f"automations.{info.name}")
        except Exception as err:
            problems.append(f"Could not load automations/{info.name}.py: {err}")
            continue
        if hasattr(module, "NAME") and callable(getattr(module, "process_file", None)):
            found[module.NAME] = module
        else:
            problems.append(f"Skipped automations/{info.name}.py (needs NAME and process_file).")
    return found, problems


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
def run_gui():
    from tkinter import filedialog, messagebox
    import customtkinter as ctk
    from tkinterdnd2 import TkinterDnD, DND_FILES

    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")

    tools, problems = load_automations()

    class App(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self):
            super().__init__()
            self.TkdndVersion = TkinterDnD._require(self)

            self.title(APP_TITLE)
            self.geometry("640x580")
            self.minsize(520, 500)
            self.busy = False
            self.last_folder = None
            self.tool = None

            picker = ctk.CTkFrame(self, fg_color="transparent")
            picker.pack(fill="x", padx=20, pady=(20, 0))
            ctk.CTkLabel(
                picker, text="Automation", font=ctk.CTkFont(size=14, weight="bold")
            ).pack(side="left")
            self.picker = ctk.CTkOptionMenu(
                picker, values=list(tools) or ["None found"], command=self.pick, width=240
            )
            self.picker.pack(side="left", padx=(12, 0))

            self.drop_zone = ctk.CTkFrame(self, corner_radius=16, border_width=2)
            self.drop_zone.pack(fill="x", padx=20, pady=(14, 10))
            self.drop_label = ctk.CTkLabel(
                self.drop_zone, text="", font=ctk.CTkFont(size=18, weight="bold"), height=160
            )
            self.drop_label.pack(fill="both", expand=True, padx=10, pady=10)
            for widget in (self.drop_zone, self.drop_label):
                widget.bind("<Button-1>", lambda e: self.browse())

            self.log_box = ctk.CTkTextbox(self, wrap="word")
            self.log_box.pack(fill="both", expand=True, padx=20, pady=(0, 10))
            self.log_box.configure(state="disabled")

            buttons = ctk.CTkFrame(self, fg_color="transparent")
            buttons.pack(fill="x", padx=20, pady=(0, 20))
            self.open_btn = ctk.CTkButton(
                buttons, text="Open output folder", command=self.open_folder, state="disabled"
            )
            self.open_btn.pack(side="left")
            ctk.CTkButton(
                buttons, text="Change token", command=self.change_token,
                fg_color="transparent", border_width=1,
            ).pack(side="right")

            # Drops anywhere on the window count
            for widget in (self, self.drop_zone, self.drop_label):
                try:
                    widget.drop_target_register(DND_FILES)
                    widget.dnd_bind("<<Drop>>", self.on_drop)
                except Exception:
                    pass

            for problem in problems:
                self.log(problem)
            if tools:
                self.pick(self.picker.get())
                self.log("Ready. HubSpot is only read, never written to.")
            else:
                self.drop_label.configure(text="No automations found")
                self.log("Nothing to run. Check the automations folder.")

        # ---- helpers -------------------------------------------------------
        def log(self, message):
            def write():
                self.log_box.configure(state="normal")
                self.log_box.insert("end", message + "\n")
                self.log_box.see("end")
                self.log_box.configure(state="disabled")
            self.after(0, write)

        def hint(self):
            return f"{self.tool.DROP_HINT}\n\nor click to browse" if self.tool else ""

        def pick(self, name):
            self.tool = tools.get(name)
            self.drop_label.configure(text=self.hint())

        def ask_token(self):
            dialog = ctk.CTkInputDialog(
                title="HubSpot token",
                text="Paste your HubSpot private app / service key token.\n"
                     "It gets saved to a .env file next to this app.",
            )
            token = (dialog.get_input() or "").strip()
            if token:
                save_token(token)
            return token

        def change_token(self):
            if self.ask_token():
                self.log("Token saved.")

        def browse(self):
            if self.busy or not self.tool:
                return
            paths = filedialog.askopenfilenames(
                title=f"{self.tool.NAME}: pick file(s)", filetypes=[("Sheets", "*.xlsx *.csv")]
            )
            if paths:
                self.start(list(paths))

        def on_drop(self, event):
            if self.busy or not self.tool:
                return
            self.start(list(self.tk.splitlist(event.data)))

        def open_folder(self):
            if self.last_folder:
                os.startfile(self.last_folder)

        # ---- work ----------------------------------------------------------
        def start(self, paths):
            token = load_token() or self.ask_token()
            if not token:
                self.log("No token, nothing was processed.")
                return
            self.busy = True
            self.picker.configure(state="disabled")
            self.drop_label.configure(text="Working on it...")
            self.log(f"--- {self.tool.NAME} ---")
            threading.Thread(target=self.work, args=(self.tool, paths, token), daemon=True).start()

        def work(self, tool, paths, token):
            for path in paths:
                try:
                    out_path, _ = tool.process_file(path, token, self.log)
                    self.last_folder = str(Path(out_path).parent)
                    self.after(0, lambda: self.open_btn.configure(state="normal"))
                except TokenError as err:
                    self.log(f"Token problem: {err} Hit Change token and try again.")
                    break
                except Exception as err:
                    self.log(f"Could not process {Path(path).name}: {err}")
                self.log("")
            self.after(0, self.finish)

        def finish(self):
            self.busy = False
            self.picker.configure(state="normal")
            self.drop_label.configure(text=self.hint())

    try:
        App().mainloop()
    except Exception:
        ERROR_LOG.write_text(traceback.format_exc(), encoding="utf-8")
        try:
            messagebox.showerror(APP_TITLE, f"Something broke. See {ERROR_LOG.name}")
        except Exception:
            pass


if __name__ == "__main__":
    # Optional: python app.py "Loan Matcher" path\to\file.xlsx runs without the window
    if len(sys.argv) > 1:
        cli_tools, _ = load_automations()
        tool = cli_tools.get(sys.argv[1])
        if tool is None or len(sys.argv) < 3:
            sys.exit(f'Usage: python app.py "<automation>" <file> ...  Automations: {", ".join(cli_tools)}')
        cli_token = load_token()
        if not cli_token:
            sys.exit("No HUBSPOT_TOKEN found in .env")
        for arg in sys.argv[2:]:
            tool.process_file(arg, cli_token)
    else:
        run_gui()
