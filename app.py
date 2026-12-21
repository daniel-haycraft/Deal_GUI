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

Two optional extras:

    def process_files(paths, token, log):
        an automation that needs several files at once gets every dropped
        file in one call instead of one call per file.

    stats["confirm"] = {"label": ..., "question": ..., "action": callable}
        the app shows a button with that label and only calls action(log)
        after the user clicks it and answers yes. This is how the Loan
        Importer previews first and writes second.

Token: lives in a .env file next to this script as HUBSPOT_TOKEN=xxxx
(the app asks for it on first run and creates the file for you).

Run without the window:
    python app.py "Contact Matcher" path\\to\\file.xlsx
    python app.py "Loan Importer" loans.xlsx borrowers.xlsx brokers.xlsx          (preview only)
    python app.py "Loan Importer" loans.xlsx borrowers.xlsx brokers.xlsx --run    (preview, then write)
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
            self.pending = None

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
            self.confirm_btn = ctk.CTkButton(
                buttons, text="", command=self.confirm, fg_color="#b3541e", hover_color="#8f4318"
            )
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
                self.log("Ready. The matchers only read HubSpot. The Loan Importer writes, "
                         "and only after you click Run import.")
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
            self.clear_pending()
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
            self.clear_pending()
            self.busy = True
            self.picker.configure(state="disabled")
            self.drop_label.configure(text="Working on it...")
            self.log(f"--- {self.tool.NAME} ---")
            threading.Thread(target=self.work, args=(self.tool, paths, token), daemon=True).start()

        def work(self, tool, paths, token):
            # An automation with process_files gets every dropped file in one call
            together = hasattr(tool, "process_files")
            for batch in ([paths] if together else [[p] for p in paths]):
                try:
                    if together:
                        out_path, stats = tool.process_files(batch, token, self.log)
                    else:
                        out_path, stats = tool.process_file(batch[0], token, self.log)
                    self.last_folder = str(Path(out_path).parent)
                    self.after(0, lambda: self.open_btn.configure(state="normal"))
                    if isinstance(stats, dict) and stats.get("confirm"):
                        self.after(0, lambda c=stats["confirm"]: self.offer(c))
                except TokenError as err:
                    self.log(f"Token problem: {err} Hit Change token and try again.")
                    break
                except Exception as err:
                    self.log(f"Could not process {', '.join(Path(p).name for p in batch)}: {err}")
                self.log("")
            self.after(0, self.finish)

        # ---- confirm step (only automations that ask for it) ----------------
        def offer(self, confirm):
            self.pending = confirm
            self.confirm_btn.configure(text=confirm["label"])
            self.confirm_btn.pack(side="left", padx=(12, 0))

        def clear_pending(self):
            self.pending = None
            self.confirm_btn.pack_forget()

        def confirm(self):
            if self.busy or not self.pending:
                return
            if not messagebox.askyesno(APP_TITLE, self.pending["question"]):
                return
            action = self.pending["action"]
            self.clear_pending()
            self.busy = True
            self.picker.configure(state="disabled")
            self.drop_label.configure(text="Working on it...")
            threading.Thread(target=self.run_pending, args=(action,), daemon=True).start()

        def run_pending(self, action):
            try:
                out_path, _ = action(self.log)
                self.last_folder = str(Path(out_path).parent)
            except TokenError as err:
                self.log(f"Token problem: {err} Hit Change token and try again.")
            except Exception as err:
                self.log(f"Stopped: {err}")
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
        args = [a for a in sys.argv[1:] if a != "--run"]
        tool = cli_tools.get(args[0])
        if tool is None or len(args) < 2:
            sys.exit(f'Usage: python app.py "<automation>" <file> ...  Automations: {", ".join(cli_tools)}')
        cli_token = load_token()
        if not cli_token:
            sys.exit("No HUBSPOT_TOKEN found in .env")
        if hasattr(tool, "process_files"):
            _, cli_stats = tool.process_files(args[1:], cli_token)
            if "--run" in sys.argv and cli_stats.get("confirm"):
                cli_stats["confirm"]["action"](print)
        else:
            for arg in args[1:]:
                tool.process_file(arg, cli_token)
    else:
        run_gui()
