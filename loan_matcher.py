"""
Loan Matcher
------------
Drop a loan .xlsx on the window. For every row it looks up the loan number
against the HubSpot deal property `loan_code` (read only), then saves a new
import-ready file next to the original:

  - Record ID        first column, blank if no match or more than one match
  - SourceType General renamed to Source 2.0
  - Pipeline         always "Sales Pipeline"
  - Stage            "Closed Won - Broker" if the Broker column has a value,
                     otherwise "Closed Won - No Broker"
  - Contact Owner / First Name / Last Name / Phone Number / Email
                     copies of the originals, added at the end
  - Association Label always "Primary Borrower"

Nothing is ever written to HubSpot.

Token: lives in a .env file next to this script as HUBSPOT_TOKEN=xxxx
(the app asks for it on first run and creates the file for you).
Needs the crm.objects.deals.read scope.

Package later with:
  pyinstaller --onefile --windowed --collect-all customtkinter --collect-all tkinterdnd2 loan_matcher.py
"""

import os
import re
import sys
import time
import threading
import traceback
from pathlib import Path

import pandas as pd
import requests

# ----------------------------------------------------------------------------
# Settings (edit these if anything changes in HubSpot)
# ----------------------------------------------------------------------------
LOAN_PROPERTY = "loan_code"
PIPELINE_VALUE = "Sales Pipeline"
STAGE_BROKER = "Closed Won - Broker"
STAGE_NO_BROKER = "Closed Won - No Broker"
ASSOCIATION_LABEL = "Primary Borrower"
DEAL_NAME = "{loan_code} - {address}"
PROGRAM_TYPE = "CF Advantage"
OUTPUT_SUFFIX = "_hubspot_ready"

SEARCH_URL = "https://api.hubapi.com/crm/v3/objects/deals/search"
CHUNK_SIZE = 100          # loan numbers per search request
SEARCH_PAUSE = 0.3        # seconds between search calls (search API is rate limited)

# Header aliases, compared after normalizing (lowercase, "#" -> "number",
# everything that is not a letter or digit removed)
LOAN_HEADERS = {"loannumber", "loanno", "loannum"}
BROKER_HEADERS = {"broker"}
ADDRESS_HEADERS = {"propertyaddress", "address"}
SOURCE_HEADERS = {"sourcetypegeneral"}
SOURCE_NEW_NAME = "Source 2.0"

# new column name -> acceptable source headers
COPY_COLUMNS = {
    "Contact Owner": {"originatedby", "originatedbyname"},
    "First Name": {"borrowerfirstname"},
    "Last Name": {"borrowerlastname"},
    "Phone Number": {"borrowerphonenumber", "borrowerphone", "phonenumber"},
    "Email": {"signeremailaddress", "signeremail", "borroweremail"},
}

# Folder the script (or packaged exe) lives in
if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).parent
else:
    APP_DIR = Path(__file__).resolve().parent
ENV_PATH = APP_DIR / ".env"


# ----------------------------------------------------------------------------
# Token handling
# ----------------------------------------------------------------------------
def load_token():
    token = os.environ.get("HUBSPOT_TOKEN", "").strip()
    if token:
        return token
    if ENV_PATH.exists():
        for line in ENV_PATH.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line.startswith("HUBSPOT_TOKEN"):
                _, _, value = line.partition("=")
                return value.strip().strip('"').strip("'")
    return ""


def save_token(token):
    lines = []
    if ENV_PATH.exists():
        lines = [
            l for l in ENV_PATH.read_text(encoding="utf-8").splitlines()
            if not l.strip().startswith("HUBSPOT_TOKEN")
        ]
    lines.append(f"HUBSPOT_TOKEN={token.strip()}")
    ENV_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ----------------------------------------------------------------------------
# Sheet helpers
# ----------------------------------------------------------------------------
def norm_header(name):
    text = str(name).lower().replace("#", "number")
    return re.sub(r"[^a-z0-9]", "", text)


def find_column(columns, aliases):
    for col in columns:
        if norm_header(col) in aliases:
            return col
    return None


def norm_loan(value):
    """Turn whatever Excel gave us (int, float, text) into a clean string."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    return text


def is_blank(value):
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip() == ""


def read_loan_sheet(path):
    """Return (dataframe, sheet name, loan column). Handles .xlsx and .csv."""
    if Path(path).suffix.lower() == ".csv":
        try:
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="cp1252")
        loan_col = find_column(df.columns, LOAN_HEADERS)
        if loan_col is None:
            raise ValueError('Could not find a "Loan #" or "Loan Number" column.')
        return df, "csv", loan_col
    book = pd.ExcelFile(path)
    for sheet in book.sheet_names:
        df = book.parse(sheet)
        loan_col = find_column(df.columns, LOAN_HEADERS)
        if loan_col is not None:
            return df, sheet, loan_col
    raise ValueError('Could not find a "Loan #" or "Loan Number" column in any sheet.')


# ----------------------------------------------------------------------------
# HubSpot lookup (read only)
# ----------------------------------------------------------------------------
class TokenError(Exception):
    pass


def _search(token, body):
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    for attempt in range(6):
        resp = requests.post(SEARCH_URL, headers=headers, json=body, timeout=30)
        if resp.status_code == 429 or resp.status_code >= 500:
            time.sleep(1.5 * (attempt + 1))
            continue
        return resp
    return resp


def _collect(token, filters, found):
    """Run one search (with paging) and add results to found: {loan: [record ids]}."""
    after = None
    while True:
        body = {
            "filterGroups": [{"filters": filters}],
            "properties": [LOAN_PROPERTY],
            "limit": 100,
        }
        if after:
            body["after"] = after
        resp = _search(token, body)
        if resp.status_code in (401, 403):
            raise TokenError(
                "HubSpot rejected the token (check it is valid and has crm.objects.deals.read)."
            )
        if resp.status_code != 200:
            return resp
        data = resp.json()
        for deal in data.get("results", []):
            key = norm_loan(deal.get("properties", {}).get(LOAN_PROPERTY)).lower()
            if key:
                found.setdefault(key, [])
                if deal["id"] not in found[key]:
                    found[key].append(deal["id"])
        after = data.get("paging", {}).get("next", {}).get("after")
        time.sleep(SEARCH_PAUSE)
        if not after:
            return resp


def lookup_deals(token, loan_numbers, log=print):
    """Return {loan number (lowercase): [deal record ids]} for every loan found in HubSpot."""
    unique = sorted({n.lower() for n in loan_numbers if n})
    found = {}
    for start in range(0, len(unique), CHUNK_SIZE):
        chunk = unique[start:start + CHUNK_SIZE]
        log(f"Looking up loans {start + 1} to {start + len(chunk)} of {len(unique)}...")
        resp = _collect(
            token,
            [{"propertyName": LOAN_PROPERTY, "operator": "IN", "values": chunk}],
            found,
        )
        if resp.status_code != 200:
            # Batch search was refused, fall back to one loan at a time
            log(f"Batch lookup failed ({resp.status_code}), switching to one at a time...")
            for value in chunk:
                single = _collect(
                    token,
                    [{"propertyName": LOAN_PROPERTY, "operator": "EQ", "value": value}],
                    found,
                )
                if single.status_code != 200:
                    raise RuntimeError(
                        f"HubSpot search failed ({single.status_code}): {single.text[:300]}"
                    )
    return found


# ----------------------------------------------------------------------------
# The actual transform
# ----------------------------------------------------------------------------
def build_output(df, loan_col, found, log=print):
    """Return (new dataframe, stats dict). `found` comes from lookup_deals."""
    out = df.copy()
    stats = {"rows": len(out), "matched": 0, "no_match": 0, "multiple": 0, "no_loan": 0}

    # Record ID, front and center
    record_ids = []
    for value in out[loan_col]:
        loan = norm_loan(value).lower()
        ids = found.get(loan, []) if loan else []
        if not loan:
            stats["no_loan"] += 1
            record_ids.append("")
        elif len(ids) == 1:
            stats["matched"] += 1
            record_ids.append(ids[0])
        elif len(ids) > 1:
            stats["multiple"] += 1
            record_ids.append("")
        else:
            stats["no_match"] += 1
            record_ids.append("")
    out.insert(0, "Record ID", record_ids)

    # Pipeline + Stage
    out["Pipeline"] = PIPELINE_VALUE
    broker_col = find_column(df.columns, BROKER_HEADERS)
    if broker_col is None:
        log('Heads up: no "Broker" column found, every row got the No Broker stage.')
        out["Stage"] = STAGE_NO_BROKER
    else:
        out["Stage"] = [
            STAGE_NO_BROKER if is_blank(v) else STAGE_BROKER for v in df[broker_col]
        ]

        # Deal Name + Program Type
    address_col = find_column(df.columns, ADDRESS_HEADERS)
    if address_col is None:
        log('Heads up: no "Property Address" column found, Deal Name only has the loan number.')
    deal_names = []
    for i in range(len(df)):
        loan = norm_loan(df[loan_col].iloc[i])
        address = "" if address_col is None or is_blank(df[address_col].iloc[i]) \
            else str(df[address_col].iloc[i]).strip()
        if loan and address:
            deal_names.append(DEAL_NAME.format(loan_code=loan, address=address))
        elif loan:
            deal_names.append(f"{loan}")
        else:
            deal_names.append("")
    out["Deal Name"] = deal_names
    out["Program Type"] = PROGRAM_TYPE

    # Copies at the end
    for new_name, aliases in COPY_COLUMNS.items():
        source = find_column(df.columns, aliases)
        if source is None:
            log(f'Heads up: no source column found for "{new_name}", left it blank.')
            out[new_name] = ""
        else:
            out[new_name] = df[source]

    out["Association Label"] = ASSOCIATION_LABEL

    # Rename SourceType General -> Source 2.0
    source_col = find_column(df.columns, SOURCE_HEADERS)
    if source_col is None:
        log('Heads up: no "SourceType General" column found to rename.')
    else:
        out = out.rename(columns={source_col: SOURCE_NEW_NAME})

    return out, stats


def process_file(path, token, log=print):
    path = Path(path)
    if path.suffix.lower() not in (".xlsx", ".csv"):
        raise ValueError("Only .xlsx and .csv files are supported.")

    log(f"Reading {path.name}...")
    df, sheet, loan_col = read_loan_sheet(path)
    log(f'Sheet "{sheet}": {len(df)} rows, loan column is "{loan_col}".')

    loans = [norm_loan(v) for v in df[loan_col]]
    found = lookup_deals(token, loans, log)
    out, stats = build_output(df, loan_col, found, log)

    is_csv = path.suffix.lower() == ".csv"
    out_path = path.with_name(f"{path.stem}{OUTPUT_SUFFIX}{'.csv' if is_csv else '.xlsx'}")
    try:
        if is_csv:
            out.to_csv(out_path, index=False, encoding="utf-8-sig")
        else:
            with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
                out.to_excel(writer, index=False, sheet_name="Sheet1")
                # Show date columns as plain dates instead of date + 00:00:00
                ws = writer.sheets["Sheet1"]
                for idx, col in enumerate(out.columns, start=1):
                    if pd.api.types.is_datetime64_any_dtype(out[col]):
                        for row in range(2, len(out) + 2):
                            ws.cell(row=row, column=idx).number_format = "mm/dd/yyyy"
    except PermissionError:
        raise PermissionError(
            f"Could not save {out_path.name}. Close it in Excel and drop the file again."
        )

    blank = stats["no_match"] + stats["multiple"] + stats["no_loan"]
    log(
        f"Done. {stats['matched']} of {stats['rows']} rows got a Record ID, {blank} left blank "
        f"({stats['no_match']} no match, {stats['multiple']} multiple deals, "
        f"{stats['no_loan']} missing loan number)."
    )
    log(f"Saved: {out_path}")
    return out_path, stats


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
def run_gui():
    from tkinter import filedialog, messagebox
    import customtkinter as ctk
    from tkinterdnd2 import TkinterDnD, DND_FILES

    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")

    class App(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self):
            super().__init__()
            self.TkdndVersion = TkinterDnD._require(self)

            self.title("Loan Matcher")
            self.geometry("640x520")
            self.minsize(520, 440)
            self.busy = False
            self.last_folder = None

            self.drop_zone = ctk.CTkFrame(self, corner_radius=16, border_width=2)
            self.drop_zone.pack(fill="x", padx=20, pady=(20, 10))
            self.drop_label = ctk.CTkLabel(
                self.drop_zone,
                text="Drop a loan .xlsx or .csv file here\n\nor click to browse",
                font=ctk.CTkFont(size=18, weight="bold"),
                height=160,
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

            self.log("Ready. HubSpot is only read, never written to.")

        # ---- helpers -------------------------------------------------------
        def log(self, message):
            def write():
                self.log_box.configure(state="normal")
                self.log_box.insert("end", message + "\n")
                self.log_box.see("end")
                self.log_box.configure(state="disabled")
            self.after(0, write)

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
            if self.busy:
                return
            paths = filedialog.askopenfilenames(
                title="Pick loan sheet(s)", filetypes=[("Loan sheets", "*.xlsx *.csv")]
            )
            if paths:
                self.start(list(paths))

        def on_drop(self, event):
            if self.busy:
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
            self.drop_label.configure(text="Working on it...")
            threading.Thread(target=self.work, args=(paths, token), daemon=True).start()

        def work(self, paths, token):
            for path in paths:
                try:
                    out_path, _ = process_file(path, token, self.log)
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
            self.drop_label.configure(text="Drop a loan .xlsx or .csv file here\n\nor click to browse")

    try:
        App().mainloop()
    except Exception:
        (APP_DIR / "loan_matcher_error.log").write_text(traceback.format_exc(), encoding="utf-8")
        try:
            messagebox.showerror("Loan Matcher", "Something broke. See loan_matcher_error.log")
        except Exception:
            pass


if __name__ == "__main__":
    # Optional: python loan_matcher.py path\to\file.xlsx runs without the window
    if len(sys.argv) > 1:
        cli_token = load_token()
        if not cli_token:
            sys.exit("No HUBSPOT_TOKEN found in .env")
        for arg in sys.argv[1:]:
            process_file(arg, cli_token)
    else:
        run_gui()
