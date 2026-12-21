"""
Appends rows to a Google Sheet so there is a running log to look back on.

Needs two things next to app.py:

  - service_account.json   the Google service account key (never commit it)
  - a line in .env         LOAN_IMPORT_SHEET_ID=<the id from the sheet's URL>

The sheet has to be shared with the service account's client_email as Editor.
"""

import os

from shared.hubspot_client import APP_DIR, ENV_PATH

KEY_FILE = APP_DIR / "service_account.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


class GoogleLogError(Exception):
    """The Google Sheet could not be written to. The message says why."""


def read_env(name):
    value = os.environ.get(name, "").strip()
    if value:
        return value
    if ENV_PATH.exists():
        for line in ENV_PATH.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line.startswith(name):
                _, _, value = line.partition("=")
                return value.strip().strip('"').strip("'")
    return ""


def _open(sheet_id_name):
    sheet_id = read_env(sheet_id_name)
    if not sheet_id:
        raise GoogleLogError(f"no {sheet_id_name}= line in the .env file")
    if not KEY_FILE.exists():
        raise GoogleLogError(f"{KEY_FILE.name} is not in the app folder")
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError:
        raise GoogleLogError("gspread is not installed (pip install -r requirements.txt)")
    try:
        creds = Credentials.from_service_account_file(str(KEY_FILE), scopes=SCOPES)
        return gspread.authorize(creds).open_by_key(sheet_id)
    except Exception as err:
        raise GoogleLogError(
            f"could not open the sheet ({type(err).__name__}). Check the sheet id and that the "
            "sheet is shared with the service account email as Editor"
        )


def append_rows(tab, header, rows, sheet_id_name="LOAN_IMPORT_SHEET_ID"):
    """
    Add rows to the bottom of a tab, creating the tab and its header row the
    first time. Values go in as plain text, so nothing is treated as a formula.
    """
    if not rows:
        return 0
    book = _open(sheet_id_name)
    try:
        try:
            ws = book.worksheet(tab)
        except Exception:
            ws = book.add_worksheet(title=tab, rows=1000, cols=max(len(header), 10))
        if not ws.row_values(1):
            ws.append_row(header, value_input_option="RAW")
        ws.append_rows(
            [["" if v is None else str(v) for v in row] for row in rows],
            value_input_option="RAW", insert_data_option="INSERT_ROWS",
        )
    except GoogleLogError:
        raise
    except Exception as err:
        raise GoogleLogError(f"could not write to the {tab} tab ({type(err).__name__}: {err})")
    return len(rows)
