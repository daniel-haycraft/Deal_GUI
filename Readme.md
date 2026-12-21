# Desktop Tools

One drag and drop window for CF1's HubSpot sheet automations. Pick an automation, drop a file, and the finished file is saved next to the original. The matchers only read HubSpot. The Loan Importer is the one automation that writes, and only after you click **Run import**.

## What you need

- Windows
- [Python 3.10 or newer](https://www.python.org/downloads/) (check "Add python.exe to PATH" during install)
- A HubSpot token with the `crm.objects.deals.read` and `crm.objects.contacts.read` scopes (ask Daniel if you don't have one)
- For the Loan Importer only: the token also needs `crm.objects.deals.write`, `crm.objects.contacts.write` and `crm.objects.owners.read`, plus the Google Sheet setup below

## Setup

1. On this repo's GitHub page, click the green **Code** button, then **Download ZIP**, and unzip it anywhere.
2. Double-click **Desktop Tools.bat**. The first run installs everything listed in `requirements.txt`, so give it a minute. After that it opens right away.
3. Drop your first file on the window. It will ask for your HubSpot token once and save it to a `.env` file in the same folder.

## Using it

1. Double-click **Desktop Tools.bat**.
2. Pick the automation in the dropdown at the top.
3. Drag an .xlsx or .csv onto the window (or click to browse).
4. Click **Open output folder** to jump to the finished file.

## Automations

### Loan Matcher

Matches a loan sheet to HubSpot deals by loan number (deal property `loan_code`). The sheet needs a `Loan #` or `Loan Number` column. Output is saved as `<name>_hubspot_ready`.

| Column | Value |
| --- | --- |
| Record ID | First column. Blank only if the loan has no deal match. If more than one deal matches, the most recently updated deal is used |
| Match Note | Second column. Lists the other deal IDs when more than one deal matched. Skip it when importing |
| Source 2.0 | `SourceType General`, renamed |
| Pipeline | Sales Pipeline |
| Stage | Closed Won - Broker if the Broker column has a value, otherwise Closed Won - No Broker |
| Deal Name | Built from the loan number and property address |
| Program Type | CF Advantage |
| Contact Owner, First Name, Last Name, Phone Number, Email | Copies of Originated By, Borrower First Name, Borrower Last Name, Borrower Phone #, Signer Email |
| Association Label | Primary Borrower |

### Contact Matcher

Matches a contact export to HubSpot contacts by phone. It checks `Phone 1` and `Phone 2` (Phone 3 is ignored) against each contact's Phone Number and Mobile Phone Number, compared on the last 10 digits so formatting does not matter. Output is saved as `<name>_matched`.

| Column | Value |
| --- | --- |
| Record ID | First column. Blank if no contact matched. If more than one contact matches, the most recently updated contact is used |
| Match Note | Second column. Lists the other contact IDs when more than one matched. Skip it when importing |

Every other column is left as is.

### Loan Importer

Does the closed loan import through the HubSpot API, so nothing is imported by hand. Drop the closed loan file together with the borrower and broker files (three files, or one workbook with three tabs). It tells them apart by their headers.

The drop never writes. It saves `<closed loan file>_import_preview.xlsx` with what it is about to do and shows the totals. HubSpot is only written to after you click **Run import** and answer yes.

| Step | What it does |
| --- | --- |
| Match | Looks up each loan number against the deal property `loan_code`. A match is updated, no match creates a deal in the Sales Pipeline. If more than one deal matches, the most recently updated one is used and the loan is listed for review |
| Stage | Closed won - Broker when the loan has a broker, otherwise Closed won - No Broker. A matched deal that is already past closed won (Paid Off, Extension Pending and so on) keeps its stage |
| Program Type | Always CF Advantage |
| Contacts | Found by email. Missing ones are created with Customer Type Borrower or Broker. Existing ones are left alone, except on a brokered loan: borrowers get Contact Type and Sales Lead Source set to Broker's Client, and the broker gets Contact Type Broker |
| Associations | Main borrower on the closed loan file is Primary Borrower, rows in the borrower file are Borrower, rows in the broker file are Broker. Labels already on the deal are kept |
| Dropdowns | Every dropdown value is checked against HubSpot first. A value HubSpot does not have is left blank and listed for review instead of failing the loan |
| Skipped | DSCR loans, deals sitting in the Long Term/DSCR pipeline, rows with no loan number, and contacts with no usable email. All of them are listed for review |

After a run, every contact that had to be created is added to the Google Sheet tab **Created Contacts**, and everything that needs a look goes to the tab **Needs Review**. If the sheet cannot be reached, the same two tabs are saved next to the closed loan file as `<name>_import_results.xlsx`.

**Google Sheet setup (one time)**

1. Put the Google service account key in this folder, named `service_account.json`.
2. Share the Google Sheet with the `client_email` from that file, as Editor.
3. Add a line to the `.env` file: `LOAN_IMPORT_SHEET_ID=<the id from the sheet's URL>`

The column mapping and every HubSpot id the importer uses are in the settings block at the top of `automations/loan_importer.py`.

## What's in the repo

| File | What it is |
| --- | --- |
| `Desktop Tools.bat` | Double-click launcher |
| `app.py` | The window: dropdown, drop zone, log |
| `automations/` | One file per automation |
| `shared/hubspot_client.py` | Token handling and read-only HubSpot search, used by every automation |
| `shared/sheets.py` | Reading and writing .xlsx and .csv, used by every automation |
| `shared/hubspot_write.py` | The HubSpot calls only the Loan Importer uses: settings lookups, creates, updates and association labels |
| `shared/google_log.py` | Appends rows to the Google Sheet log |
| `requirements.txt` | The packages the app needs |

## Adding an automation

Add one .py file to `automations/` with a `NAME`, a `DROP_HINT`, a `SCOPE`, and a `process_file(path, token, log)` function that returns `(output path, stats)`. It shows up in the dropdown the next time the app opens. Use `contact_matcher.py` as the template.

An automation that needs several files at once can also define `process_files(paths, token, log)`. One that should ask before it acts can return `stats["confirm"]` with a `label`, a `question` and an `action`. `loan_importer.py` uses both.

## Troubleshooting

- **"Token problem" in the log:** the token is wrong or missing the scope named in the message. Click **Change token** and paste a new one.
- **"Could not save":** the output file is open in Excel. Close it and drop the file again.
- **Window never opens:** make sure Python is installed and on PATH, then check for `desktop_tools_error.log` in the folder.
- **"No module named ..." error:** run `.venv\Scripts\python.exe -m pip install -r requirements.txt` from the project folder.
- **"The Google Sheet was not updated":** the message says why (no sheet id in `.env`, no `service_account.json`, or the sheet is not shared with the service account). Nothing is lost, the log is saved next to the closed loan file instead.
- **"The token cannot write":** the token is missing the write scopes listed under What you need.

Never share or commit the `.env` file or `service_account.json`. They hold your HubSpot token and your Google key. This repo is public, so check `git status` before every push.
