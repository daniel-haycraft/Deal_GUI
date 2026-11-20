# Desktop Tools

One drag and drop window for CF1's HubSpot sheet automations. Pick an automation, drop a file, and the finished file is saved next to the original. HubSpot is only read, never written to.

## What you need

- Windows
- [Python 3.10 or newer](https://www.python.org/downloads/) (check "Add python.exe to PATH" during install)
- A HubSpot token with the `crm.objects.deals.read` and `crm.objects.contacts.read` scopes (ask Daniel if you don't have one)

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

## What's in the repo

| File | What it is |
| --- | --- |
| `Desktop Tools.bat` | Double-click launcher |
| `app.py` | The window: dropdown, drop zone, log |
| `automations/` | One file per automation |
| `shared/hubspot_client.py` | Token handling and read-only HubSpot search, used by every automation |
| `shared/sheets.py` | Reading and writing .xlsx and .csv, used by every automation |
| `requirements.txt` | The packages the app needs |

## Adding an automation

Add one .py file to `automations/` with a `NAME`, a `DROP_HINT`, a `SCOPE`, and a `process_file(path, token, log)` function that returns `(output path, stats)`. It shows up in the dropdown the next time the app opens. Use `contact_matcher.py` as the template.

## Troubleshooting

- **"Token problem" in the log:** the token is wrong or missing the scope named in the message. Click **Change token** and paste a new one.
- **"Could not save":** the output file is open in Excel. Close it and drop the file again.
- **Window never opens:** make sure Python is installed and on PATH, then check for `desktop_tools_error.log` in the folder.
- **"No module named ..." error:** run `pip install -r requirements.txt` from the project folder.

Never share or commit the `.env` file. It holds your HubSpot token.
