# Loan Matcher

Drop a loan sheet (.xlsx) on the window and get back an import-ready file for HubSpot. It looks up each loan number against the deal property `loan_code` and adds the deal Record ID. HubSpot is only read, never written to.

## What you need

- Windows
- [Python 3.10 or newer](https://www.python.org/downloads/) (check "Add python.exe to PATH" during install)
- A HubSpot token with the `crm.objects.deals.read` scope (ask Daniel if you don't have one)

## Setup

1. On this repo's GitHub page, click the green **Code** button, then **Download ZIP**, and unzip it anywhere.
2. Double-click **Loan Matcher.bat**. The first run installs everything listed in `requirements.txt`, so give it a minute. After that it opens right away.
3. Drop your first file on the window. It will ask for your HubSpot token once and save it to a `.env` file in the same folder.

## Using it

1. Double-click **Loan Matcher.bat**.
2. Drag a loan .xlsx onto the window (or click to browse).
3. The finished file is saved next to the original as `<name>_hubspot_ready.xlsx`. Click **Open output folder** to jump to it.

The sheet needs a `Loan #` or `Loan Number` column.

## What the output adds

| Column | Value |
| --- | --- |
| Record ID | First column. Blank if the loan has no deal match or matches more than one deal |
| Source 2.0 | `SourceType General`, renamed |
| Pipeline | Sales Pipeline |
| Stage | Closed Won - Broker if the Broker column has a value, otherwise Closed Won - No Broker |
| Deal Name | Built from the loan number and property address |
| Program Type | CF Advantage |
| Contact Owner, First Name, Last Name, Phone Number, Email | Copies of Originated By, Borrower First Name, Borrower Last Name, Borrower Phone #, Signer Email |
| Association Label | Primary Borrower |

Everything else in the row is left as is.

## What's in the repo

| File | What it is |
| --- | --- |
| `loan_matcher.py` | The app |
| `Loan Matcher.bat` | Double-click launcher |
| `requirements.txt` | The packages the app needs |
| `README.md` | This file |

## Requirements

`requirements.txt` holds the five packages the app uses. pip pulls in anything else they depend on.

```
customtkinter==6.0.0
tkinterdnd2==0.7.0
pandas==2.3.3
openpyxl==3.1.5
requests==2.32.5
```

The launcher handles the install for you. To set it up by hand instead (for example to work on the code):

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python loan_matcher.py
```

If you add a package to the app, add it to `requirements.txt` too.

## Troubleshooting

- **"Token problem" in the log:** the token is wrong or missing the deals read scope. Click **Change token** and paste a new one.
- **"Could not save":** the output file is open in Excel. Close it and drop the file again.
- **Window never opens:** make sure Python is installed and on PATH, then check for `loan_matcher_error.log` in the folder.
- **"No module named ..." error:** run `pip install -r requirements.txt` from the project folder.

Never share or commit the `.env` file. It holds your HubSpot token.