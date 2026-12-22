"""
Loan Importer
-------------
Drop the closed loan file together with the borrower and broker files (three
files, or one workbook with three tabs). It does the whole import through the
HubSpot API, so nothing has to be imported by hand:

  1. Matches every loan to a deal on the deal property `loan_code`.
     Match    -> the deal is updated.
     No match -> a deal is created in the Sales Pipeline.
     Stage is Closed won - Broker when the loan has a broker, otherwise
     Closed won - No Broker. Program Type is always CF Advantage.
  2. Finds every borrower and broker by email. Missing contacts are created.
     Existing contacts are left alone, with one exception: on a brokered loan
     the borrowers get Contact Type and Sales Lead Source set to Broker's
     Client and the broker gets Contact Type Broker.
  3. Associates them to the deal:
       main borrower on the closed loan file -> Primary Borrower
       rows in the borrower file             -> Borrower
       rows in the broker file               -> Broker
     The closed loan file decides who the Primary Borrower is. If the deal
     already has a different one, that contact stays on the deal as Borrower.

It never writes on the drop. The drop builds a preview file next to the closed
loan file and shows the totals. HubSpot is only written to after Run import.

After a run, every contact that had to be created is added to the Google
Sheet log (tab "Created Contacts"), and anything that needs a look goes to the
tab "Needs Review". See shared/google_log.py for the two things that needs.
"""

import numbers
import re
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import pandas as pd

from shared import google_log
from shared import hubspot_write as hs
from shared.hubspot_client import SearchError, TokenError, pick_most_recent, search_all
from shared.sheets import SUPPORTED, clean_text, is_blank, norm_header

# ----------------------------------------------------------------------------
# What the app shows
# ----------------------------------------------------------------------------
NAME = "Loan Importer"
DROP_HINT = "Drop the closed loan, borrower and broker files here\n(all together, .xlsx or .csv)"
SCOPE = "crm.objects.deals.write, crm.objects.contacts.write, crm.objects.owners.read"

# ----------------------------------------------------------------------------
# Settings (edit these if anything changes in HubSpot)
# ----------------------------------------------------------------------------
PORTAL_ID = "6624066"                    # only used to build links in the log
LOAN_PROPERTY = "loan_code"
PIPELINE_ID = "default"                  # Sales Pipeline
STAGE_BROKER = "2292223"                 # Closed won - Broker
STAGE_NO_BROKER = "closedwon"            # Closed won - No Broker
STAGE_NAMES = {STAGE_BROKER: "Closed won - Broker", STAGE_NO_BROKER: "Closed won - No Broker"}
LEAVE_ALONE_PIPELINES = {"16525118": "Long Term/DSCR"}   # matched deals here are not touched
# A matched deal already in one of these stages keeps its stage (fields still update),
# so a loan that is already past closed won is never pulled back. Empty the dict to turn this off.
KEEP_STAGE = {
    "69022645": "Closed - Not CF1 Serviced", "34771849": "Extension Pending", "28864265": "Paid Off",
    "33577330": "In Default", "33577331": "Brought Current", "47799352": "BK - DNC", "55587413": "REO",
}
SKIP_LOAN_TYPES = {"dscr"}               # rows with this Loan Type are not imported yet
PROGRAM_PROPERTY = "application_pipeline"
PROGRAM_TYPE = "CF Advantage"
DEAL_NAME = "{loan_code} - {address}"
ACCOUNT_UTC_OFFSET = -7                  # Arizona, no daylight saving. Keeps dates on the right day.
CHUNK_SIZE = 100                         # loan numbers per search request
NO_BROKER_VALUES = {"no", "n", "none", "n/a", "na", "false", "0", "-", "null"}

# Association labels (deal to contact). The ids are looked up by name on every
# run. These numbers are only the backup if that lookup is refused.
LABEL_PRIMARY = "Primary Borrower"
LABEL_BORROWER = "Borrower"
LABEL_BROKER = "Broker"
BACKUP_LABEL_IDS = {LABEL_PRIMARY: 97, LABEL_BORROWER: 13, LABEL_BROKER: 11}
MAX_BROKERS = 2                          # HubSpot allows 2 Broker contacts per deal

# Contact properties the importer sets
CONTACT_TYPE = "contact_type_2_0"
LEAD_SOURCE = "sales_lead_source_2_0"
CUSTOMER_TYPE = "customer_type"
BROKERS_CLIENT = "Broker's Client"       # matched loosely, so either apostrophe style works
BROKER_EMAIL = "broker_email_address"    # HubSpot requires this on a Broker's Client
BROKER_STATUS = "broker_approval_status" # HubSpot requires this on a Broker
BROKER_STATUS_IF_BLANK = "Pending"       # shows as "Form Pending". A status already there is never changed
CONTACT_READ = ["firstname", "lastname", CONTACT_TYPE, LEAD_SOURCE, CUSTOMER_TYPE, BROKER_EMAIL, BROKER_STATUS]

# Google Sheet log
TAB_CREATED = "Created Contacts"
TAB_REVIEW = "Needs Review"
CREATED_HEADER = [
    "Run Date", "Role", "First Name", "Last Name", "Email", "Phone", "Brokerage",
    "Loan Number", "Originator", "Contact ID", "Contact Link", "Deal ID", "Deal Link",
]
REVIEW_HEADER = ["Run Date", "Loan Number", "Issue", "Detail", "Name", "Email", "Deal ID"]

PREVIEW_SUFFIX = "_import_preview"
RESULTS_SUFFIX = "_import_results"

# ----------------------------------------------------------------------------
# Column mapping. Headers are compared after normalizing (lowercase, "#" ->
# "number", everything that is not a letter or digit removed), so
# "Loan #", "Loan Number" and "LoanNumber" are all the same header.
# ----------------------------------------------------------------------------
LOAN_HEADERS = {"loannumber", "loanno", "loannum"}
FUND_ID_HEADERS = {"fundpropertyid", "fundpropertiesfundpropertyid"}
OWNER_HEADERS = {"originatedbyname", "originatedby"}
BROKER_NAME_HEADERS = {"broker"}
ADDRESS_HEADERS = {"address", "propertyaddress"}
LOAN_TYPE_HEADERS = {"loantype"}

# (deal property, kind, closed loan headers). Kinds: text, number, date,
# datetime, dropdown, truefalse, state. First header found wins.
DEAL_FIELDS = [
    ("fundpropertyid", "number", [{"fundpropertyid"}]),
    ("createdate", "datetime", [{"dateadded"}]),
    ("closedate", "datetime", [{"closeescrow"}]),
    ("dwelling_type", "dropdown", [{"dwellingdescription"}]),
    ("city_state_zip", "text", [ADDRESS_HEADERS]),
    ("city", "text", [{"city", "propertycity"}]),
    ("state", "state", [{"statefull"}, {"state", "propertystate"}]),
    ("zip_code", "text", [{"zip", "zipcode", "propertyzipcode"}]),
    ("county", "text", [{"county", "propertycounty"}]),
    ("transaction_type_", "dropdown", [{"transactiontype"}]),
    ("loan_type_", "dropdown", [LOAN_TYPE_HEADERS]),
    ("property_type_", "dropdown", [{"propertytypetext", "propertytype"}]),
    ("purchase_type", "dropdown", [{"purchasetype"}]),
    ("source_2_0", "dropdown", [{"sourcetypegeneral"}]),
    ("recaptured", "dropdown", [{"recapturedcheck", "recaptured"}]),
    ("previous_loan_number", "text", [{"previousloannumber"}]),
    ("previous_close_date", "date", [{"previouscoe", "previousclosedate"}]),
    ("broker", "text", [BROKER_NAME_HEADERS]),
    ("broker_email", "text", [{"brokeremail"}]),
    ("broker_phone_number", "text", [{"brokerphone", "brokerphonenumber"}]),
    ("white_label_loan", "truefalse", [{"whitelabelloan"}]),
    ("borrower_first_name", "text", [{"borrowerfirstname"}]),
    ("borrower_last_name", "text", [{"borrowerlastname"}]),
    ("borrower_phone_number", "text", [{"phonenumber", "borrowerphonenumber", "borrowerphone"}]),
    ("borrower_email", "text", [{"borroweremail", "signeremail", "signeremailaddress"}]),
    ("loan_request", "number", [{"loanrequest"}]),
    ("purchase_price", "number", [{"purchaseprice"}]),
    ("cost_of_improvements", "number", [{"costtodate"}]),
    ("rehab_budget", "number", [{"rehabcost", "rehabbudget"}]),
    ("total_cost", "number", [{"totalcost"}]),
    ("arv", "number", [{"borrowerarv"}]),
    ("loan_amount", "number", [{"loanamountapproved"}]),
    ("loan_coe", "number", [{"lacoeapproved"}]),
    ("holdback_loan_amount", "number", [{"holdbackapproved"}]),
    ("maturity_date", "date", [{"maturitydate"}]),
    ("loan_fee", "number", [{"loanfee"}]),
    ("extension_fee", "number", [{"extensionfee"}]),
    ("draw_fee", "number", [{"drawfee"}]),
    ("exit_fee", "number", [{"exitfee"}]),
    ("doc_fee", "number", [{"docprepfee", "docfee"}]),
    ("broker_fee", "number", [{"brokerfeeatclosing"}]),
    ("borrower_experience___number_of_projects", "number", [{"numberpreviousloans"}]),
]
CREATE_ONLY = {"createdate"}             # never changed on a deal that already exists

# Values that mean the same thing as a HubSpot dropdown option
SAME_AS = {
    "recaptured": {"yes": "Recaptured", "y": "Recaptured", "true": "Recaptured", "1": "Recaptured",
                   "n": "No", "false": "No", "0": "No"},
}

# Main borrower, read from the closed loan file
PRIMARY = {
    "first": {"borrowerfirstname"},
    "last": {"borrowerlastname"},
    "phone": {"phonenumber", "borrowerphonenumber", "borrowerphone"},
    "email": {"borroweremail", "signeremail", "signeremailaddress"},
}
# Broker details on the closed loan file, used only when there is no broker file row
CL_BROKER = {"full": BROKER_NAME_HEADERS, "email": {"brokeremail"},
             "phone": {"brokerphone", "brokerphonenumber"}}
# Borrower file
BORROWER = {
    "source_id": {"loanborrowersfundborrowerid"},
    "first": {"firstname"}, "last": {"lastname"}, "full": {"fullname"},
    "phone": {"phonenumber", "phone"}, "email": {"email", "emailaddress"},
}
# Broker file
BROKER = {
    "source_id": {"id", "fundpropertybrokerid"},
    "brokerage": {"brokeragename"}, "full": {"brokerfullname", "fullname", "brokername"},
    "phone": {"phonenumber", "phone"}, "email": {"email", "emailaddress"},
}
BORROWER_ID_PROPERTY = "loanborrowersfundborrowerid"
BROKER_ID_PROPERTY = "fundpropertybrokerid"
BROKERAGE_PROPERTY = "brokerage_name"

STATES = {
    "AL": "Alabama", "AK": "Alaska", "AZ": "Arizona", "AR": "Arkansas", "CA": "California",
    "CO": "Colorado", "CT": "Connecticut", "DE": "Delaware", "DC": "District of Columbia",
    "FL": "Florida", "GA": "Georgia", "HI": "Hawaii", "ID": "Idaho", "IL": "Illinois",
    "IN": "Indiana", "IA": "Iowa", "KS": "Kansas", "KY": "Kentucky", "LA": "Louisiana",
    "ME": "Maine", "MD": "Maryland", "MA": "Massachusetts", "MI": "Michigan", "MN": "Minnesota",
    "MS": "Mississippi", "MO": "Missouri", "MT": "Montana", "NE": "Nebraska", "NV": "Nevada",
    "NH": "New Hampshire", "NJ": "New Jersey", "NM": "New Mexico", "NY": "New York",
    "NC": "North Carolina", "ND": "North Dakota", "OH": "Ohio", "OK": "Oklahoma", "OR": "Oregon",
    "PA": "Pennsylvania", "RI": "Rhode Island", "SC": "South Carolina", "SD": "South Dakota",
    "TN": "Tennessee", "TX": "Texas", "UT": "Utah", "VT": "Vermont", "VA": "Virginia",
    "WA": "Washington", "WV": "West Virginia", "WI": "Wisconsin", "WY": "Wyoming",
}


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def squash(text):
    """Lowercase, "&" -> "and", only letters and digits. For loose comparisons."""
    return re.sub(r"[^a-z0-9]", "", str(text).lower().replace("&", "and"))


def column(df, alias_sets):
    """First column whose normalized header is in one of the alias sets (in order)."""
    if isinstance(alias_sets, set):
        alias_sets = [alias_sets]
    for aliases in alias_sets:
        for col in df.columns:
            if norm_header(col) in aliases:
                return col
    return None


def cell(row, col):
    return "" if col is None or is_blank(row[col]) else row[col]


def good_email(text):
    text = clean_text(text).lower()
    return text if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", text) else ""


def split_name(full):
    """"First Last" or "Last, First" -> (first, last)."""
    full = clean_text(full)
    if "," in full:
        last, _, first = full.partition(",")
        return first.strip(), last.strip()
    parts = full.split()
    if len(parts) < 2:
        return full, ""
    return parts[0], " ".join(parts[1:])


def to_number(value):
    """Return a clean number as text, or None if it is not a number."""
    if isinstance(value, bool):
        return None
    if isinstance(value, numbers.Real):
        number = float(value)
    else:
        text = clean_text(value).replace("$", "").replace(",", "").replace("%", "").strip()
        negative = text.startswith("(") and text.endswith(")")
        text = text.strip("()")
        try:
            number = float(text)
        except ValueError:
            return None
        if negative:
            number = -number
    if number != number or number in (float("inf"), float("-inf")):
        return None
    return str(int(number)) if number.is_integer() else str(round(number, 6))


def to_date(value):
    """Return a date from whatever Excel or a csv gave us, or None."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = clean_text(value)
    if not text:
        return None
    if re.fullmatch(r"\d{5}(\.\d+)?", text):          # Excel serial date
        return (datetime(1899, 12, 30) + timedelta(days=float(text))).date()
    stamp = pd.to_datetime(text, errors="coerce")
    return None if pd.isna(stamp) else stamp.date()


def as_datetime(day):
    """Midnight in the account's time zone, so HubSpot shows the right day."""
    local = datetime(day.year, day.month, day.day, tzinfo=timezone(timedelta(hours=ACCOUNT_UTC_OFFSET)))
    return local.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def pick_option(value, options, same_as=None):
    """Return the HubSpot option value that matches, or None."""
    target = squash(value)
    for label, internal in options:
        if target in (squash(label), squash(internal)):
            return internal
    if same_as and target in same_as:
        return pick_option(same_as[target], options)
    return None


def now_text():
    local = datetime.now(timezone.utc) + timedelta(hours=ACCOUNT_UTC_OFFSET)
    return local.strftime("%Y-%m-%d %H:%M")


def contact_link(contact_id):
    return f"https://app.hubspot.com/contacts/{PORTAL_ID}/record/0-1/{contact_id}"


def deal_link(deal_id):
    return f"https://app.hubspot.com/contacts/{PORTAL_ID}/record/0-3/{deal_id}"


# ----------------------------------------------------------------------------
# Reading the files
# ----------------------------------------------------------------------------
def what_is_it(df):
    """Tell a closed loan, borrower or broker sheet apart by its headers."""
    heads = {norm_header(c) for c in df.columns}
    if heads & {"brokerfullname", "brokeragename"} and "borrowerfirstname" not in heads:
        return "broker"
    if heads & {"loanborrowersfundborrowerid", "fundpropertiesfundpropertyid"}:
        return "borrower"
    if heads & LOAN_HEADERS and heads & (
        {"borrowerfirstname", "closeescrow", "loanamountapproved", "sourcetypegeneral"} | OWNER_HEADERS
    ):
        return "cl"
    return None


def read_files(paths, log):
    """Return {"cl": df, "borrower": df or None, "broker": df or None, "cl_path": Path}."""
    found = {"cl": [], "borrower": [], "broker": []}
    cl_path = None
    for path in [Path(p) for p in paths]:
        if path.suffix.lower() not in SUPPORTED:
            raise ValueError(f"{path.name}: only .xlsx and .csv files are supported.")
        if path.suffix.lower() == ".csv":
            try:
                frames = [("csv", pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig"))]
            except UnicodeDecodeError:
                frames = [("csv", pd.read_csv(path, dtype=str, keep_default_na=False, encoding="cp1252"))]
        else:
            book = pd.ExcelFile(path)
            frames = [(sheet, book.parse(sheet)) for sheet in book.sheet_names]
        for sheet, df in frames:
            if not len(df.columns):
                continue
            kind = what_is_it(df)
            if kind is None:
                log(f'Skipped "{sheet}" in {path.name}: not a closed loan, borrower or broker sheet.')
                continue
            names = {"cl": "closed loans", "borrower": "borrowers", "broker": "brokers"}
            log(f'{path.name} / "{sheet}": {len(df)} rows of {names[kind]}.')
            found[kind].append(df)
            if kind == "cl":
                cl_path = path
    if not found["cl"]:
        raise ValueError("No closed loan sheet found. It needs a Loan Number column.")
    if len(found["cl"]) > 1:
        raise ValueError("More than one closed loan sheet found. Drop one closed loan file at a time.")
    out = {"cl": found["cl"][0], "cl_path": cl_path}
    for kind in ("borrower", "broker"):
        out[kind] = pd.concat(found[kind], ignore_index=True) if found[kind] else None
        if out[kind] is None:
            log(f"Heads up: no {kind} file in this drop.")
    return out


def rows_by_loan(df, fields):
    """Group a borrower or broker file as {("fund", id) / ("loan", number): [person, ...]}."""
    grouped = {}
    if df is None:
        return grouped
    fund_col, loan_col = column(df, FUND_ID_HEADERS), column(df, LOAN_HEADERS)
    cols = {key: column(df, aliases) for key, aliases in fields.items()}
    for _, row in df.iterrows():
        first = clean_text(cell(row, cols.get("first")))
        last = clean_text(cell(row, cols.get("last")))
        if not (first or last) and cols.get("full"):
            first, last = split_name(cell(row, cols["full"]))
        person = {
            "first": first, "last": last,
            "phone": clean_text(cell(row, cols.get("phone"))),
            "email_raw": clean_text(cell(row, cols.get("email"))),
            "email": good_email(cell(row, cols.get("email"))),
            "brokerage": clean_text(cell(row, cols.get("brokerage"))),
            "source_id": clean_text(cell(row, cols.get("source_id"))),
        }
        if not any(person.values()):
            continue
        fund, loan = clean_text(cell(row, fund_col)), clean_text(cell(row, loan_col)).lower()
        if fund:
            grouped.setdefault(("fund", fund), []).append(person)
        if loan:
            grouped.setdefault(("loan", loan), []).append(person)
    return grouped


def people_for(grouped, loan):
    """Rows for one loan, matched on FundPropertyID or loan number, each row once."""
    out = []
    for key in (("fund", loan["fund_id"]), ("loan", loan["loan"].lower())):
        for person in grouped.get(key, []) if key[1] else []:
            if not any(person is p for p in out):
                out.append(person)
    return out


# ----------------------------------------------------------------------------
# HubSpot lookups (read only)
# ----------------------------------------------------------------------------
def lookup_deals(token, loan_numbers, log):
    """Return {loan number (lowercase): {deal id: deal}} for every loan found."""
    unique = sorted({n.lower() for n in loan_numbers if n})
    props = [LOAN_PROPERTY, "pipeline", "dealstage", "dealname"]
    found = {}

    def add(deals):
        for deal in deals:
            key = clean_text(deal.get("properties", {}).get(LOAN_PROPERTY)).lower()
            if key:
                found.setdefault(key, {})[deal["id"]] = deal

    for start in range(0, len(unique), CHUNK_SIZE):
        chunk = unique[start:start + CHUNK_SIZE]
        log(f"Looking up loans {start + 1} to {start + len(chunk)} of {len(unique)}...")
        try:
            add(search_all(token, "deals", [{"filters": [
                {"propertyName": LOAN_PROPERTY, "operator": "IN", "values": chunk}]}], props, SCOPE))
        except SearchError as err:
            log(f"Batch lookup failed ({err.status}), switching to one at a time...")
            for value in chunk:
                add(search_all(token, "deals", [{"filters": [
                    {"propertyName": LOAN_PROPERTY, "operator": "EQ", "value": value}]}], props, SCOPE))
    return found


def load_settings(token, log):
    """Dropdown options, owners and label ids. Each one degrades on its own if refused."""
    hub = {"deal_options": {}, "contact_options": {}, "owners": {}, "labels": {}}
    try:
        hub["deal_options"] = hs.get_property_options(token, "deals")
        hub["contact_options"] = hs.get_property_options(token, "contacts")
    except hs.HubSpotError as err:
        log(f"Heads up: could not read dropdown options ({err.status}). Values go in unchecked.")
    try:
        for owner in hs.get_owners(token):
            first, last = owner.get("firstName") or "", owner.get("lastName") or ""
            for key in {squash(first + last), squash(last + first)} - {""}:
                hub["owners"].setdefault(key, set()).add(str(owner["id"]))
    except hs.HubSpotError as err:
        log(f"Heads up: could not read owners ({err.status}). Owners will be left as they are.")
    try:
        live = hs.get_association_labels(token, "deals", "contacts")
    except hs.HubSpotError:
        live = {}
    for label in (LABEL_PRIMARY, LABEL_BORROWER, LABEL_BROKER):
        hub["labels"][label] = live.get(label, ("USER_DEFINED", BACKUP_LABEL_IDS[label]))
    return hub


# ----------------------------------------------------------------------------
# Building the plan (nothing is written here)
# ----------------------------------------------------------------------------
class Plan:
    def __init__(self):
        self.loans = []          # one dict per closed loan row that will be created or updated
        self.people = {}         # email -> person, shared across loans
        self.review = []         # things a human should look at
        self.skipped = 0

    def flag(self, loan, issue, detail="", name="", email="", deal_id=""):
        self.review.append({
            "Loan Number": loan, "Issue": issue, "Detail": detail,
            "Name": name, "Email": email, "Deal ID": deal_id,
        })


def deal_properties(row, cols, loan, hub, plan):
    """Turn one closed loan row into HubSpot deal properties."""
    props = {}
    for prop, kind, _ in DEAL_FIELDS:
        col = next((c for c in cols[prop] if not is_blank(row[c])), None)
        if col is None:
            continue
        raw = row[col]
        if kind == "text":
            value = clean_text(raw)
        elif kind == "number":
            value = to_number(raw)
            if value is None:
                plan.flag(loan, "Not a number, left blank", f"{col} = {clean_text(raw)}")
                continue
        elif kind in ("date", "datetime"):
            day = to_date(raw)
            if day is None:
                plan.flag(loan, "Not a date, left blank", f"{col} = {clean_text(raw)}")
                continue
            value = day.isoformat() if kind == "date" else as_datetime(day)
        else:
            text = clean_text(raw)
            if kind == "state" and len(text) == 2:
                text = STATES.get(text.upper(), text)
            if kind == "truefalse":
                text = {"yes": "true", "y": "true", "1": "true", "x": "true",
                        "no": "false", "n": "false", "0": "false"}.get(text.lower(), text.lower())
            options = hub["deal_options"].get(prop, {}).get("options")
            if options:
                value = pick_option(text, options, SAME_AS.get(prop))
                if value is None:
                    plan.flag(loan, "Dropdown value not in HubSpot, left blank", f"{col} = {text}")
                    continue
            else:
                value = text
        if value != "":
            props[prop] = value
    return props


def find_owner(name, hub, loan, plan):
    if not name or not hub["owners"]:
        return ""
    ids = hub["owners"].get(squash(name), set())
    if len(ids) == 1:
        return next(iter(ids))
    why = "more than one HubSpot owner has that name" if ids else "no HubSpot owner with that name"
    plan.flag(loan, "Originator not matched, owner left as is", f"{name}: {why}")
    return ""


def add_person(plan, loan, role, info, owner_id, owner_name):
    """Register a borrower or broker for a loan. Returns the email key, or None if unusable."""
    name = f"{info['first']} {info['last']}".strip()
    if not info["email"]:
        detail = f"{role} skipped" + (f" (email in file: {info['email_raw']})" if info.get("email_raw") else "")
        plan.flag(loan["loan"], "No usable email, contact not created or associated", detail, name)
        return None
    person = plan.people.setdefault(info["email"], {
        "email": info["email"], "first": info["first"], "last": info["last"],
        "phone": info["phone"], "brokerage": "", "source_ids": {},
        "owner_id": owner_id, "owner_name": owner_name, "first_loan": loan["loan"],
        "is_broker": False, "is_borrower": False, "brokered_borrower": False,
        "contact_id": None, "current": {}, "create_props": {}, "update_props": {},
        "created": False, "failed": False, "unused": False, "first_role": role,
    })
    if role == LABEL_BROKER:
        person["is_broker"] = True
        person["brokerage"] = person["brokerage"] or info.get("brokerage", "")
        if info.get("source_id"):
            person["source_ids"][BROKER_ID_PROPERTY] = info["source_id"]
    else:
        person["is_borrower"] = True
        if info.get("source_id"):
            person["source_ids"][BORROWER_ID_PROPERTY] = info["source_id"]
    for key in ("first", "last", "phone"):
        person[key] = person[key] or info[key]
    return info["email"]


def build_plan(files, token, log):
    cl = files["cl"]
    loan_col = column(cl, LOAN_HEADERS)
    fund_col, owner_col = column(cl, FUND_ID_HEADERS), column(cl, OWNER_HEADERS)
    broker_col, address_col = column(cl, BROKER_NAME_HEADERS), column(cl, ADDRESS_HEADERS)
    loan_type_col = column(cl, LOAN_TYPE_HEADERS)
    deal_cols = {prop: [c for c in (column(cl, a) for a in aliases) if c is not None]
                 for prop, _, aliases in DEAL_FIELDS}
    primary_cols = {key: column(cl, aliases) for key, aliases in PRIMARY.items()}
    cl_broker_cols = {key: column(cl, aliases) for key, aliases in CL_BROKER.items()}
    missing = [prop for prop, found in deal_cols.items() if not found]
    if missing:
        log(f"Heads up: no column found for {len(missing)} deal fields, they are left alone: "
            + ", ".join(missing))

    borrowers = rows_by_loan(files["borrower"], BORROWER)
    brokers = rows_by_loan(files["broker"], BROKER)

    plan = Plan()
    hub = load_settings(token, log)
    plan.hub = hub
    deals = lookup_deals(token, [clean_text(v) for v in cl[loan_col]], log)

    # Pass 1: one entry per loan, decide create / update / skip
    seen = set()
    for number, (_, row) in enumerate(cl.iterrows(), start=2):
        loan_no = clean_text(row[loan_col])
        if not loan_no:
            if any(not is_blank(v) for v in row):
                plan.flag("", "Missing loan number, row skipped", f"Row {number} of the closed loan sheet")
                plan.skipped += 1
            continue
        if loan_no.lower() in seen:
            plan.flag(loan_no, "Loan is in the file more than once", "Only the first row was used")
            plan.skipped += 1
            continue
        seen.add(loan_no.lower())
        if squash(cell(row, loan_type_col)) in SKIP_LOAN_TYPES:
            plan.flag(loan_no, "DSCR loan, skipped", "DSCR is not imported yet")
            plan.skipped += 1
            continue

        loan = {"loan": loan_no, "action": "create", "deal_id": "", "links": [], "notes": []}
        matches = deals.get(loan_no.lower(), {})
        if matches:
            winner, others = pick_most_recent({i: d.get("updatedAt", "") for i, d in matches.items()})
            if others:
                plan.flag(loan_no, "More than one deal has this loan number",
                          f"Used the most recently updated. Others: {', '.join(others)}", deal_id=winner)
            pipeline = matches[winner].get("properties", {}).get("pipeline", "")
            if pipeline in LEAVE_ALONE_PIPELINES:
                plan.flag(loan_no, f"Matched deal is in {LEAVE_ALONE_PIPELINES[pipeline]}, left alone",
                          deal_id=winner)
                plan.skipped += 1
                continue
            loan.update(action="update", deal_id=winner)
            stage = matches[winner].get("properties", {}).get("dealstage", "")
            if pipeline == PIPELINE_ID and stage in KEEP_STAGE:
                loan["keep_stage"] = KEEP_STAGE[stage]
                plan.flag(loan_no, "Deal is already past closed won, stage left alone",
                          f"Current stage: {KEEP_STAGE[stage]}. Fields and contacts were still updated",
                          deal_id=winner)

        loan["row"] = row
        loan["fund_id"] = clean_text(cell(row, fund_col))
        loan["owner_name"] = clean_text(cell(row, owner_col))
        loan["owner_id"] = find_owner(loan["owner_name"], hub, loan_no, plan)
        address = clean_text(cell(row, address_col))
        loan["deal_name"] = DEAL_NAME.format(loan_code=loan_no, address=address) if address else loan_no
        plan.loans.append(loan)

    # What is already on the matched deals
    matched = [l["deal_id"] for l in plan.loans if l["deal_id"]]
    existing = hs.read_associations(token, "deals", "contacts", matched) if matched else {}

    # Pass 2: people on each loan
    for loan in plan.loans:
        row, loan_no = loan["row"], loan["loan"]
        co_borrowers = people_for(borrowers, loan)
        file_brokers = people_for(brokers, loan)
        cl_broker_name = clean_text(cell(row, broker_col))
        has_cl_broker = bool(cl_broker_name) and cl_broker_name.lower() not in NO_BROKER_VALUES

        on_deal = existing.get(loan["deal_id"], {})
        primary_on_deal = {c for c, types in on_deal.items() if any(t[2] == LABEL_PRIMARY for t in types)}
        brokers_on_deal = {c for c, types in on_deal.items() if any(t[2] == LABEL_BROKER for t in types)}
        loan["on_deal"] = on_deal
        loan["brokered"] = has_cl_broker or bool(file_brokers)

        primary = {
            "first": clean_text(cell(row, primary_cols["first"])),
            "last": clean_text(cell(row, primary_cols["last"])),
            "phone": clean_text(cell(row, primary_cols["phone"])),
            "email_raw": clean_text(cell(row, primary_cols["email"])),
            "email": good_email(cell(row, primary_cols["email"])),
        }
        wanted = []      # (email, label) in the order they should be applied
        primary_name = squash(primary["first"] + primary["last"])
        if not primary["email"] and primary_name:
            twin = next((p for p in co_borrowers
                         if p["email"] and squash(p["first"] + p["last"]) == primary_name), None)
            if twin:     # same person, listed in the borrower file with an email
                primary["email"] = twin["email"]
                primary["phone"] = primary["phone"] or twin["phone"]
        if any(primary.values()):
            email = add_person(plan, loan, LABEL_PRIMARY, primary, loan["owner_id"], loan["owner_name"])
            if email:
                wanted.append((email, LABEL_PRIMARY))
        for person in co_borrowers:
            if person["email"] and person["email"] == primary["email"]:
                plan.people[person["email"]]["source_ids"].setdefault(BORROWER_ID_PROPERTY, person["source_id"])
                continue                      # the main borrower, already handled
            if not person["email"] and primary_name and squash(person["first"] + person["last"]) == primary_name:
                continue                      # same person as the main borrower
            email = add_person(plan, loan, LABEL_BORROWER, person, loan["owner_id"], loan["owner_name"])
            if email and (email, LABEL_BORROWER) not in wanted:
                wanted.append((email, LABEL_BORROWER))
        if not file_brokers and has_cl_broker:
            first, last = split_name(cl_broker_name)
            file_brokers = [{
                "first": first, "last": last, "brokerage": "", "source_id": "",
                "phone": clean_text(cell(row, cl_broker_cols["phone"])),
                "email_raw": clean_text(cell(row, cl_broker_cols["email"])),
                "email": good_email(cell(row, cl_broker_cols["email"])),
            }]
        for person in file_brokers:
            email = add_person(plan, loan, LABEL_BROKER, person, loan["owner_id"], loan["owner_name"])
            if email and (email, LABEL_BROKER) not in wanted:
                wanted.append((email, LABEL_BROKER))
        loan["wanted"] = wanted
        loan["limits"] = {"primary_on_deal": primary_on_deal, "brokers_on_deal": brokers_on_deal}

    # Who is already in HubSpot
    log(f"Looking up {len(plan.people)} contacts by email...")
    known = hs.contacts_by_email(token, plan.people.keys(), CONTACT_READ) if plan.people else {}
    for email, person in plan.people.items():
        if email in known:
            person["contact_id"] = str(known[email]["id"])
            person["current"] = known[email].get("properties", {})

    # Pass 3: labels (with the limits), brokered rules, deal properties
    for loan in plan.loans:
        loan_no, limits = loan["loan"], loan["limits"]
        broker_count = len(limits["brokers_on_deal"])
        for email, label in loan["wanted"]:
            person = plan.people[email]
            cid, name = person["contact_id"], f"{person['first']} {person['last']}".strip()
            if label == LABEL_PRIMARY and limits["primary_on_deal"] and cid not in limits["primary_on_deal"]:
                loan["demote"] = sorted(limits["primary_on_deal"])
                plan.flag(loan_no, "Primary Borrower replaced with the one on the closed loan file",
                          f"Contact {', '.join(loan['demote'])} was Primary Borrower and stays on the deal "
                          "as Borrower", name, email, loan["deal_id"])
            if label == LABEL_BROKER and cid not in limits["brokers_on_deal"]:
                if broker_count >= MAX_BROKERS:
                    plan.flag(loan_no, f"Deal already has {MAX_BROKERS} brokers, this one was not added",
                              "", name, email, loan["deal_id"])
                    continue
                broker_count += 1
            loan["links"].append((email, label))
            if loan["brokered"] and label != LABEL_BROKER:
                person["brokered_borrower"] = True
        loan_brokers = [email for email, label in loan["links"] if label == LABEL_BROKER]
        if loan_brokers:
            for email, label in loan["links"]:
                if label != LABEL_BROKER:
                    plan.people[email].setdefault("broker_email", loan_brokers[0])

        props = deal_properties(loan["row"], deal_cols, loan_no, hub, plan)
        props.update({
            "pipeline": PIPELINE_ID,
            "dealstage": STAGE_BROKER if loan["brokered"] else STAGE_NO_BROKER,
            "dealname": loan["deal_name"],
            PROGRAM_PROPERTY: PROGRAM_TYPE,
            LOAN_PROPERTY: loan_no,
        })
        if loan["owner_id"]:
            props["hubspot_owner_id"] = loan["owner_id"]
        if loan["action"] == "update":
            props = {k: v for k, v in props.items() if k not in CREATE_ONLY}
        if loan.get("keep_stage"):
            props.pop("dealstage"), props.pop("pipeline")
        loan["props"] = props
        del loan["row"]

    # Contact properties: what a new contact gets, and the brokered rule for existing ones
    options = hub["contact_options"]

    def option(prop, wanted_value):
        choices = options.get(prop, {}).get("options")
        if not choices:
            return wanted_value
        return pick_option(wanted_value, choices) or ""

    linked = {email for loan in plan.loans for email, _ in loan["links"]}
    for person in plan.people.values():
        if person["email"] not in linked:
            person["unused"] = True
            continue
        if person["is_broker"] and person["is_borrower"]:
            plan.flag(person["first_loan"], "Same email is a broker on one loan and a borrower on another",
                      "Contact Type set to Broker", f"{person['first']} {person['last']}".strip(), person["email"])
        rules = {}
        current = person["current"]
        if person["is_broker"]:
            rules[CONTACT_TYPE] = option(CONTACT_TYPE, "Broker")
            if not current.get(BROKER_STATUS):       # a status already on the broker is left alone
                rules[BROKER_STATUS] = option(BROKER_STATUS, BROKER_STATUS_IF_BLANK)
        elif person["brokered_borrower"]:
            rules[CONTACT_TYPE] = option(CONTACT_TYPE, BROKERS_CLIENT)
            rules[LEAD_SOURCE] = option(LEAD_SOURCE, BROKERS_CLIENT)
            if not current.get(BROKER_EMAIL):
                if person.get("broker_email"):
                    rules[BROKER_EMAIL] = person["broker_email"]
                elif (current.get(CONTACT_TYPE) or "") != rules[CONTACT_TYPE]:
                    # HubSpot will not save Broker's Client without the broker's email
                    rules.pop(CONTACT_TYPE)
                    plan.flag(person["first_loan"], "No broker email for this loan, Contact Type left as is",
                              "The deal has a broker in HubSpot but none in the files",
                              f"{person['first']} {person['last']}".strip(), person["email"])
        rules = {k: v for k, v in rules.items() if v}
        if person["contact_id"]:
            person["update_props"] = {
                k: v for k, v in rules.items() if (person["current"].get(k) or "") != v
            }
            continue
        create = {"email": person["email"], "firstname": person["first"], "lastname": person["last"],
                  "phone": person["phone"]}
        create[CUSTOMER_TYPE] = option(CUSTOMER_TYPE, "Broker" if person["first_role"] == LABEL_BROKER else "Borrower")
        if person["owner_id"]:
            create["hubspot_owner_id"] = person["owner_id"]
        if person["brokerage"]:
            create[BROKERAGE_PROPERTY] = person["brokerage"]
        for prop, source_id in person["source_ids"].items():
            if source_id:
                create[prop] = source_id
        create.update(rules)
        person["create_props"] = {k: v for k, v in create.items() if v}
    return plan


# ----------------------------------------------------------------------------
# Preview file
# ----------------------------------------------------------------------------
def roles_of(plan, email):
    return [(l["loan"], label) for l in plan.loans for e, label in l["links"] if e == email]


def deals_table(plan):
    return pd.DataFrame([{
        "Loan Number": l["loan"],
        "Action": "Create deal" if l["action"] == "create" else "Update deal",
        "Deal ID": l["deal_id"],
        "Stage": l.get("keep_stage") or STAGE_NAMES[l["props"]["dealstage"]],
        "Deal Name": l["deal_name"],
        "Originator": l["owner_name"],
        "Owner Matched": "Yes" if l["owner_id"] else "No",
        "Fields Set": len(l["props"]),
        "Contacts": ", ".join(f"{label}: {email}" for email, label in l["links"]),
    } for l in plan.loans], columns=["Loan Number", "Action", "Deal ID", "Stage", "Deal Name",
                                     "Originator", "Owner Matched", "Fields Set", "Contacts"])


def contacts_table(plan):
    rows = []
    for person in plan.people.values():
        roles = roles_of(plan, person["email"])
        change = ", ".join(f"{k} -> {v}" for k, v in person["update_props"].items())
        rows.append({
            "Email": person["email"], "First Name": person["first"], "Last Name": person["last"],
            "Phone": person["phone"], "Brokerage": person["brokerage"],
            "Action": "Not added, see Needs Review" if person["unused"]
            else "Already in HubSpot" if person["contact_id"] else "Create contact",
            "Contact ID": person["contact_id"] or "",
            "Change To Existing Contact": change,
            "Loans": ", ".join(f"{loan} ({label})" for loan, label in roles),
        })
    return pd.DataFrame(rows, columns=["Email", "First Name", "Last Name", "Phone", "Brokerage", "Action",
                                       "Contact ID", "Change To Existing Contact", "Loans"])


def review_table(plan):
    return pd.DataFrame(plan.review, columns=["Loan Number", "Issue", "Detail", "Name", "Email", "Deal ID"])


def counts(plan):
    people = [p for p in plan.people.values() if not p["unused"]]
    return {
        "create": sum(1 for l in plan.loans if l["action"] == "create"),
        "update": sum(1 for l in plan.loans if l["action"] == "update"),
        "skipped": plan.skipped,
        "contacts_create": sum(1 for p in people if not p["contact_id"]),
        "contacts_existing": sum(1 for p in people if p["contact_id"]),
        "contacts_changed": sum(1 for p in people if p["update_props"]),
        "review": len(plan.review),
    }


def write_book(path, tables):
    try:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for tab, df in tables.items():
                df.to_excel(writer, index=False, sheet_name=tab)
                ws = writer.sheets[tab]
                for idx, col in enumerate(df.columns, start=1):
                    longest = max([len(str(col))] + [len(str(v)) for v in df[col]]) if len(df) else len(str(col))
                    ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = min(longest + 2, 70)
    except PermissionError:
        raise PermissionError(f"Could not save {Path(path).name}. Close it in Excel and try again.")
    return path


def write_preview(plan, cl_path):
    c = counts(plan)
    summary = pd.DataFrame([
        ("Deals to create", c["create"]), ("Deals to update", c["update"]),
        ("Closed loan rows skipped", c["skipped"]),
        ("Contacts to create", c["contacts_create"]),
        ("Contacts already in HubSpot", c["contacts_existing"]),
        ("Existing contacts that get Broker / Broker's Client set", c["contacts_changed"]),
        ("Items that need review", c["review"]),
        ("Nothing has been written to HubSpot yet", "Click Run import in the app to write"),
    ], columns=["What", "Count"])
    out_path = cl_path.with_name(f"{cl_path.stem}{PREVIEW_SUFFIX}.xlsx")
    return write_book(out_path, {
        "Summary": summary, "Deals": deals_table(plan),
        "Contacts": contacts_table(plan), TAB_REVIEW: review_table(plan),
    })


# ----------------------------------------------------------------------------
# The import (the only part that writes)
# ----------------------------------------------------------------------------
def label_types(plan, labels):
    return [plan.hub["labels"][label] for label in labels]


def run_import(plan, token, cl_path, log=print):
    """Write the plan to HubSpot, then log created contacts and review items."""
    stamp = now_text()
    done = {"created": 0, "updated": 0, "failed": 0, "contacts_created": 0, "contacts_changed": 0}
    no_scope = TokenError(f"the token cannot write. It needs {SCOPE}. Nothing else was changed.")

    # 1. Contacts first, so every deal can be written with its people attached
    for person in plan.people.values():
        if person["unused"]:
            continue
        name = f"{person['first']} {person['last']}".strip()
        try:
            if person["contact_id"]:
                if person["update_props"]:
                    hs.update_record(token, "contacts", person["contact_id"], person["update_props"])
                    done["contacts_changed"] += 1
                continue
            try:
                cid, dropped, why = hs.write_record(token, "contacts", person["create_props"])
            except hs.HubSpotError as err:
                cid = hs.existing_contact_id(err) if err.status == 409 else None
                if not cid:
                    raise
                person["contact_id"] = cid      # HubSpot already had this email on a contact
                rule = {k: v for k, v in person["create_props"].items() if k in (CONTACT_TYPE, LEAD_SOURCE)}
                if rule:
                    hs.update_record(token, "contacts", cid, rule)
                    done["contacts_changed"] += 1
                continue
            person["contact_id"], person["created"] = cid, True
            done["contacts_created"] += 1
            if dropped:
                plan.flag(person["first_loan"], "HubSpot rejected a contact field, left blank",
                          f"{', '.join(dropped)}: {why}", name, person["email"])
        except hs.ScopeError:
            raise no_scope
        except hs.HubSpotError as err:
            person["failed"] = True
            plan.flag(person["first_loan"], "Contact could not be saved", str(err), name, person["email"])
    log(f"Contacts: {done['contacts_created']} created, {done['contacts_changed']} existing updated.")

    # 2. Deals
    read_only = set()    # fields HubSpot will not let the API set, found as we go
    for number, loan in enumerate(plan.loans, start=1):
        if number % 25 == 0:
            log(f"Deals: {number} of {len(plan.loans)}...")
        loan["props"] = {k: v for k, v in loan["props"].items() if k not in read_only}
        links = {}       # contact id -> [labels]
        for email, label in loan["links"]:
            person = plan.people[email]
            if person["contact_id"] and not person["failed"]:
                links.setdefault(person["contact_id"], []).append(label)
        try:
            if loan["action"] == "create":
                inline = [{
                    "to": {"id": cid},
                    "types": [{"associationCategory": c, "associationTypeId": t}
                              for c, t in label_types(plan, labels)],
                } for cid, labels in links.items()]
                try:
                    deal_id, dropped, why = hs.write_record(token, "deals", loan["props"], associations=inline)
                except hs.HubSpotError as err:
                    if err.status != 400 or not inline or hs.missing_required(err):
                        raise
                    # HubSpot would not take the contacts in the same call: create, then attach
                    deal_id, dropped, why = hs.write_record(token, "deals", loan["props"])
                    for cid, labels in links.items():
                        hs.set_association(token, "deals", deal_id, "contacts", cid, label_types(plan, labels))
                    plan.flag(loan["loan"], "Contacts were attached right after the deal was created",
                              "Workflows that fire on closed won may have run before they were attached",
                              deal_id=deal_id)
                loan["deal_id"] = deal_id
                done["created"] += 1
            else:
                deal_id = loan["deal_id"]
                for old in loan.get("demote", []):
                    # free up Primary Borrower (HubSpot allows one per deal) before the new one is set
                    stays = [t for t in loan["on_deal"].get(old, [])
                             if t[0] == "USER_DEFINED" and t[2] and t[2] != LABEL_PRIMARY]
                    borrower = plan.hub["labels"][LABEL_BORROWER]
                    if not any(t[2] == LABEL_BORROWER for t in stays):
                        stays.append((borrower[0], borrower[1], LABEL_BORROWER))
                    hs.set_association(token, "deals", deal_id, "contacts", old, [(c, t) for c, t, _ in stays])
                    loan["on_deal"][old] = stays
                for cid, labels in links.items():
                    keep = [(c, t) for c, t, label in loan["on_deal"].get(cid, [])
                            if c == "USER_DEFINED" and label]
                    types = list(dict.fromkeys(keep + label_types(plan, labels)))
                    if set(types) != set(keep) or cid not in loan["on_deal"]:
                        try:
                            hs.set_association(token, "deals", deal_id, "contacts", cid, types)
                        except hs.HubSpotError as err:
                            plan.flag(loan["loan"], "Contact could not be associated", str(err),
                                      email=", ".join(e for e, _ in loan["links"]
                                                      if plan.people[e]["contact_id"] == cid),
                                      deal_id=deal_id)
                _, dropped, why = hs.write_record(token, "deals", loan["props"], record_id=deal_id)
                done["updated"] += 1
            if dropped and "READ_ONLY" in why:
                read_only.update(dropped)
                plan.flag(loan["loan"], "HubSpot does not let the API set this deal field",
                          f"{', '.join(dropped)}: skipped for every loan in this run", deal_id=loan["deal_id"])
            elif dropped:
                plan.flag(loan["loan"], "HubSpot rejected a deal field, left as it was",
                          f"{', '.join(dropped)}: {why}", deal_id=loan["deal_id"])
        except hs.ScopeError:
            raise no_scope
        except hs.HubSpotError as err:
            done["failed"] += 1
            loan["failed"] = True
            plan.flag(loan["loan"], "Deal could not be saved", str(err), deal_id=loan["deal_id"])

    # 3. The log
    created_rows = []
    for person in plan.people.values():
        if not person["created"]:
            continue
        roles = roles_of(plan, person["email"]) or [(person["first_loan"], person["first_role"])]
        loan_no, role = roles[0]
        deal_id = next((l["deal_id"] for l in plan.loans if l["loan"] == loan_no), "")
        created_rows.append([
            stamp, role, person["first"], person["last"], person["email"], person["phone"],
            person["brokerage"], ", ".join(l for l, _ in roles), person["owner_name"],
            person["contact_id"], contact_link(person["contact_id"]),
            deal_id, deal_link(deal_id) if deal_id else "",
        ])
    review_rows = [[stamp] + [r[h] for h in REVIEW_HEADER[1:]] for r in plan.review]

    try:
        google_log.append_rows(TAB_CREATED, CREATED_HEADER, created_rows)
        google_log.append_rows(TAB_REVIEW, REVIEW_HEADER, review_rows)
        log(f"Google Sheet: {len(created_rows)} created contacts and {len(review_rows)} review items logged.")
        out_path = cl_path
    except google_log.GoogleLogError as err:
        out_path = cl_path.with_name(f"{cl_path.stem}{RESULTS_SUFFIX}.xlsx")
        write_book(out_path, {
            TAB_CREATED: pd.DataFrame(created_rows, columns=CREATED_HEADER),
            TAB_REVIEW: pd.DataFrame(review_rows, columns=REVIEW_HEADER),
        })
        log(f"Heads up: the Google Sheet was not updated ({err}).")
        log(f"Saved the log here instead: {out_path}")

    log(
        f"Done. Deals: {done['created']} created, {done['updated']} updated, {done['failed']} failed. "
        f"Contacts: {done['contacts_created']} created. {len(plan.review)} items need review."
    )
    return out_path, done


# ----------------------------------------------------------------------------
# What the app calls
# ----------------------------------------------------------------------------
def process_files(paths, token, log=print):
    """
    Entry point for a drop. Builds the plan and the preview file. Nothing is
    written to HubSpot until the returned stats["confirm"]["action"] is called.
    """
    files = read_files(paths, log)
    cl_path = files["cl_path"]
    try:
        plan = build_plan(files, token, log)
    except hs.ScopeError:
        raise TokenError(f"the token is missing a scope. It needs read and write on deals and contacts ({SCOPE}).")
    preview = write_preview(plan, cl_path)
    stats = counts(plan)
    log(
        f"Preview: {stats['create']} deals to create, {stats['update']} to update, "
        f"{stats['skipped']} rows skipped. {stats['contacts_create']} contacts to create, "
        f"{stats['contacts_existing']} already in HubSpot. {stats['review']} items need review."
    )
    log(f"Saved: {preview}")
    if plan.loans:
        log("Nothing has been written yet. Check the preview, then click Run import.")
        stats["confirm"] = {
            "label": "Run import",
            "question": (
                f"Write to HubSpot now?\n\n{stats['create']} deals created, {stats['update']} deals updated, "
                f"{stats['contacts_create']} contacts created."
            ),
            "action": lambda run_log=log: run_import(plan, token, cl_path, run_log),
        }
    else:
        log("Nothing to import.")
    return preview, stats


def process_file(path, token, log=print):
    return process_files([path], token, log)
