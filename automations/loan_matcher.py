"""
Loan Matcher
------------
Drop a loan .xlsx or .csv. For every row it looks up the loan number against
the HubSpot deal property `loan_code` (read only), then saves a new
import-ready file next to the original:

  - Record ID        first column. Blank only if the loan has no deal match.
                     If more than one deal matches, the most recently updated
                     deal is used.
  - Match Note       second column. Lists the other deal IDs when more than
                     one deal matched. Skip this column when importing.
  - SourceType General renamed to Source 2.0
  - Pipeline         always "Sales Pipeline"
  - Stage            "Closed Won - Broker" if the Broker column has a value,
                     otherwise "Closed Won - No Broker"
  - Deal Name / Program Type
  - Contact Owner / First Name / Last Name / Phone Number / Email
                     copies of the originals, added at the end
  - Association Label always "Primary Borrower"

Nothing is ever written to HubSpot.
"""

from pathlib import Path

from shared.hubspot_client import SearchError, multiple_note, pick_most_recent, search_all
from shared.sheets import clean_text, find_column, is_blank, output_path, read_sheet, write_sheet

# ----------------------------------------------------------------------------
# What the app shows
# ----------------------------------------------------------------------------
NAME = "Loan Matcher"
DROP_HINT = "Drop a loan .xlsx or .csv file here"
SCOPE = "crm.objects.deals.read"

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
CHUNK_SIZE = 100          # loan numbers per search request

# Header aliases, compared after normalizing (lowercase, "#" -> "number",
# everything that is not a letter or digit removed)
LOAN_HEADERS = {"loannumber", "loanno", "loannum"}
BROKER_HEADERS = {"broker", "Broker"}
NO_BROKER_VALUES = {"no", "n", "none", "n/a", "na", "false", "0", "-", "NULL", "null"}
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


# ----------------------------------------------------------------------------
# HubSpot lookup (read only)
# ----------------------------------------------------------------------------
def _add(found, deals):
    for deal in deals:
        key = clean_text(deal.get("properties", {}).get(LOAN_PROPERTY)).lower()
        if key:
            found.setdefault(key, {})[deal["id"]] = deal.get("updatedAt", "")


def lookup_deals(token, loan_numbers, log=print):
    """Return {loan number (lowercase): {deal record id: updatedAt}} for every loan found."""
    unique = sorted({n.lower() for n in loan_numbers if n})
    found = {}
    for start in range(0, len(unique), CHUNK_SIZE):
        chunk = unique[start:start + CHUNK_SIZE]
        log(f"Looking up loans {start + 1} to {start + len(chunk)} of {len(unique)}...")
        try:
            _add(found, search_all(
                token, "deals",
                [{"filters": [{"propertyName": LOAN_PROPERTY, "operator": "IN", "values": chunk}]}],
                [LOAN_PROPERTY], SCOPE,
            ))
        except SearchError as err:
            # Batch search was refused, fall back to one loan at a time
            log(f"Batch lookup failed ({err.status}), switching to one at a time...")
            for value in chunk:
                _add(found, search_all(
                    token, "deals",
                    [{"filters": [{"propertyName": LOAN_PROPERTY, "operator": "EQ", "value": value}]}],
                    [LOAN_PROPERTY], SCOPE,
                ))
    return found


# ----------------------------------------------------------------------------
# The actual transform
# ----------------------------------------------------------------------------
def build_output(df, loan_col, found, log=print):
    """Return (new dataframe, stats dict). `found` comes from lookup_deals."""
    out = df.copy()
    stats = {"rows": len(out), "matched": 0, "no_match": 0, "multiple": 0, "no_loan": 0}

    # Record ID + Match Note, front and center
    record_ids, notes = [], []
    for value in out[loan_col]:
        loan = clean_text(value).lower()
        matches = found.get(loan, {}) if loan else {}
        if not loan:
            stats["no_loan"] += 1
            record_ids.append("")
            notes.append("")
        elif not matches:
            stats["no_match"] += 1
            record_ids.append("")
            notes.append("")
        else:
            winner, others = pick_most_recent(matches)
            stats["matched"] += 1
            record_ids.append(winner)
            if others:
                stats["multiple"] += 1
                notes.append(multiple_note("deals", others))
            else:
                notes.append("")
    out.insert(0, "Record ID", record_ids)
    out.insert(1, "Match Note", notes)

    # Pipeline + Stage
    out["Pipeline"] = PIPELINE_VALUE
    broker_col = find_column(df.columns, BROKER_HEADERS)
    if broker_col is None:
        log('Heads up: no "Broker" column found, every row got the No Broker stage.')
        out["Stage"] = STAGE_NO_BROKER
    else:
        out["Stage"] = [
            STAGE_NO_BROKER if is_blank(v) or str(v).strip().lower() in NO_BROKER_VALUES
            else STAGE_BROKER for v in df[broker_col]
        ]

    # Deal Name + Program Type
    address_col = find_column(df.columns, ADDRESS_HEADERS)
    if address_col is None:
        log('Heads up: no "Property Address" column found, Deal Name only has the loan number.')
    deal_names = []
    for i in range(len(df)):
        loan = clean_text(df[loan_col].iloc[i])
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
    """Entry point the app calls. Returns (output path, stats)."""
    path = Path(path)
    log(f"Reading {path.name}...")
    df, sheet, loan_col = read_sheet(
        path, LOAN_HEADERS, 'Could not find a "Loan #" or "Loan Number" column.'
    )
    log(f'Sheet "{sheet}": {len(df)} rows, loan column is "{loan_col}".')

    loans = [clean_text(v) for v in df[loan_col]]
    found = lookup_deals(token, loans, log)
    out, stats = build_output(df, loan_col, found, log)
    out_path = write_sheet(out, output_path(path, OUTPUT_SUFFIX))

    blank = stats["no_match"] + stats["no_loan"]
    log(
        f"Done. {stats['matched']} of {stats['rows']} rows got a Record ID "
        f"({stats['multiple']} had more than one deal, see Match Note), {blank} left blank "
        f"({stats['no_match']} no match, {stats['no_loan']} missing loan number)."
    )
    log(f"Saved: {out_path}")
    return out_path, stats
