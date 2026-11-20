"""
Contact Matcher
---------------
Drop an Elementix contact export (.xlsx or .csv). For every row it takes
Phone 1 and Phone 2 and looks them up against HubSpot contacts (read only).
A phone matches a contact if it equals the contact's Phone Number or Mobile
Phone Number, compared on the last 10 digits so formatting does not matter.

It saves the same sheet next to the original with two columns added in front:

  - Record ID    the matching contact. Blank if no contact matched.
                 If more than one contact matches, the most recently updated
                 contact is used.
  - Match Note   lists the other contact IDs when more than one matched.
                 Skip this column when importing.

Every other column is left exactly as it came in. Phone 3 is ignored.
Nothing is ever written to HubSpot.
"""

import re
from pathlib import Path

from shared.hubspot_client import SearchError, multiple_note, pick_most_recent, search_all
from shared.sheets import clean_text, find_column, output_path, read_sheet, write_sheet

# ----------------------------------------------------------------------------
# What the app shows
# ----------------------------------------------------------------------------
NAME = "Contact Matcher"
DROP_HINT = "Drop an Elementix contact .xlsx or .csv file here"
SCOPE = "crm.objects.contacts.read"

# ----------------------------------------------------------------------------
# Settings (edit these if anything changes)
# ----------------------------------------------------------------------------
OUTPUT_SUFFIX = "_matched"
CHUNK_SIZE = 50           # phone numbers per search request

# Sheet columns to look up, compared after normalizing the header
# (lowercase, everything that is not a letter or digit removed)
PHONE_HEADERS = [{"phone1"}, {"phone2"}]

# HubSpot contact properties a sheet phone is compared against
CONTACT_PHONE_PROPERTIES = ["phone", "mobilephone"]

# HubSpot's standardized copies of those two properties (digits only, no
# country code). Searching these is what makes formatting not matter.
SEARCH_PROPERTIES = [
    "hs_searchable_calculated_phone_number",
    "hs_searchable_calculated_mobile_number",
]


# ----------------------------------------------------------------------------
# Phone cleanup
# ----------------------------------------------------------------------------
def norm_phone(value):
    """Return the last 10 digits of a phone, or "" if there are not 10 digits."""
    text = clean_text(value)
    if not text:
        return ""
    # Drop an extension like "x12" or "ext. 12" before pulling digits
    ext = re.search(r"(?i)\s*(ext\.?|x|#)\s*\d+\s*$", text)
    if ext and len(re.sub(r"\D", "", text[:ext.start()])) >= 10:
        text = text[:ext.start()]
    digits = re.sub(r"\D", "", text)
    if len(digits) < 10:
        return ""
    return digits[-10:]


# ----------------------------------------------------------------------------
# HubSpot lookup (read only)
# ----------------------------------------------------------------------------
def _add(found, contacts, wanted):
    for contact in contacts:
        props = contact.get("properties", {})
        keys = {norm_phone(props.get(p)) for p in CONTACT_PHONE_PROPERTIES + SEARCH_PROPERTIES}
        for key in keys & wanted:
            found.setdefault(key, {})[contact["id"]] = contact.get("updatedAt", "")


def lookup_contacts(token, phones, log=print):
    """Return {10 digit phone: {contact record id: updatedAt}} for every phone found."""
    unique = sorted({p for p in phones if p})
    wanted = set(unique)
    properties = CONTACT_PHONE_PROPERTIES + SEARCH_PROPERTIES
    found = {}
    for start in range(0, len(unique), CHUNK_SIZE):
        chunk = unique[start:start + CHUNK_SIZE]
        log(f"Looking up phones {start + 1} to {start + len(chunk)} of {len(unique)}...")
        try:
            # One filter group per property = phone OR mobile
            groups = [
                {"filters": [{"propertyName": prop, "operator": "IN", "values": chunk}]}
                for prop in SEARCH_PROPERTIES
            ]
            _add(found, search_all(token, "contacts", groups, properties, SCOPE), wanted)
        except SearchError as err:
            # Batch search was refused, fall back to one phone at a time
            log(f"Batch lookup failed ({err.status}), switching to one at a time...")
            for value in chunk:
                groups = [
                    {"filters": [{"propertyName": prop, "operator": "EQ", "value": value}]}
                    for prop in SEARCH_PROPERTIES
                ]
                _add(found, search_all(token, "contacts", groups, properties, SCOPE), wanted)
    return found


# ----------------------------------------------------------------------------
# The actual transform
# ----------------------------------------------------------------------------
def row_phones(df, phone_cols):
    """One list of clean 10 digit phones per row (Phone 1 and Phone 2 only)."""
    rows = []
    for i in range(len(df)):
        phones = []
        for col in phone_cols:
            phone = norm_phone(df[col].iloc[i])
            if phone and phone not in phones:
                phones.append(phone)
        rows.append(phones)
    return rows


def build_output(df, phones_by_row, found):
    """Return (new dataframe, stats dict). `found` comes from lookup_contacts."""
    out = df.copy()
    stats = {"rows": len(out), "matched": 0, "no_match": 0, "multiple": 0, "no_phone": 0}

    record_ids, notes = [], []
    for phones in phones_by_row:
        matches = {}
        for phone in phones:
            matches.update(found.get(phone, {}))
        if not phones:
            stats["no_phone"] += 1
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
                notes.append(multiple_note("contacts", others))
            else:
                notes.append("")
    out.insert(0, "Record ID", record_ids)
    out.insert(1, "Match Note", notes)
    return out, stats


def process_file(path, token, log=print):
    """Entry point the app calls. Returns (output path, stats)."""
    path = Path(path)
    log(f"Reading {path.name}...")
    any_phone = set().union(*PHONE_HEADERS)
    df, sheet, _ = read_sheet(
        path, any_phone, 'Could not find a "Phone 1" or "Phone 2" column.'
    )
    phone_cols = [c for c in (find_column(df.columns, a) for a in PHONE_HEADERS) if c is not None]
    for name in ("Record ID", "Match Note"):
        if name in df.columns:
            raise ValueError(f'This sheet already has a "{name}" column. Drop the original export.')
    log(f'Sheet "{sheet}": {len(df)} rows, checking {" and ".join(phone_cols)}.')
    if len(phone_cols) < len(PHONE_HEADERS):
        log("Heads up: only one of Phone 1 / Phone 2 was found, checking just that one.")

    phones_by_row = row_phones(df, phone_cols)
    found = lookup_contacts(token, [p for phones in phones_by_row for p in phones], log)
    out, stats = build_output(df, phones_by_row, found)
    out_path = write_sheet(out, output_path(path, OUTPUT_SUFFIX))

    blank = stats["no_match"] + stats["no_phone"]
    log(
        f"Done. {stats['matched']} of {stats['rows']} rows got a Record ID "
        f"({stats['multiple']} had more than one contact, see Match Note), {blank} left blank "
        f"({stats['no_match']} no match, {stats['no_phone']} no usable phone)."
    )
    log(f"Saved: {out_path}")
    return out_path, stats
