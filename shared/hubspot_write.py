"""
HubSpot calls the Loan Importer needs beyond search:

  - reading settings (property options, owners, association labels)
  - looking up contacts by email and reading a deal's associations
  - creating and updating deals and contacts, and labeling associations

Only the Loan Importer uses this file. The matchers still go through
hubspot_client.py, which never writes.
"""

import os
import re
import time

import requests

from shared.hubspot_client import TokenError

API_BASE = os.environ.get("HUBSPOT_API_BASE", "https://api.hubapi.com").rstrip("/")
API_VERSION = "2026-09"
FALLBACK_VERSION = "2026-03"   # only used if an endpoint has no 2026-09 release yet
CALL_PAUSE = 0.12              # seconds between calls, keeps us under the burst limit
BATCH_SIZE = 100


class HubSpotError(Exception):
    """HubSpot refused a call for a reason other than the token."""

    def __init__(self, status, text):
        self.status = status
        self.text = text
        needs = missing_required(self)
        if needs:
            fields = ", ".join(sorted({need for need, _ in needs}))
            rule_on = ", ".join(sorted({rule for _, rule in needs}))
            message = (f"HubSpot requires {fields} to be filled in before {rule_on} can be set "
                       "(a conditional required rule in the property settings)")
        else:
            message = f"HubSpot said no ({status}): {text[:300]}"
        super().__init__(message)


class ScopeError(HubSpotError):
    """HubSpot refused the call because the token is missing a scope."""


# ----------------------------------------------------------------------------
# One place every call goes through
# ----------------------------------------------------------------------------
def _call(token, method, path, body=None, params=None, ok=(200, 201, 204, 207)):
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    url = f"{API_BASE}{path}"
    resp = None
    for attempt in range(6):
        resp = requests.request(method, url, headers=headers, json=body, params=params, timeout=30)
        if resp.status_code == 429 or resp.status_code >= 500:
            time.sleep(1.5 * (attempt + 1))
            continue
        break
    time.sleep(CALL_PAUSE)
    if resp.status_code == 401:
        raise TokenError("HubSpot rejected the token (check it is valid).")
    if resp.status_code == 403:
        raise ScopeError(resp.status_code, resp.text)
    if resp.status_code not in ok:
        raise HubSpotError(resp.status_code, resp.text)
    return resp


def _json(resp):
    try:
        return resp.json()
    except ValueError:
        return {}


def missing_required(error):
    """
    Fields HubSpot wants filled in because of a conditional required rule, as
    [(field it needs, field the rule is on)]. Empty when that is not the problem.
    """
    return sorted(set(re.findall(
        r"([A-Za-z0-9_]+) is required because of a conditional property rule based on \[([A-Za-z0-9_]+)\]",
        error.text,
    )))


def bad_properties(error):
    """Property names HubSpot complained about in a 400, pulled from its message."""
    return sorted(set(re.findall(r'\\?"name\\?"\s*:\s*\\?"([A-Za-z0-9_]+)\\?"', error.text)))


# ----------------------------------------------------------------------------
# Settings (read only)
# ----------------------------------------------------------------------------
def get_property_options(token, object_type):
    """Return {property name: {"type": ..., "options": [(label, value), ...]}}."""
    data = _json(_call(token, "GET", f"/crm/properties/{API_VERSION}/{object_type}"))
    out = {}
    for prop in data.get("results", []):
        out[prop["name"]] = {
            "type": prop.get("type", ""),
            "options": [(o.get("label", ""), o.get("value", "")) for o in prop.get("options") or []],
        }
    return out


def get_owners(token):
    """Return every active owner as {"id", "firstName", "lastName", "email"}."""
    for version in (API_VERSION, FALLBACK_VERSION):
        owners, after = [], None
        try:
            while True:
                params = {"limit": 100}
                if after:
                    params["after"] = after
                data = _json(_call(token, "GET", f"/crm/owners/{version}", params=params))
                owners.extend(data.get("results", []))
                after = data.get("paging", {}).get("next", {}).get("after")
                if not after:
                    return owners
        except HubSpotError as err:
            if err.status == 404 and version != FALLBACK_VERSION:
                continue
            raise
    return []


def get_association_labels(token, from_type, to_type):
    """Return {label: (category, type id)} for labeled associations between two objects."""
    data = _json(_call(token, "GET", f"/crm/associations/{API_VERSION}/{from_type}/{to_type}/labels"))
    return {
        r["label"]: (r.get("category", "USER_DEFINED"), r["typeId"])
        for r in data.get("results", []) if r.get("label")
    }


# ----------------------------------------------------------------------------
# Lookups (read only)
# ----------------------------------------------------------------------------
def contacts_by_email(token, emails, properties):
    """
    Return {email (lowercase): contact} for every email HubSpot knows. A contact
    is found by its main email or any additional email on the record.
    """
    wanted = sorted({e.lower() for e in emails if e})
    found = {}
    props = sorted(set(properties) | {"email", "hs_additional_emails"})
    for start in range(0, len(wanted), BATCH_SIZE):
        chunk = wanted[start:start + BATCH_SIZE]
        body = {"idProperty": "email", "properties": props, "inputs": [{"id": e} for e in chunk]}
        data = _json(_call(token, "POST", f"/crm/objects/{API_VERSION}/contacts/batch/read", body))
        for contact in data.get("results", []):
            p = contact.get("properties", {})
            known = {str(p.get("email") or "").lower()}
            known |= {e.strip().lower() for e in str(p.get("hs_additional_emails") or "").split(";")}
            for email in known & set(chunk):
                found[email] = contact
    return found


def read_associations(token, from_type, to_type, ids):
    """Return {from id: {to id: [(category, type id, label), ...]}}."""
    out = {}
    ids = [str(i) for i in ids]
    for start in range(0, len(ids), BATCH_SIZE):
        body = {"inputs": [{"id": i} for i in ids[start:start + BATCH_SIZE]]}
        data = _json(_call(
            token, "POST", f"/crm/associations/{API_VERSION}/{from_type}/{to_type}/batch/read", body
        ))
        for result in data.get("results", []):
            links = out.setdefault(str(result.get("from", {}).get("id")), {})
            for to in result.get("to", []):
                links[str(to.get("toObjectId"))] = [
                    (t.get("category"), t.get("typeId"), t.get("label"))
                    for t in to.get("associationTypes", [])
                ]
    return out


# ----------------------------------------------------------------------------
# Writes
# ----------------------------------------------------------------------------
def create_record(token, object_type, properties, associations=None):
    body = {"properties": properties}
    if associations:
        body["associations"] = associations
    data = _json(_call(token, "POST", f"/crm/objects/{API_VERSION}/{object_type}", body))
    return str(data.get("id"))


def update_record(token, object_type, record_id, properties):
    _call(token, "PATCH", f"/crm/objects/{API_VERSION}/{object_type}/{record_id}", {"properties": properties})
    return str(record_id)


def write_record(token, object_type, properties, record_id=None, associations=None):
    """
    Create (record_id is None) or update a record. If HubSpot rejects specific
    properties, try once more without them so one bad value does not sink the
    whole record. Returns (record id, [dropped property names], HubSpot's message).
    """
    def send(props):
        if record_id is None:
            return create_record(token, object_type, props, associations)
        return update_record(token, object_type, record_id, props)

    try:
        return send(properties), [], ""
    except HubSpotError as err:
        if err.status != 400:
            raise
        needs = missing_required(err)
        if needs:
            # A rule says "to set X you must also fill in Y". A new record cannot be
            # saved without X (a deal needs its stage), so there is nothing to retry.
            # An existing record keeps its old X and still gets everything else.
            if record_id is None:
                raise
            dropped = sorted({rule for _, rule in needs if rule in properties})
            why = str(err)
        else:
            dropped = [name for name in bad_properties(err) if name in properties]
            why = err.text[:300]
        if not dropped:
            raise
        slim = {k: v for k, v in properties.items() if k not in dropped}
        return send(slim), dropped, why


def existing_contact_id(error):
    """When a create hits "Contact already exists", HubSpot names the record. Return its id."""
    match = re.search(r"Existing ID:\s*(\d+)", error.text)
    return match.group(1) if match else None


def set_association(token, from_type, from_id, to_type, to_id, types):
    """
    Associate two records with exactly these labels. types is a list of
    (category, type id). HubSpot replaces the labels on the pair with what is
    sent, so pass the ones already there too if they should stay.
    """
    body = [{"associationCategory": c, "associationTypeId": t} for c, t in types]
    _call(
        token, "PUT",
        f"/crm/objects/{API_VERSION}/{from_type}/{from_id}/associations/{to_type}/{to_id}", body,
    )
