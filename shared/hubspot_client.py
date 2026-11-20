"""
HubSpot plumbing shared by every automation.

  - token storage (.env next to app.py, HUBSPOT_TOKEN=xxxx)
  - read-only CRM search with retries and paging
  - picking the most recently updated record when more than one matches

Nothing in here ever writes to HubSpot.
"""

import os
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

import requests

# Folder app.py (or the packaged exe) lives in
if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).parent
else:
    APP_DIR = Path(__file__).resolve().parent.parent
ENV_PATH = APP_DIR / ".env"

SEARCH_URL = "https://api.hubapi.com/crm/objects/2026-09/{object_type}/search"
PAGE_SIZE = 100
SEARCH_PAUSE = 0.3        # seconds between search calls (search API allows 5 per second)


class TokenError(Exception):
    """HubSpot rejected the token (bad token or missing scope)."""


class SearchError(Exception):
    """HubSpot refused a search for any other reason."""

    def __init__(self, status, text):
        super().__init__(f"HubSpot search failed ({status}): {text[:300]}")
        self.status = status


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
# Search (read only)
# ----------------------------------------------------------------------------
def _post(token, object_type, body):
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    url = SEARCH_URL.format(object_type=object_type)
    for attempt in range(6):
        resp = requests.post(url, headers=headers, json=body, timeout=30)
        if resp.status_code == 429 or resp.status_code >= 500:
            time.sleep(1.5 * (attempt + 1))
            continue
        return resp
    return resp


def search_all(token, object_type, filter_groups, properties, scope=""):
    """
    Run one search, follow paging, and return every result as a list.
    object_type is "deals", "contacts", etc. filter_groups is the HubSpot
    filterGroups list (groups are OR'd together, filters inside a group are AND'd).
    """
    results = []
    after = None
    while True:
        body = {"filterGroups": filter_groups, "properties": properties, "limit": PAGE_SIZE}
        if after:
            body["after"] = after
        resp = _post(token, object_type, body)
        if resp.status_code in (401, 403):
            need = f" and has {scope}" if scope else ""
            raise TokenError(f"HubSpot rejected the token (check it is valid{need}).")
        if resp.status_code != 200:
            raise SearchError(resp.status_code, resp.text)
        data = resp.json()
        results.extend(data.get("results", []))
        after = data.get("paging", {}).get("next", {}).get("after")
        time.sleep(SEARCH_PAUSE)
        if not after:
            return results


# ----------------------------------------------------------------------------
# More than one match
# ----------------------------------------------------------------------------
def _when(stamp):
    try:
        return datetime.fromisoformat(str(stamp).replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return datetime.min.replace(tzinfo=timezone.utc)


def pick_most_recent(matches):
    """
    matches is {record id: updatedAt}. Returns (winning id, [other ids]) where
    the winner is the most recently updated record.
    """
    ordered = sorted(matches, key=lambda rid: (_when(matches[rid]), rid), reverse=True)
    return ordered[0], ordered[1:]


def multiple_note(kind, others):
    """Text for the Match Note column, e.g. kind="deals"."""
    return (
        f"{len(others) + 1} {kind} matched, used the most recently updated. "
        f"Others: {', '.join(others)}"
    )
