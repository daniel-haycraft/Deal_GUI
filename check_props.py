"""
One-time check: lists HubSpot's hidden "searchable" contact properties so we
can confirm the names the Contact Matcher searches. Read only.

Put this next to app.py and run:
    .venv\\Scripts\\python.exe check_props.py
"""

import requests

from shared.hubspot_client import load_token

token = load_token()
if not token:
    raise SystemExit("No HUBSPOT_TOKEN found in .env")

r = requests.get(
    "https://api.hubapi.com/crm/properties/2026-09/contacts",,
    headers={"Authorization": f"Bearer {token}"},
    timeout=30,
)
print("status:", r.status_code)
if r.status_code != 200:
    raise SystemExit(r.text[:300])

names = [p for p in r.json().get("results", []) if "searchable" in p["name"]]
if not names:
    print("No searchable properties found.")
for p in names:
    print(p["name"], "| hidden:", p.get("hidden"))