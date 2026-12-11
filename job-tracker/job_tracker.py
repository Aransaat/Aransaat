#!/usr/bin/env python3
"""
Count job applications and rejections in a personal Outlook.com / Hotmail inbox.

It signs in to your Microsoft account through Microsoft Graph (read-only mail
access), scans your emails since a given date, and sorts them into
"application confirmation", "rejection" or "ignored" using keyword rules.

Usage:
    python job_tracker.py                      # last 365 days
    python job_tracker.py --since 2026-01-01   # since a date
    python job_tracker.py --csv results.csv    # also save every match to a CSV

See README.md in this folder for the one-time setup (an Azure app client ID).
"""

import argparse
import csv
import datetime as dt
import html
import os
import re
import sys
from collections import Counter

try:
    import msal
    import requests
except ImportError:
    sys.exit("Missing packages. Run:  pip install -r requirements.txt")

GRAPH = "https://graph.microsoft.com/v1.0"
SCOPES = ["Mail.Read"]
# "consumers" = personal Microsoft accounts (outlook.com, hotmail.com, live.com)
AUTHORITY = "https://login.microsoftonline.com/consumers"
CACHE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".token_cache.json")

# --------------------------------------------------------------------------
# Classification rules. Edit these lists to tune what gets counted.
# Rejection is checked first, because rejection emails often also say
# "thank you for applying".
# --------------------------------------------------------------------------
REJECTION_PATTERNS = [
    r"unfortunately",
    r"regret to inform",
    r"not (?:be )?moving forward",
    r"(?:decided|chosen|decision) to (?:move|proceed|go) forward with other",
    r"(?:move|moving|proceed|proceeding) with other candidates",
    r"pursue other candidates",
    r"other candidates whose (?:skills|experience|qualifications)",
    r"(?:will|have) not be(?:en)? selected",
    r"not been selected",
    r"were not selected",
    r"no longer (?:being )?considered",
    r"position has (?:been|now been) filled",
    r"role has (?:been|now been) filled",
    r"not (?:a|the right) (?:match|fit) (?:for|at this time)",
    r"will not be progressing",
    r"not to progress your application",
    r"unable to offer you",
    r"after careful (?:review|consideration)",
    r"we have decided not to",
    r"we won't be moving",
    r"we will not be proceeding",
]

APPLICATION_PATTERNS = [
    r"thank(?:s| you) for (?:your )?(?:applying|application)",
    r"thank(?:s| you) for (?:your )?interest in",
    r"(?:we(?:'ve| have)|has been) received? your application",
    r"your application (?:has been|was) (?:received|submitted|sent)",
    r"application (?:received|submitted|confirmation)",
    r"your application (?:for|to) ",
    r"you applied (?:for|to)",
    r"we(?:'ve| have) got your application",
    r"successfully (?:applied|submitted)",
]

# Ignore obvious non-application mail (job alerts, newsletters) even if they match.
IGNORE_PATTERNS = [
    r"job alert",
    r"jobs? (?:you may|you might) (?:be interested|like)",
    r"recommended jobs",
    r"new jobs? (?:for you|matching)",
    r"unsubscribe from (?:this|these) job alerts?",
]

REJ_RE = re.compile("|".join(REJECTION_PATTERNS), re.I)
APP_RE = re.compile("|".join(APPLICATION_PATTERNS), re.I)
IGN_RE = re.compile("|".join(IGNORE_PATTERNS), re.I)


def classify(subject: str, body: str) -> str:
    """Return 'rejection', 'application' or 'other'."""
    text = f"{subject}\n{body}"
    if IGN_RE.search(subject or ""):
        return "other"
    # A rejection must also look job-related, so a random "unfortunately"
    # in a shipping email isn't counted.
    job_related = re.search(r"\b(?:application|applying|applied|candidate|position|role|opportunity)\b", text, re.I)
    if job_related and REJ_RE.search(text):
        return "rejection"
    if APP_RE.search(text):
        return "application"
    return "other"


# --------------------------------------------------------------------------
# Microsoft sign-in
# --------------------------------------------------------------------------
def get_token(client_id: str) -> str:
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE) as f:
            cache.deserialize(f.read())

    app = msal.PublicClientApplication(client_id, authority=AUTHORITY, token_cache=cache)

    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            sys.exit(f"Could not start sign-in: {flow.get('error_description', flow)}")
        print(flow["message"])  # "To sign in, open https://microsoft.com/devicelogin and enter code XXXX"
        result = app.acquire_token_by_device_flow(flow)

    if "access_token" not in result:
        sys.exit(f"Sign-in failed: {result.get('error_description', result)}")

    if cache.has_state_changed:
        with open(CACHE_FILE, "w") as f:
            f.write(cache.serialize())
        try:
            os.chmod(CACHE_FILE, 0o600)
        except OSError:
            pass
    return result["access_token"]


# --------------------------------------------------------------------------
# Fetch mail
# --------------------------------------------------------------------------
def strip_html(s: str) -> str:
    s = re.sub(r"(?is)<(script|style).*?</\1>", " ", s or "")
    s = re.sub(r"<[^>]+>", " ", s)
    return re.sub(r"\s+", " ", html.unescape(s))


def iter_messages(token: str, since: dt.date, folder: str | None):
    headers = {
        "Authorization": f"Bearer {token}",
        "Prefer": 'outlook.body-content-type="text"',
    }
    base = f"{GRAPH}/me/mailFolders/{folder}/messages" if folder else f"{GRAPH}/me/messages"
    params = {
        "$select": "subject,from,receivedDateTime,body",
        "$filter": f"receivedDateTime ge {since.isoformat()}T00:00:00Z",
        "$orderby": "receivedDateTime desc",
        "$top": "100",
    }
    url, first = base, True
    while url:
        r = requests.get(url, headers=headers, params=params if first else None, timeout=60)
        if r.status_code == 429:  # throttled
            import time
            time.sleep(int(r.headers.get("Retry-After", "5")))
            continue
        r.raise_for_status()
        data = r.json()
        yield from data.get("value", [])
        url, first = data.get("@odata.nextLink"), False


def sender_of(msg) -> tuple[str, str]:
    addr = (msg.get("from") or {}).get("emailAddress") or {}
    return addr.get("name", ""), addr.get("address", "")


def company_guess(name: str, address: str) -> str:
    """Best-effort company name from the sender, for de-duplication."""
    domain = address.split("@")[-1].lower() if "@" in address else ""
    # Applicant tracking systems send on behalf of companies; use the display name then.
    ats = ("greenhouse", "lever.co", "workday", "myworkday", "smartrecruiters", "icims",
           "taleo", "jobvite", "ashbyhq", "bamboohr", "linkedin", "indeed", "successfactors",
           "recruitee", "workable", "breezy", "jazzhr", "teamtailor", "gmail", "outlook", "hotmail")
    if not domain or any(a in domain for a in ats):
        cleaned = re.sub(r"(?i)\b(careers?|recruiting|talent( acquisition)?|hiring( team)?|jobs?|hr|no-?reply|team)\b", "", name)
        return re.sub(r"[\s@|\-–]+$", "", cleaned).strip() or name or domain
    parts = domain.split(".")
    return parts[-2] if len(parts) >= 2 else domain


def main():
    p = argparse.ArgumentParser(description="Count job applications and rejections in Outlook mail.")
    p.add_argument("--client-id", default=os.environ.get("OUTLOOK_CLIENT_ID"),
                   help="Azure app (client) ID. Or set OUTLOOK_CLIENT_ID.")
    p.add_argument("--since", default=None, help="Start date YYYY-MM-DD (default: 365 days ago)")
    p.add_argument("--folder", default=None,
                   help="Only scan one folder, e.g. inbox. Default scans all folders.")
    p.add_argument("--csv", default=None, help="Write every matched email to this CSV file")
    p.add_argument("--show", action="store_true", help="Print each matched email")
    args = p.parse_args()

    if not args.client_id:
        sys.exit("Provide --client-id or set OUTLOOK_CLIENT_ID (see README.md).")
    since = dt.date.fromisoformat(args.since) if args.since else dt.date.today() - dt.timedelta(days=365)

    token = get_token(args.client_id)
    print(f"Scanning mail since {since} ...")

    rows, scanned = [], 0
    for msg in iter_messages(token, since, args.folder):
        scanned += 1
        if scanned % 500 == 0:
            print(f"  {scanned} emails scanned...")
        subject = msg.get("subject") or ""
        body = (msg.get("body") or {}).get("content") or ""
        if (msg.get("body") or {}).get("contentType") == "html":
            body = strip_html(body)
        kind = classify(subject, body[:20000])
        if kind == "other":
            continue
        name, address = sender_of(msg)
        rows.append({
            "date": (msg.get("receivedDateTime") or "")[:10],
            "type": kind,
            "company": company_guess(name, address),
            "from_name": name,
            "from_address": address,
            "subject": subject,
        })

    apps = [r for r in rows if r["type"] == "application"]
    rejs = [r for r in rows if r["type"] == "rejection"]
    applied_companies = {r["company"].lower() for r in apps}
    rejected_companies = {r["company"].lower() for r in rejs}
    all_companies = applied_companies | rejected_companies

    print()
    print("=" * 50)
    print(f" Emails scanned:                    {scanned}")
    print(f" Application confirmation emails:   {len(apps)}")
    print(f" Rejection emails:                  {len(rejs)}")
    print("-" * 50)
    print(f" Companies applied to (estimate):   {len(all_companies)}")
    print(f" Companies that rejected you:       {len(rejected_companies)}")
    print(f" Still pending / no answer:         {len(all_companies - rejected_companies)}")
    if all_companies:
        print(f" Rejection rate:                    {len(rejected_companies) / len(all_companies):.0%}")
    print("=" * 50)

    by_month = Counter((r["date"][:7], r["type"]) for r in rows)
    months = sorted({m for m, _ in by_month})
    if months:
        print("\n Month      Applied  Rejected")
        for m in months:
            print(f" {m}   {by_month[(m, 'application')]:>7}  {by_month[(m, 'rejection')]:>8}")

    if args.show:
        print()
        for r in rows:
            print(f"{r['date']}  {r['type']:<11}  {r['company'][:25]:<25}  {r['subject'][:70]}")

    if args.csv:
        with open(args.csv, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()) if rows else
                               ["date", "type", "company", "from_name", "from_address", "subject"])
            w.writeheader()
            w.writerows(rows)
        print(f"\nSaved {len(rows)} matched emails to {args.csv}")

    print("\nNote: counts come from keyword matching. Use --show or --csv to check them,"
          "\nand edit the pattern lists at the top of the script to tune it.")


if __name__ == "__main__":
    main()
