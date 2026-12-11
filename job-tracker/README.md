# Outlook job application tracker

Scans your personal Outlook.com / Hotmail inbox and counts how many jobs you've
applied to and how many rejections you've received.

It only **reads** mail (permission `Mail.Read`). It never sends, moves or deletes anything.

## One-time setup (about 5 minutes)

Microsoft no longer lets scripts log in with a plain password, so you register a
free "app" once to get a **client ID**:

1. Go to <https://entra.microsoft.com> (or portal.azure.com) and sign in with your Outlook account.
2. **App registrations → New registration**
   - Name: `Job Tracker`
   - Supported account types: **Personal Microsoft accounts only**
   - Redirect URI: leave empty
   - Click **Register**.
3. Copy the **Application (client) ID** from the overview page.
4. Open **Authentication** → set **Allow public client flows** to **Yes** → **Save**.
5. Open **API permissions** → check that `Microsoft Graph › Mail.Read` (Delegated) is listed;
   if not, **Add a permission → Microsoft Graph → Delegated → Mail.Read**.

## Run it

```bash
cd job-tracker
pip install -r requirements.txt
export OUTLOOK_CLIENT_ID="paste-your-client-id-here"     # Windows: set OUTLOOK_CLIENT_ID=...

python job_tracker.py                       # last 365 days
python job_tracker.py --since 2026-01-01    # from a specific date
python job_tracker.py --show                # list every matched email
python job_tracker.py --csv results.csv     # save matches to a spreadsheet
```

The first run prints a code and a link (`https://microsoft.com/devicelogin`).
Open it, enter the code, sign in and approve. Your login is cached in
`.token_cache.json`, so later runs skip this step. Delete that file to log out.

## Example output

```
==================================================
 Emails scanned:                    4210
 Application confirmation emails:   87
 Rejection emails:                  41
--------------------------------------------------
 Companies applied to (estimate):   79
 Companies that rejected you:       38
 Still pending / no answer:         41
 Rejection rate:                    48%
==================================================
```

## How it decides

Keyword matching on the subject and body:

- **Rejection**: "unfortunately", "not moving forward", "other candidates", "position has been filled", ...
- **Application**: "thank you for applying", "we received your application", "your application for", ...
- Job-alert / "recommended jobs" emails are ignored.

It won't be perfect: applications that never sent a confirmation email can't be
counted. Run with `--show` or `--csv` to check the results, and edit the
`REJECTION_PATTERNS` / `APPLICATION_PATTERNS` lists at the top of
`job_tracker.py` to tune it.
