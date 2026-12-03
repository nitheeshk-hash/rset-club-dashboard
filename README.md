# RSET Club Events dashboard

Collects events of RSET clubs, associations and professional bodies from the
"Events @ RSET" listing (https://www.rajagiritech.ac.in/Home/index.asp) since 1 June 2026.

- `scrape.py --full` writes `dash_events.json` (one row per event per club) and `clubs.json`.
- `index.html` is the dashboard page (stored in the Claude dashboard artifact).
- A daily cloud routine runs the collector and uploads `dash_events.json` to the dashboard.
