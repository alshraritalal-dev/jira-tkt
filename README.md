# OPS Ticket Portal

OPS Ticket Portal is a Google Apps Script web application for OPS agents and team leaders to review, search, update, and monitor Jira-related support tickets from Google Sheets.

## Architecture Overview

The project is intentionally kept as a flat Google Apps Script workspace so it can be pushed directly with `clasp`.

- `App.gs`: Web app entrypoint and page routing.
- `Auth.gs`: OPS and leader access flow, session creation, and redirect logic.
- `Config.gs`: Safe configuration layer with placeholder defaults and Script Properties support.
- `Helpers.gs`: Shared utilities, spreadsheet access, caching, and normalization helpers.
- `Tickets.gs`: Ticket loading, filtering, search, aggregation, and save operations.
- `Notifications.gs`: Overdue notification email generation and delivery.
- `index.html`: Login experience.
- `Agent.html`: Agent dashboard UI and client-side interactions.
- `Leader.html`: Team leader dashboard UI, analytics, and bulk workflows.

## Tech Stack

- Google Apps Script (V8 runtime)
- Google Sheets as the primary data store
- Google Apps Script HTML Service
- Vanilla JavaScript, HTML, and CSS
- Google Apps Script services: `CacheService`, `LockService`, `MailApp`, `DriveApp`, `PropertiesService`
- `clasp` for local development and deployment

## Configuration

This repository is sanitized for public sharing. Real deployment values are not stored in source control.

Use Script Properties in Apps Script for the following keys:

- `TICKETS_SPREADSHEET_ID`
- `TICKETS_SHEET_URL` (optional if ID is set)
- `TICKETS_SHEET_GID` (optional)
- `SHEET_NAME`
- `TEAM_LEADER_CODES`
- `CONTACTS_SPREADSHEET_ID`
- `CONTACTS_SHEET_URL` (optional if ID is set)
- `LOGO_FILE_ID` (optional)
- `NEW_TICKET_FORM_URL` (optional)
- `WEB_APP_EXEC_URL` (optional fallback for non-deployed contexts)

`.env.example` is included only as a reference sheet for the required values.

## How to Run

1. Install the Google Apps Script CLI:

   ```bash
   npm install -g @google/clasp
   ```

2. Authenticate `clasp`:

   ```bash
   clasp login
   ```

3. Copy `.clasp.json.example` to `.clasp.json` and set your real Apps Script `scriptId`.

4. Open the Apps Script project settings and add the required Script Properties listed above.

5. Push the project:

   ```bash
   clasp push
   ```

6. Deploy the project as a web app from Apps Script and grant access according to your organization policy.

## Required Data Shape

The ticket sheet is expected to contain headers compatible with the aliases defined in `Config.gs`, including fields such as Jira ticket ID, OPS ID, customer details, status, comments, and timestamps.

## Notes

- The repo does not commit real Google resource IDs or deployment URLs.
- `.clasp.json` is intentionally ignored to avoid exposing a real Script ID.
- The dashboards support both direct spreadsheet IDs and URL-based sheet access through Script Properties.
