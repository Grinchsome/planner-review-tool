# Planner Review Tool

A static browser app for reviewing the monthly Excel Project/VS planner and syncing selected entries directly to Google Calendar or Outlook Calendar.

## Deploy

Extract the release ZIP. Use the extracted files as the root of a new GitHub repository. In the repository, open **Settings → Pages**, choose **Deploy from a branch**, then select **main** and **/ (root)**. Open the published HTTPS page. Deploy the supplied app files only.

The [setup and migration guide](setup.html) covers desktop settings, Google Cloud, Microsoft Entra, mileage and calendar reconciliation. It is also available from the published app.

## Repository files

- `index.html`, `styles.css`, `app.mjs` provide the interface and workflow.
- `workbook.mjs` reads the supported Excel worksheet layout locally.
- `model.mjs` applies planner rules and computes calendar differences.
- `mileage.mjs` looks up return driving mileage for two UK postcodes when requested.
- `calendar.mjs` and `outlook-callback.*` handle provider sign-in and calendar operations.
- `setup.html` contains deployment and user instructions.

No build step, API server or installation dependencies are required. For local use, serve the extracted files at a loopback origin with a static server. For example, with Python installed, run `python -m http.server 8000 --bind 127.0.0.1` from the extracted folder and open `http://localhost:8000/`. Use a current version of Edge or Chrome and register this exact local origin and callback separately if testing OAuth locally.
