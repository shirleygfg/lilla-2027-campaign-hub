# Lilla 2027 Campaign Hub

Live dashboard of every Lilla resort campaign for 2027: timeline, live / upcoming / pipeline, resort requests, proposals, resort × campaign matrix, and 2027 sales vs target.

- **Data:** the hub Google Sheet (Campaigns, Resorts, Requests, Proposals, Sales, Settings tabs). Edit the sheet; this page reads it on every load and every 5 minutes.
- **Link:** `config.js` holds the Apps Script web app URL that serves the sheet as JSON and takes Join / Propose submissions.
- **Code:** `Code.gs` is the copy of the script bound to the sheet.
