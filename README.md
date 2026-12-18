# BOGS 2027 Subscription Form

Web form for the Bhopal Obstetric & Gynaecological Society 2027 subscription.

- `index.html` – the form (static page, host with GitHub Pages / Netlify). Submissions are sent to Google Sheets.
- `Code.gs` – Google Apps Script (paste into Extensions > Apps Script of the Sheet, deploy as Web app, access: Anyone). Put the `/exec` URL in `SCRIPT_URL` inside `index.html`.
