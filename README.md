# Sheets Mail Merge

A small, self-hosted mail merge tool for Gmail and Google Sheets, built on Google Apps Script.

Write a formatted email in a simple editor, connect any Google Sheet with names and emails, preview each personalised message, and send — all from your own Google account. No third-party servers, no add-on subscriptions.

## Features

- **Rich-text editor** — bold, italic, underline, bullet and numbered lists, links. Paste from Google Docs, Word, or Gmail and only basic formatting is kept.
- **Any Google Sheet** — paste a sheet link, pick a tab. The `Email` column is detected automatically.
- **Personalisation** — every column header becomes a placeholder: `{{Name}}`, `{{Batch}}`, `{{City}}` … in the subject or body.
- **Live preview** — step through recipients and see exactly what each person will receive.
- **Send test to me** before sending to everyone.
- **Safe re-runs** — each row is marked `SENT` (with a timestamp) in a `Mail Status` column. Interrupted sends resume without duplicates.
- **Progress bar and Stop button**, daily quota display, invalid-email detection.
- **Autosaved draft** — your subject, body and settings are kept between visits.
- **Minimal permissions** — only *send email as you*, *Google Sheets*, and *your email address*. It cannot read or delete your inbox.

## Setup (about 5 minutes)

### Option A — copy and paste

1. Go to [script.google.com](https://script.google.com) → **New project**. Rename it (e.g. "Mail Merge").
2. Replace the contents of `Code.gs` with [`src/Code.gs`](src/Code.gs).
3. Click **+** → **HTML**, name it exactly `Index`, and paste [`src/Index.html`](src/Index.html).
4. **Project Settings** (⚙️) → tick **Show "appsscript.json" manifest file in editor**. Back in the editor, replace `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. **Deploy → New deployment** → type **Web app** → *Execute as:* **Me**, *Who has access:* **Only myself** → **Deploy**.
6. Approve the permissions, then bookmark the web app URL.

> On the consent screen Google may say the app is unverified — this is normal for your own scripts. Click **Advanced → Go to (project name)**.

### Option B — with clasp

```bash
npm install -g @google/clasp
clasp login
clasp create --type standalone --title "Mail Merge" --rootDir src
clasp push
clasp deploy
```

Then open the project (`clasp open`) and follow step 5 above to get a Web app URL, or use the URL from `clasp deployments`.

## Usage

1. Prepare a Google Sheet with a header row. It needs an **Email** column; any other columns (Name, Batch …) are optional.

   | Name  | Email             | Batch |
   |-------|-------------------|-------|
   | Priya | priya@example.com | 2019  |

2. Open the web app, paste the sheet link, click **Connect**, pick the tab.
3. Write the subject and body. Insert fields with the **+ Insert field** menu or the chips under the editor.
4. Check the preview, click **Send test to me**, then **Send to all**.
5. To send a *new* email to the *same* list, click **Reset status** first (otherwise rows marked `SENT` are skipped).

## Limits

Apps Script enforces Gmail sending quotas per day (roughly **100 recipients** for personal Gmail accounts and **1,500** for Google Workspace accounts — see Google's [quota page](https://developers.google.com/apps-script/guides/services/quotas)). The app shows your remaining quota at the top and stops cleanly when it runs out; run it again the next day and it continues where it left off.

## Updating

After changing the code: **Deploy → Manage deployments → Edit (✏️) → Version: New version → Deploy**. Otherwise your bookmarked URL keeps running the old version.

## Project structure

```
src/
  Code.gs           Server side: reads the sheet, sends mail, writes status
  Index.html        The web app UI (editor, preview, send)
  appsscript.json   Manifest: minimal OAuth scopes and web app settings
```

## License

[MIT](LICENSE)
