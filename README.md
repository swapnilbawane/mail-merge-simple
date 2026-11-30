# Sheets Mail Merge

<p align="center">
  <img src="docs/overview.png" alt="Sheets Mail Merge: write once, personalise for everyone, send from your own Gmail" width="900">
</p>

**One-time setup takes about 5 minutes. Full steps are in [Setup](#setup-about-5-minutes) below.**

A small, self-hosted mail merge tool for Gmail and Google Sheets, built on Google Apps Script.

Write a formatted email in a simple editor, connect any Google Sheet with names and emails, preview each personalised message, and send — all from your own Google account. No third-party servers, no add-on subscriptions.

## Features

- **Rich-text editor** — bold, italic, underline, bullet and numbered lists, links. Paste from Google Docs, Word, or Gmail and only basic formatting is kept.
- **Locked to one sheet** — the tool can only access the spreadsheet it's attached to. Pick a tab; the `Email` column is detected automatically.
- **Personalisation** — every column header becomes a placeholder: `{{Name}}`, `{{Batch}}`, `{{City}}` … in the subject or body.
- **Live preview** — step through recipients and see exactly what each person will receive.
- **Send test to me** before sending to everyone.
- **Safe re-runs** — each row is marked `SENT` (with a timestamp) in a `Mail Status` column. Interrupted sends resume without duplicates.
- **Approved-domains workflow** — analyze the domains in your list, approve the ones you trust, and only those addresses are emailed. Misspelled domains (`gmai.com`, `gmial.com` …) are flagged and held back.
- **Progress bar and Stop button**, daily quota display, invalid-email detection.
- **Autosaved draft** — your subject, body and settings are kept between visits.
- **Minimal permissions** — *send email as you*, *this spreadsheet only*, *show a dialog*, and *your email address*. It cannot read your inbox or any other file.

## Setup (about 5 minutes)

The tool lives **inside one Google Sheet** — your mailing-list sheet.

1. Create (or open) the Google Sheet that will hold your mailing list.
2. **Extensions → Apps Script**. Rename the project (e.g. "Mail Merge").
3. Replace the contents of `Code.gs` with [`src/Code.gs`](src/Code.gs).
4. Click **+** → **HTML**, name it exactly `Index`, and paste [`src/Index.html`](src/Index.html).
5. **Project Settings** (⚙️) → tick **Show "appsscript.json" manifest file in editor**. Back in the editor, replace `appsscript.json` with [`src/appsscript.json`](src/appsscript.json). Save.
6. Reload the sheet. A **Mail Merge** menu appears → **Open Mail Merge**. Approve the permissions on first run.

> Google may say the app is unverified — normal for your own scripts. Click **Advanced → Go to (project name)**.

## Privacy & security

- **One file only.** The script uses Google's `spreadsheets.currentonly` permission, so Google itself blocks it from opening any spreadsheet other than the one it is attached to. Keep your main database elsewhere and paste only the names and emails needed for each mailing into this sheet.
- **No outside servers.** The code makes no external network requests. Data moves only between your sheet, the script and Gmail.
- **Cannot read your inbox.** It can send mail as you, but not read, search or delete email.
- **Stored data.** Only your last draft (subject, body, sender options) is kept, in your own Apps Script user storage.
- **Who can run it.** Anyone with *edit* access to the sheet can open the tool, and emails go from *their* account. Share the sheet carefully.
- **Responsible sending.** Only email people who expect to hear from you, include a way to opt out, and follow the laws that apply to you (e.g. India's DPDP Act, CAN-SPAM, GDPR).

## Usage

1. Prepare a Google Sheet with a header row. It needs an **Email** column; any other columns (Name, Batch …) are optional.

   | Name  | Email             | Batch |
   |-------|-------------------|-------|
   | Priya | priya@example.com | 2019  |

2. **Mail Merge → Open Mail Merge**, then pick the tab.
3. Write the subject and body. Insert fields with the **+ Insert field** menu or the chips under the editor.
4. Check the preview, click **Send test to me**, then **Send to all**.
5. To send a *new* email to the *same* list, click **Reset status** first (otherwise rows marked `SENT` are skipped).

## Avoiding misdirected email

`SENT` means Gmail accepted the message, **not** that the right person received it. Misspelled domains such as `gmai.com` are often real, working mail servers, so no bounce comes back. The tool therefore uses an approve-then-send workflow:

1. **Analyze domains** — creates a *Domain Check* tab listing every email domain in your list with a count, the sheet rows it appears on, and up to five of its addresses. Domains that look like a misspelling of a common one are marked `⚠ looks like gmail.com` and listed first.
2. **Approve** — copy the domains you trust from *Domain Check* into column A of the *Approved Domains* tab (created for you). The list is kept, so later mailings only need new domains reviewed.
3. **Send** — with *Only send to domains listed in the "Approved Domains" tab* ticked (the default), every row on an unapproved domain is held back with `HOLD: domain "…" is not in Approved Domains` in its Mail Status cell. Fix the address or approve the domain, click **Refresh**, and send again.

To send to one specific held row anyway, type `APPROVED` in its Mail Status cell. If you untick the option, the tool falls back to a built-in check that holds back near-misses of common domains (edit `KNOWN_DOMAINS` in `Code.gs`).

It cannot catch a wrong address on an approved domain (e.g. `priya@gmail.com` instead of `priya.s@gmail.com`). For anything sensitive, always **Send test to me** first and avoid putting personal data in bulk emails.

## Limits

Apps Script enforces Gmail sending quotas per day (roughly **100 recipients** for personal Gmail accounts and **1,500** for Google Workspace accounts — see Google's [quota page](https://developers.google.com/apps-script/guides/services/quotas)). The app shows your remaining quota at the top and stops cleanly when it runs out; run it again the next day and it continues where it left off.

## Project structure

```
src/
  Code.gs           Server side: menu, reads the tab, sends mail, writes status
  Index.html        The UI (editor, preview, send), opened as a dialog
  appsscript.json   Manifest: minimal OAuth scopes (current spreadsheet only)
```

## License

[MIT](LICENSE)
