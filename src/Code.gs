/**
 * @OnlyCurrentDoc
 *
 * MAIL MERGE — bound to ONE Google Sheet (Google Apps Script)
 * Files: Code.gs + Index.html (HTML file named exactly "Index") + appsscript.json
 *
 * Security: uses the "spreadsheets.currentonly" scope. Google only lets this
 * script open the spreadsheet it is attached to — no other file in the account.
 * Open it from the sheet: Mail Merge menu → Open Mail Merge.
 */

const STATUS_HEADER = 'Mail Status';
const SENT_AT_HEADER = 'Mail Sent At';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Mail Merge')
    .addItem('Open Mail Merge', 'openMailMerge')
    .addToUi();
}

function openMailMerge() {
  const html = HtmlService.createHtmlOutputFromFile('Index').setWidth(1200).setHeight(760);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Mail Merge');
}

/* ---------- account / drafts ---------- */

function getInit() {
  const p = PropertiesService.getUserProperties();
  return {
    me: Session.getActiveUser().getEmail(),
    quota: MailApp.getRemainingDailyQuota(),
    draft: JSON.parse(p.getProperty('draft') || 'null')
  };
}

function saveDraft(draft) {
  PropertiesService.getUserProperties().setProperty('draft', JSON.stringify(draft));
  return true;
}

/* ---------- sheet loading ---------- */

function listTabs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return { title: ss.getName(), tabs: ss.getSheets().map(s => s.getName()) };
}

function loadRecipients(url, tab) {
  const sh = getTab_(url, tab);
  const values = sh.getDataRange().getDisplayValues();
  if (values.length < 1) throw new Error('This tab is empty.');
  const headers = values[0].map(h => String(h).trim());
  const rows = values.slice(1);

  const emailCol = findCol_(headers, ['email', 'e-mail', 'email id', 'mail', 'email address']);
  if (emailCol < 0) throw new Error('No email column found. Name a column header "Email".');
  const statusCol = headers.indexOf(STATUS_HEADER);

  let valid = 0, invalid = 0, alreadySent = 0;
  rows.forEach(r => {
    const e = String(r[emailCol] || '').trim();
    if (!e) return;
    if (isValidEmail_(e)) valid++; else invalid++;
    if (statusCol >= 0 && String(r[statusCol]).startsWith('SENT')) alreadySent++;
  });

  return {
    headers: headers.filter(h => h && h !== STATUS_HEADER && h !== SENT_AT_HEADER),
    emailHeader: headers[emailCol],
    // rows as objects for live preview (first 500 is plenty)
    sample: rows.slice(0, 500).filter(r => String(r[emailCol]).trim()).map(r => toObj_(headers, r)),
    totalRows: rows.length, valid, invalid, alreadySent
  };
}

function clearStatus(url, tab) {
  const sh = getTab_(url, tab);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  [STATUS_HEADER, SENT_AT_HEADER].forEach(h => {
    const c = headers.indexOf(h);
    if (c >= 0 && sh.getLastRow() > 1) sh.getRange(2, c + 1, sh.getLastRow() - 1, 1).clearContent();
  });
  return true;
}

/* ---------- sending ---------- */

function sendTest(job) {
  const me = Session.getActiveUser().getEmail();
  const data = loadRecipients(job.url, job.tab).sample[0] || {};
  const msg = build_(job, data);
  MailApp.sendEmail(me, '[TEST] ' + msg.subject, msg.text, mailOpts_(job, msg, true));
  return me;
}

/**
 * Sends one batch starting at data row index `job.start` (0-based, excludes header).
 * The browser calls this repeatedly, so no 6-minute timeout issues.
 */
function sendBatch(job) {
  const sh = getTab_(job.url, job.tab);
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const { statusCol, sentAtCol } = ensureStatusCols_(sh);
    const values = sh.getDataRange().getDisplayValues();
    const headers = values[0].map(h => String(h).trim());
    const rows = values.slice(1);
    const emailCol = findCol_(headers, ['email', 'e-mail', 'email id', 'mail', 'email address']);

    let quota = MailApp.getRemainingDailyQuota();
    const res = { sent: 0, failed: 0, skipped: 0, errors: [] };
    let i = job.start;
    const end = Math.min(rows.length, job.start + (job.batchSize || 15));

    for (; i < end; i++) {
      const r = rows[i];
      const email = String(r[emailCol] || '').trim();
      if (!email) { res.skipped++; continue; }
      if (job.skipSent && String(r[statusCol]).startsWith('SENT')) { res.skipped++; continue; }
      if (quota <= 0) { res.quotaHit = true; break; }

      let status;
      if (!isValidEmail_(email)) {
        status = 'ERROR: invalid email'; res.failed++;
      } else {
        try {
          const msg = build_(job, toObj_(headers, r));
          MailApp.sendEmail(email, msg.subject, msg.text, mailOpts_(job, msg, false));
          status = 'SENT'; res.sent++; quota--;
        } catch (e) {
          status = 'ERROR: ' + e.message; res.failed++;
          res.errors.push(email + ' — ' + e.message);
        }
      }
      sh.getRange(i + 2, statusCol + 1).setValue(status);
      sh.getRange(i + 2, sentAtCol + 1).setValue(new Date());
      SpreadsheetApp.flush();
    }
    res.next = i;
    res.total = rows.length;
    res.done = i >= rows.length || !!res.quotaHit;
    return res;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- helpers ---------- */

// `url` is ignored: this script can only ever access the sheet it is bound to.
function getTab_(url, tab) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tab);
  if (!sh) throw new Error('Tab "' + tab + '" not found.');
  return sh;
}

function findCol_(headers, names) {
  const low = headers.map(h => h.toLowerCase());
  for (const n of names) { const i = low.indexOf(n); if (i >= 0) return i; }
  return low.findIndex(h => h.includes('mail'));
}

function ensureStatusCols_(sh) {
  let headers = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  [STATUS_HEADER, SENT_AT_HEADER].forEach(h => {
    if (headers.indexOf(h) < 0) {
      sh.getRange(1, headers.length + 1).setValue(h).setFontWeight('bold');
      headers.push(h);
    }
  });
  return { statusCol: headers.indexOf(STATUS_HEADER), sentAtCol: headers.indexOf(SENT_AT_HEADER) };
}

function toObj_(headers, row) {
  const o = {};
  headers.forEach((h, i) => { if (h) o[h] = row[i]; });
  return o;
}

function isValidEmail_(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e); }

function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function fill_(text, data, escape) {
  const low = {};
  Object.keys(data).forEach(k => low[k.toLowerCase()] = data[k]);
  return text.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_, k) => {
    const v = low[k.toLowerCase()];
    const s = v == null ? '' : String(v);
    return escape ? escapeHtml_(s) : s;
  });
}

function htmlToText_(html) {
  return html
    .replace(/<a [^>]*href="([^"]+)"[^>]*>(.*?)<\/a>/gi, '$2 ($1)')
    .replace(/<li[^>]*>/gi, '\n- ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|ul|ol|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
    .replace(/\n{3,}/g, '\n\n').trim();
}

function build_(job, data) {
  const bodyHtml = fill_(job.html, data, true);
  return {
    subject: fill_(job.subject, data, false),
    html: '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5;color:#202124">' + bodyHtml + '</div>',
    text: htmlToText_(bodyHtml)
  };
}

function mailOpts_(job, msg, isTest) {
  const o = { htmlBody: msg.html };
  if (job.senderName) o.name = job.senderName;
  if (job.replyTo) o.replyTo = job.replyTo;
  if (!isTest && job.cc) o.cc = job.cc;
  if (!isTest && job.bcc) o.bcc = job.bcc;
  return o;
}
