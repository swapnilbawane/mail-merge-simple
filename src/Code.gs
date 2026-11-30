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

  const approved = new Set(getApproved_());
  let valid = 0, invalid = 0, alreadySent = 0, notApproved = 0;
  const flagged = [];
  rows.forEach(r => {
    const e = String(r[emailCol] || '').trim();
    if (!e) return;
    const st = statusCol >= 0 ? String(r[statusCol]) : '';
    if (isValidEmail_(e)) {
      valid++;
      if (!approved.has(domainOf_(e))) notApproved++;
      if (!st.startsWith('SENT') && st !== 'APPROVED' && !approved.has(domainOf_(e))) {
        const t = checkTypo_(e);
        if (t) flagged.push({ email: e, suggestion: t.suggestion });
      }
    } else invalid++;
    if (st.startsWith('SENT')) alreadySent++;
  });

  return {
    headers: headers.filter(h => h && h !== STATUS_HEADER && h !== SENT_AT_HEADER),
    emailHeader: headers[emailCol],
    // rows as objects for live preview (first 500 is plenty)
    sample: rows.slice(0, 500).filter(r => String(r[emailCol]).trim()).map(r => toObj_(headers, r)),
    totalRows: rows.length, valid, invalid, alreadySent, flagged: flagged.slice(0, 100), flaggedCount: flagged.length,
    approvedDomains: Array.from(approved), notApproved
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

/* ---------- domain approval ---------- */

const DOMAINS_TAB = 'Domain Check';
const APPROVED_TAB = 'Approved Domains';

function domainOf_(email) { return String(email).trim().toLowerCase().split('@')[1] || ''; }

/** Domains listed in column A of the "Approved Domains" tab (header in row 1). */
function getApproved_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(APPROVED_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues()
    .map(r => String(r[0]).trim().toLowerCase().replace(/^@/, ''))
    .filter(Boolean);
}

/** Step 1: writes every domain in the mailing list, with counts, to the "Domain Check" tab. */
function analyzeDomains(url, tab) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const values = getTab_(url, tab).getDataRange().getDisplayValues();
  const headers = values[0].map(h => String(h).trim());
  const emailCol = findCol_(headers, ['email', 'e-mail', 'email id', 'mail', 'email address']);
  if (emailCol < 0) throw new Error('No email column found.');

  const approved = new Set(getApproved_());
  const map = {};
  values.slice(1).forEach((r, i) => {
    const e = String(r[emailCol] || '').trim();
    if (!e || !isValidEmail_(e)) return;
    const d = domainOf_(e);
    if (!map[d]) map[d] = { count: 0, emails: [], rows: [] };
    map[d].count++;
    map[d].emails.push(e);
    map[d].rows.push(i + 2); // sheet row number (row 1 is the header)
  });
  const list = (arr, max, sep) => arr.slice(0, max).join(sep) + (arr.length > max ? ' … +' + (arr.length - max) + ' more' : '');

  const rows = Object.keys(map).map(d => {
    const typo = approved.has(d) ? null : typoDomain_(d);
    return { d, count: map[d].count, rows: list(map[d].rows, 30, ', '), emails: list(map[d].emails, 5, ', '),
             rank: approved.has(d) ? 2 : (typo ? 0 : 1),
             status: approved.has(d) ? 'Approved ✓' : (typo ? '⚠ looks like ' + typo : 'NEW — review') };
  }).sort((a, b) => a.rank - b.rank || b.count - a.count || a.d.localeCompare(b.d));

  let out = ss.getSheetByName(DOMAINS_TAB) || ss.insertSheet(DOMAINS_TAB);
  out.clear();
  const data = [['Domain', 'Emails', 'Status', 'Sheet rows', 'Addresses (first 5)']].concat(rows.map(r => [r.d, r.count, r.status, r.rows, r.emails]));
  out.getRange(1, 1, data.length, 5).setValues(data);
  out.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#e8eaed');
  out.setFrozenRows(1);

  if (!ss.getSheetByName(APPROVED_TAB)) {
    const ap = ss.insertSheet(APPROVED_TAB);
    ap.getRange(1, 1).setValue('Domain').setFontWeight('bold').setBackground('#e8eaed');
    ap.getRange(1, 3).setValue('Copy the domains you trust from the "Domain Check" tab into column A (one per row, e.g. gmail.com).');
  }
  ss.setActiveSheet(out);

  return {
    domains: rows.length,
    flagged: rows.filter(r => r.rank === 0).length,
    fresh: rows.filter(r => r.rank === 1).length,
    approved: rows.filter(r => r.rank === 2).length,
    emails: rows.reduce((s, r) => s + r.count, 0)
  };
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
  const approvedSet = job.onlyApproved ? new Set(getApproved_()) : null;
  if (approvedSet && approvedSet.size === 0) {
    throw new Error('The "' + APPROVED_TAB + '" tab is empty. Click "Analyze domains", then copy the domains you trust into it.');
  }
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const { statusCol, sentAtCol } = ensureStatusCols_(sh);
    const values = sh.getDataRange().getDisplayValues();
    const headers = values[0].map(h => String(h).trim());
    const rows = values.slice(1);
    const emailCol = findCol_(headers, ['email', 'e-mail', 'email id', 'mail', 'email address']);

    let quota = MailApp.getRemainingDailyQuota();
    const res = { sent: 0, failed: 0, skipped: 0, flagged: 0, held: 0, errors: [] };
    let i = job.start;
    const end = Math.min(rows.length, job.start + (job.batchSize || 15));

    for (; i < end; i++) {
      const r = rows[i];
      const email = String(r[emailCol] || '').trim();
      if (!email) { res.skipped++; continue; }
      if (job.skipSent && String(r[statusCol]).startsWith('SENT')) { res.skipped++; continue; }
      if (quota <= 0) { res.quotaHit = true; break; }

      let status;
      const override = String(r[statusCol]) === 'APPROVED';
      const typo = isValidEmail_(email) && !override && !approvedSet ? checkTypo_(email) : null;
      if (!isValidEmail_(email)) {
        status = 'ERROR: invalid email'; res.failed++;
      } else if (approvedSet && !override && !approvedSet.has(domainOf_(email))) {
        status = 'HOLD: domain "' + domainOf_(email) + '" is not in ' + APPROVED_TAB;
        res.held++;
      } else if (typo) {
        status = 'CHECK: did you mean ' + typo.suggestion + '? Fix the email, or type APPROVED here to send anyway';
        res.flagged++;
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
      sh.getRange(i + 2, sentAtCol + 1).setValue(status === 'SENT' ? new Date() : '');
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

/* ---------- typo protection ---------- */
// Domains we consider correct. An address whose domain is NOT in this list but is
// 1-2 typed characters away from one of them (gmai.com, gmial.com, gmail.co ...) is
// held back for review instead of being sent. Add your own organisation's domains here.
// To send to a flagged row anyway, type APPROVED in its Mail Status cell.
const KNOWN_DOMAINS = [
  'gmail.com','googlemail.com','yahoo.com','yahoo.in','yahoo.co.in','yahoo.co.uk','ymail.com',
  'outlook.com','outlook.in','hotmail.com','hotmail.co.uk','hotmail.in','live.com','live.in','msn.com',
  'rediffmail.com','icloud.com','me.com','protonmail.com','proton.me','aol.com','zoho.com','gmx.com'
  // , 'yourorganisation.org'   <- add your own organisation's domain(s) here
];

function lev_(a, b) {
  const m = a.length, n = b.length, d = [];
  for (let i = 0; i <= m; i++) { d[i] = [i]; }
  for (let j = 1; j <= n; j++) d[0][j] = j;
  for (let i = 1; i <= m; i++)
    for (let j = 1; j <= n; j++)
      d[i][j] = Math.min(d[i-1][j] + 1, d[i][j-1] + 1, d[i-1][j-1] + (a[i-1] === b[j-1] ? 0 : 1));
  return d[m][n];
}

/** Returns the known domain this one looks like a misspelling of, else null. */
function typoDomain_(domain) {
  if (!domain || KNOWN_DOMAINS.indexOf(domain) >= 0) return null;
  let best = null, bestDist = 3;
  KNOWN_DOMAINS.forEach(k => { const dist = lev_(domain, k); if (dist < bestDist) { bestDist = dist; best = k; } });
  return best;
}

/** Returns { suggestion } if the address looks like a misspelled common domain, else null. */
function checkTypo_(email) {
  const parts = email.toLowerCase().split('@');
  const best = typoDomain_(parts[1]);
  return best ? { suggestion: parts[0] + '@' + best } : null;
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
