/**
 * =====================================================================
 *  EMAIL TRACKER FOR GMAIL
 *  Runs entirely inside your own Google account. No extensions, no
 *  outside services, and nobody else's server sees your data.
 * =====================================================================
 *
 *  HOW IT WORKS
 *  - While writing an email in Gmail, you click "Insert tracker". This
 *    adds an invisible 1x1 image whose address points to THIS script,
 *    deployed as a web app.
 *  - When the recipient opens the email, their mail app loads that image.
 *    That runs doGet() below, which logs the open in a Google Sheet.
 *  - Every 10 minutes the script looks in your Sent folder to fill in the
 *    To / Subject / Sent time for each tracked email.
 *  - The Gmail side panel lists your tracked emails and their opens, and
 *    you get an email the first time each one is opened.
 *
 *  SETUP (one time, about 5 minutes)
 *   1. Go to script.google.com > New project. Name it "Email Tracker".
 *      Click Project Settings (gear icon) and tick
 *      "Show 'appsscript.json' manifest file in editor".
 *   2. Back in Editor: replace appsscript.json with the provided file,
 *      and replace Code.gs with this file. Click Save.
 *   3. Pick "setup" in the function dropdown and click Run. Allow access.
 *      (Google says "Google hasn't verified this app" because it's your own
 *      private script: click Advanced > Go to Email Tracker > Allow.)
 *   4. Deploy > New deployment > gear icon > Web app.
 *      Execute as: Me. Who has access: Anyone. Click Deploy and copy the
 *      Web app URL (it ends in /exec).
 *   5. Paste that URL into WEB_APP_URL below, between the quotes. Save.
 *   6. Deploy > Test deployments > Install > Done. Reload Gmail.
 *
 *  CHANGING A SETTING LATER?
 *   Save, then Deploy > Manage deployments > pencil icon >
 *   Version: "New version" > Deploy. The web app URL stays the same.
 * =====================================================================
 */

// ----------------------------- SETTINGS ------------------------------

/** Your web app URL from setup step 4. It must end in /exec. */
const WEB_APP_URL = '';

/** Send yourself an email the first time each tracked email is opened. */
const NOTIFY_ON_FIRST_OPEN = true;

/**
 * Ignore opens that happen this many seconds after sending. When you
 * reply in a thread, Gmail shows your own message right away, and that
 * would otherwise count as an open.
 */
const GRACE_SECONDS = 60;

/** How many recent tracked emails the Gmail side panel shows. */
const SIDEBAR_ITEMS = 20;

/** Stop looking for a tracked draft in Sent after this many days. */
const GIVE_UP_AFTER_DAYS = 7;

// ----------------------------- INTERNALS -----------------------------

const SHEET_EMAILS = 'Tracked emails';
const SHEET_OPENS = 'Open log';
const PROP_SPREADSHEET_ID = 'TRACKER_SPREADSHEET_ID';
const STATUS = { PENDING: 'Not sent yet', SENT: 'Sent', NEVER: 'Never sent' };

// Columns in "Tracked emails" (1-based)
const COL = { TO: 1, SUBJECT: 2, STATUS: 3, SENT: 4, OPENS: 5, FIRST: 6, LAST: 7, ADDED: 8, ID: 9, NOTIFIED: 10 };
const NCOLS = 10;
const EMAIL_HEADERS = ['To', 'Subject', 'Status', 'Sent at', 'Opens', 'First opened', 'Last opened',
  'Tracker added', 'Tracking ID', 'Notified'];

// Columns in "Open log" (1-based)
const OCOL = { TIME: 1, SUBJECT: 2, COUNTED: 3, NOTE: 4, ID: 5 };
const ONCOLS = 5;
const OPEN_HEADERS = ['Time', 'Subject', 'Counted?', 'Note', 'Tracking ID'];

const ID_PATTERN = /^et[0-9a-f]{18}$/;
const DAY_MS = 24 * 60 * 60 * 1000;

// =====================================================================
//  1. ONE-TIME SETUP
// =====================================================================

/** Run this once from the editor. It creates the log sheet and the background check. */
function setup() {
  const ss = getSpreadsheet_(true);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkSentEmails') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkSentEmails').timeBased().everyMinutes(10).create();

  console.log('Setup complete. Your tracker log: ' + ss.getUrl());
  console.log(WEB_APP_URL
    ? 'Web app URL is set.'
    : 'Next: deploy the web app (step 4) and paste its URL into WEB_APP_URL.');
}

// =====================================================================
//  2. THE TRACKING PIXEL (web app)
// =====================================================================

/** Runs when a mail app loads the tracking image. */
function doGet(e) {
  const id = e && e.parameter && e.parameter.id;
  if (id && ID_PATTERN.test(id)) {
    try {
      recordOpen_(id, new Date());
    } catch (err) {
      console.error('Could not record open for ' + id + ': ' + err);
    }
  }
  // Apps Script can't serve a real image. A 1x1 image that fails to load
  // is still invisible, and the open has already been logged above.
  return ContentService.createTextOutput('');
}

function recordOpen_(id, when) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_(false);
    if (!ss) return;
    const emails = ss.getSheetByName(SHEET_EMAILS);
    const row = findRowById_(emails, id);
    if (!row) return; // Unknown or deleted tracker: ignore.

    const rec = readEmail_(emails, row);
    const verdict = judgeOpen_(rec, when);
    ss.getSheetByName(SHEET_OPENS).appendRow([when, rec.subject, verdict.counted, verdict.note, id]);

    if (verdict.counted === 'Yes') {
      const opens = (Number(rec.opens) || 0) + 1;
      const first = rec.firstOpen instanceof Date ? rec.firstOpen : when;
      emails.getRange(row, COL.OPENS, 1, 3).setValues([[opens, first, when]]);
      maybeNotify_(ss, emails, row, rec, when);
    }
  } finally {
    lock.releaseLock();
  }
}

/** Decides whether an open counts, given what we know about the email. */
function judgeOpen_(rec, when) {
  if (rec.status !== STATUS.SENT || !(rec.sentAt instanceof Date)) {
    return { counted: 'Pending', note: 'Not yet matched to a sent email' };
  }
  if (when < rec.sentAt) {
    return { counted: 'No', note: 'Before sending (you, while writing)' };
  }
  if (when - rec.sentAt < GRACE_SECONDS * 1000) {
    return { counted: 'No', note: 'Right after sending (usually you)' };
  }
  return { counted: 'Yes', note: '' };
}

function maybeNotify_(ss, emails, row, rec, when) {
  if (!NOTIFY_ON_FIRST_OPEN || rec.notified) return;
  const me = Session.getEffectiveUser().getEmail();
  if (!me) return;
  const subject = rec.subject || '(no subject)';
  const to = rec.to || 'your recipient';
  GmailApp.sendEmail(me, 'Opened: ' + subject,
    'Your email "' + subject + '" to ' + to + ' was opened on ' + formatDate_(when) + '.\n\n' +
    'All opens: ' + ss.getUrl(),
    { name: 'Email Tracker' });
  emails.getRange(row, COL.NOTIFIED).setValue(new Date());
}

// =====================================================================
//  3. GMAIL COMPOSE BUTTON ("Track this email")
// =====================================================================

/** Builds the small card shown when you click the tracker icon in a compose window. */
function onComposeTracker(e) {
  const url = String(WEB_APP_URL || '').trim();
  const section = CardService.newCardSection();

  if (!url) {
    section.addWidget(CardService.newTextParagraph().setText(
      '<b>Setup isn\'t finished.</b> Paste your web app URL into WEB_APP_URL at the top of ' +
      'Code.gs, then save.'));
  } else if (!/\/exec$/.test(url)) {
    section.addWidget(CardService.newTextParagraph().setText(
      '<b>Check WEB_APP_URL.</b> It should end in <b>/exec</b>. Copy it from ' +
      'Deploy > Manage deployments.'));
  } else {
    section.addWidget(CardService.newTextParagraph().setText(
      'Adds an invisible 1×1 image where your cursor is. When the recipient opens the email, ' +
      'the open shows up in the Email Tracker side panel.'));
    section.addWidget(CardService.newTextButton()
      .setText('Insert tracker')
      .setTextButtonStyle(CardService.TextButtonStyle.FILLED)
      .setOnClickAction(CardService.newAction().setFunctionName('insertTracker')));
    section.addWidget(CardService.newTextParagraph().setText(
      '<font color="#5f6368">Use it once per email, then send as usual.</font>'));
  }

  return [CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle('Email Tracker'))
    .addSection(section)
    .build()];
}

/** Inserts the tracking pixel into the draft and registers it in the sheet. */
function insertTracker(e) {
  const url = String(WEB_APP_URL || '').trim();
  const id = newId_();

  const ss = getSpreadsheet_(true);
  ss.getSheetByName(SHEET_EMAILS).appendRow(
    ['', '', STATUS.PENDING, '', 0, '', '', new Date(), id, '']);

  const src = url + (url.indexOf('?') === -1 ? '?' : '&') + 'id=' + id;
  const html = '<img src="' + src + '" width="1" height="1" alt="" ' +
    'style="width:1px;height:1px;border:0;">';

  return CardService.newUpdateDraftActionResponseBuilder()
    .setUpdateDraftBodyAction(CardService.newUpdateDraftBodyAction()
      .addUpdateContent(html, CardService.ContentType.MUTABLE_HTML)
      .setUpdateType(CardService.UpdateDraftBodyType.IN_PLACE_INSERT))
    .build();
}

// =====================================================================
//  4. MATCH TRACKERS TO SENT EMAILS (every 10 minutes + on panel open)
// =====================================================================

/** Time-driven trigger installed by setup(). */
function checkSentEmails() {
  matchSentEmails_(50);
}

function matchSentEmails_(maxThreads) {
  const ss = getSpreadsheet_(false);
  if (!ss) return 0;
  const emails = ss.getSheetByName(SHEET_EMAILS);
  const lastRow = emails.getLastRow();
  if (lastRow < 2) return 0;

  const now = new Date();
  const pending = {};
  let oldest = null;
  emails.getRange(2, 1, lastRow - 1, NCOLS).getValues().forEach(function (v) {
    const id = v[COL.ID - 1];
    if (v[COL.STATUS - 1] !== STATUS.PENDING || !id) return;
    const added = v[COL.ADDED - 1] instanceof Date ? v[COL.ADDED - 1] : now;
    pending[id] = added;
    if (!oldest || added < oldest) oldest = added;
  });
  const ids = Object.keys(pending);
  if (!ids.length) return 0;

  // Look through recent sent threads for messages that contain a pending tracker.
  const days = Math.min(GIVE_UP_AFTER_DAYS + 1, Math.ceil((now - oldest) / DAY_MS) + 1);
  const threads = GmailApp.search('in:sent newer_than:' + days + 'd', 0, maxThreads);
  const cutoff = new Date(oldest.getTime() - 60 * 1000);
  const found = {}; // id -> earliest message containing it (the one you sent)

  if (threads.length) {
    GmailApp.getMessagesForThreads(threads).forEach(function (messages) {
      messages.forEach(function (m) {
        if (m.isDraft()) return;            // unsent drafts also live in threads
        const date = m.getDate();
        if (date < cutoff) return;          // older than any pending tracker
        const body = m.getBody();
        ids.forEach(function (id) {
          if (body.indexOf(id) !== -1 && (!found[id] || date < found[id].getDate())) {
            found[id] = m;
          }
        });
      });
    });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    let matched = 0;
    ids.forEach(function (id) {
      const row = findRowById_(emails, id); // re-find in case rows were sorted
      if (!row) return;
      const m = found[id];
      if (m) {
        const to = [m.getTo(), m.getCc()].filter(function (s) { return s; }).join(', ');
        emails.getRange(row, COL.TO, 1, 4).setValues(
          [[to, m.getSubject() || '(no subject)', STATUS.SENT, m.getDate()]]);
        recount_(ss, id);
        matched++;
      } else if (now - pending[id] > GIVE_UP_AFTER_DAYS * DAY_MS) {
        emails.getRange(row, COL.STATUS).setValue(STATUS.NEVER);
      }
    });
    return matched;
  } finally {
    lock.releaseLock();
  }
}

/** Re-judges every logged open for one email (used once its sent time is known). */
function recount_(ss, id) {
  const emails = ss.getSheetByName(SHEET_EMAILS);
  const log = ss.getSheetByName(SHEET_OPENS);
  const row = findRowById_(emails, id);
  if (!row) return;
  const rec = readEmail_(emails, row);

  let count = 0;
  let first = '';
  let last = '';
  const lastLogRow = log.getLastRow();
  if (lastLogRow >= 2) {
    log.getRange(2, 1, lastLogRow - 1, ONCOLS).getValues().forEach(function (v, i) {
      if (v[OCOL.ID - 1] !== id) return;
      const when = v[OCOL.TIME - 1];
      if (!(when instanceof Date)) return;
      const verdict = judgeOpen_(rec, when);
      log.getRange(i + 2, OCOL.SUBJECT, 1, 3).setValues([[rec.subject, verdict.counted, verdict.note]]);
      if (verdict.counted === 'Yes') {
        count++;
        if (!first || when < first) first = when;
        if (!last || when > last) last = when;
      }
    });
  }

  emails.getRange(row, COL.OPENS, 1, 3).setValues([[count, first, last]]);
  if (count > 0) maybeNotify_(ss, emails, row, rec, first);
}

// =====================================================================
//  5. GMAIL SIDE PANEL
// =====================================================================

function onHomepage(e) {
  try { matchSentEmails_(20); } catch (err) { console.warn('Match on open failed: ' + err); }
  return buildHomeCard_();
}

function refreshHome(e) {
  try { matchSentEmails_(20); } catch (err) { console.warn('Match on refresh failed: ' + err); }
  return CardService.newActionResponseBuilder()
    .setNavigation(CardService.newNavigation().updateCard(buildHomeCard_()))
    .build();
}

function buildHomeCard_() {
  const card = CardService.newCardBuilder();
  const section = CardService.newCardSection();
  let ss = null;
  try { ss = getSpreadsheet_(false); } catch (err) { ss = null; }

  if (!ss) {
    card.setHeader(CardService.newCardHeader().setTitle('Email Tracker'));
    section.addWidget(CardService.newTextParagraph().setText(
      'Not set up yet. In the Apps Script editor, run <b>setup</b> once.'));
    return card.addSection(section).build();
  }

  const emails = ss.getSheetByName(SHEET_EMAILS);
  const lastRow = emails.getLastRow();
  const rows = lastRow < 2 ? [] : emails.getRange(2, 1, lastRow - 1, NCOLS).getValues();
  const sent = rows.filter(function (v) { return v[COL.STATUS - 1] === STATUS.SENT; });
  const opened = sent.filter(function (v) { return Number(v[COL.OPENS - 1]) > 0; });

  card.setHeader(CardService.newCardHeader()
    .setTitle('Email Tracker')
    .setSubtitle(sent.length + ' sent · ' + opened.length + ' opened'));

  const recent = rows
    .filter(function (v) { return v[COL.STATUS - 1] !== STATUS.NEVER; })
    .sort(function (a, b) { return timeOf_(b[COL.ADDED - 1]) - timeOf_(a[COL.ADDED - 1]); })
    .slice(0, SIDEBAR_ITEMS);

  if (!recent.length) {
    section.addWidget(CardService.newTextParagraph().setText(
      'No tracked emails yet.<br><br>When writing an email, click the <b>Email Tracker</b> icon ' +
      'at the bottom of the compose window, then <b>Insert tracker</b>.'));
  }

  recent.forEach(function (v) {
    const status = v[COL.STATUS - 1];
    const opens = Number(v[COL.OPENS - 1]) || 0;
    let line;
    if (status === STATUS.PENDING) {
      line = 'Waiting to be sent';
    } else if (opens > 0) {
      line = 'Opened ' + opens + (opens === 1 ? ' time' : ' times') + ' · last ' + formatDate_(v[COL.LAST - 1]);
    } else {
      line = 'Not opened yet · sent ' + formatDate_(v[COL.SENT - 1]);
    }
    const subject = status === STATUS.PENDING ? '(draft)' : (v[COL.SUBJECT - 1] || '(no subject)');
    const prefix = opens > 0 ? '<font color="#188038">●</font> ' : '<font color="#9aa0a6">○</font> ';
    section.addWidget(CardService.newDecoratedText()
      .setTopLabel(String(v[COL.TO - 1] || ' '))
      .setText(prefix + escapeHtml_(subject))
      .setBottomLabel(line)
      .setWrapText(true));
  });

  const buttons = CardService.newButtonSet()
    .addButton(CardService.newTextButton()
      .setText('Refresh')
      .setOnClickAction(CardService.newAction().setFunctionName('refreshHome')))
    .addButton(CardService.newTextButton()
      .setText('Open full log')
      .setOpenLink(CardService.newOpenLink().setUrl(ss.getUrl())));

  const footer = CardService.newCardSection()
    .addWidget(buttons)
    .addWidget(CardService.newTextParagraph().setText(
      '<font color="#5f6368">Tip: opening your own sent email counts as an open. ' +
      'Check here instead.</font>'));

  return card.addSection(section).addSection(footer).build();
}

// =====================================================================
//  6. HELPERS
// =====================================================================

function getSpreadsheet_(createIfMissing) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PROP_SPREADSHEET_ID);
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (err) {
      if (!createIfMissing) throw err; // sheet was deleted; setup() will make a new one
    }
  }
  if (!createIfMissing) return null;

  const ss = SpreadsheetApp.create('Email Tracker log');
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());

  const emails = ss.getSheets()[0].setName(SHEET_EMAILS);
  emails.getRange(1, 1, 1, NCOLS).setValues([EMAIL_HEADERS]).setFontWeight('bold');
  emails.setFrozenRows(1);
  [COL.SENT, COL.FIRST, COL.LAST, COL.ADDED, COL.NOTIFIED].forEach(function (c) {
    emails.getRange(2, c, emails.getMaxRows() - 1, 1).setNumberFormat('d mmm yyyy, h:mm AM/PM');
  });

  const log = ss.insertSheet(SHEET_OPENS);
  log.getRange(1, 1, 1, ONCOLS).setValues([OPEN_HEADERS]).setFontWeight('bold');
  log.setFrozenRows(1);
  log.getRange(2, OCOL.TIME, log.getMaxRows() - 1, 1).setNumberFormat('d mmm yyyy, h:mm:ss AM/PM');

  props.setProperty(PROP_SPREADSHEET_ID, ss.getId());
  return ss;
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const cell = sheet.getRange(2, COL.ID, lastRow - 1, 1)
    .createTextFinder(id).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

function readEmail_(sheet, row) {
  const v = sheet.getRange(row, 1, 1, NCOLS).getValues()[0];
  return {
    to: v[COL.TO - 1],
    subject: v[COL.SUBJECT - 1],
    status: v[COL.STATUS - 1],
    sentAt: v[COL.SENT - 1],
    opens: v[COL.OPENS - 1],
    firstOpen: v[COL.FIRST - 1],
    notified: v[COL.NOTIFIED - 1]
  };
}

function newId_() {
  return 'et' + Utilities.getUuid().replace(/-/g, '').toLowerCase().slice(0, 18);
}

function formatDate_(d) {
  if (!(d instanceof Date)) return '—';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'd MMM, h:mm a');
}

function timeOf_(d) {
  return d instanceof Date ? d.getTime() : 0;
}

function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
