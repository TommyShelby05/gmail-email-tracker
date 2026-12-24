const assert = require('assert');
const { makeEnv, load, msg } = require('./harness');

const URL = 'https://script.google.com/macros/s/ABC123/exec';
let passed = 0;
function test(name, fn) { fn(); passed++; console.log('ok -', name); }

// ---------- Scenario 1: full happy path ----------
{
  const env = makeEnv();
  const run = load(env, URL);
  env.ctx.__now = Date.now();

  test('compose card before setup shows insert button', () => {
    const cards = run('onComposeTracker({})');
    const json = JSON.stringify(cards[0].calls);
    assert(json.includes('addSection'));
  });

  test('sidebar before setup shows setup hint', () => {
    const card = run('onHomepage({})');
    const sec = card.calls.find(c => c[0] === 'addSection')[1][0];
    assert(JSON.stringify(sec.calls[0]).includes('Not set up yet') ||
      JSON.stringify(sec.calls).includes('Not set up yet'));
  });

  test('setup creates sheet + one trigger, idempotent', () => {
    run('setup()');
    run('setup()');
    assert.strictEqual(env.triggers.length, 1);
    assert.strictEqual(env.triggers[0].getHandlerFunction(), 'checkSentEmails');
    const ss = Object.values(env.spreadsheets)[0];
    assert(ss.getSheetByName('Tracked emails'));
    assert(ss.getSheetByName('Open log'));
    assert.strictEqual(Object.keys(env.spreadsheets).length, 1);
  });

  const ss = Object.values(env.spreadsheets)[0];
  const emails = ss.getSheetByName('Tracked emails');
  const log = ss.getSheetByName('Open log');

  let id, html;
  test('insertTracker registers pending row and returns pixel html', () => {
    const resp = run('insertTracker({})');
    const bodyAction = resp.calls.find(c => c[0] === 'setUpdateDraftBodyAction')[1][0];
    const add = bodyAction.calls.find(c => c[0] === 'addUpdateContent');
    html = add[1][0];
    assert.strictEqual(add[1][1], 'ContentType.MUTABLE_HTML');
    const m = html.match(/id=(et[0-9a-f]{18})"/);
    assert(m, 'pixel id in html: ' + html);
    id = m[1];
    assert(html.startsWith('<img src="' + URL + '?id='));
    assert.strictEqual(emails.getLastRow(), 2);
    assert.strictEqual(emails._data[1][2], 'Not sent yet');
    assert.strictEqual(emails._data[1][8], id);
  });

  const added = emails._data[1][7];
  const sentAt = new Date(added.getTime() + 30 * 1000);

  test('doGet ignores junk ids and returns text output', () => {
    const out = run('doGet({parameter:{id:"nope"}})');
    assert.strictEqual(out.text, '');
    assert.strictEqual(log.getLastRow(), 0 + 1); // only header
  });

  test('open while composing is logged as Pending', () => {
    env.ctx.__t = new Date(added.getTime() + 5000);
    run(`recordOpen_("${id}", __t)`);
    assert.strictEqual(log.getLastRow(), 2);
    assert.strictEqual(log._data[1][2], 'Pending');
    assert.strictEqual(emails._data[1][4], 0);
  });

  test('recipient open before the matcher runs is Pending too', () => {
    env.ctx.__t = new Date(sentAt.getTime() + 3 * 60 * 1000);
    run(`recordOpen_("${id}", __t)`);
    assert.strictEqual(log._data[2][2], 'Pending');
  });

  test('matcher skips drafts and matches the earliest sent message', () => {
    env.setThreads([
      { messages: [msg({ date: new Date(added.getTime() + 1000), body: 'x ' + html, draft: true })] },
      { messages: [
        msg({ date: sentAt, body: '<p>Hi</p>' + html, to: 'hr@acme.com', cc: 'boss@acme.com', subject: 'Application – Me' }),
        msg({ date: new Date(sentAt.getTime() + 3600e3), body: 'reply quoting ' + html, to: 'me@example.com', subject: 'Re: Application – Me' })
      ] },
      { messages: [msg({ date: new Date(added.getTime() - 86400e3), body: 'old unrelated' })] }
    ]);
    const n = run('matchSentEmails_(50)');
    assert.strictEqual(n, 1);
    const row = emails._data[1];
    assert.strictEqual(row[0], 'hr@acme.com, boss@acme.com');
    assert.strictEqual(row[1], 'Application – Me');
    assert.strictEqual(row[2], 'Sent');
    assert.strictEqual(row[3].getTime(), sentAt.getTime());
    assert(/newer_than:\dd/.test(env.lastQuery), env.lastQuery);
  });

  test('recount: compose open = No, recipient open = Yes, notification sent once', () => {
    assert.strictEqual(log._data[1][2], 'No');
    assert.match(log._data[1][3], /Before sending/);
    assert.strictEqual(log._data[2][2], 'Yes');
    assert.strictEqual(log._data[2][1], 'Application – Me');
    assert.strictEqual(emails._data[1][4], 1);
    assert.strictEqual(env.sentMail.length, 1);
    assert.strictEqual(env.sentMail[0].to, 'me@example.com');
    assert.strictEqual(env.sentMail[0].subject, 'Opened: Application – Me');
    assert(emails._data[1][9] instanceof Date);
  });

  test('open within grace window after sending is not counted', () => {
    env.ctx.__t = new Date(sentAt.getTime() + 20 * 1000);
    run(`recordOpen_("${id}", __t)`);
    assert.strictEqual(log._data[3][2], 'No');
    assert.match(log._data[3][3], /Right after sending/);
    assert.strictEqual(emails._data[1][4], 1);
  });

  test('later open counts, updates last-opened, no second notification', () => {
    const t = new Date(sentAt.getTime() + 2 * 3600e3);
    env.ctx.__t = t;
    run(`recordOpen_("${id}", __t)`);
    assert.strictEqual(emails._data[1][4], 2);
    assert.strictEqual(emails._data[1][6].getTime(), t.getTime());
    assert.strictEqual(emails._data[1][5].getTime(), sentAt.getTime() + 3 * 60 * 1000);
    assert.strictEqual(env.sentMail.length, 1);
  });

  test('doGet with real id logs an open (real clock is before simulated send → not counted)', () => {
    const before = log.getLastRow();
    run(`doGet({parameter:{id:"${id}"}})`);
    assert.strictEqual(log.getLastRow(), before + 1);
    assert.strictEqual(log._data[before][2], 'No');
    assert.strictEqual(log._data[before][4], id);
    assert.strictEqual(emails._data[1][4], 2);
  });

  test('matcher with nothing pending does no Gmail search', () => {
    env.lastQuery = null;
    assert.strictEqual(run('matchSentEmails_(50)'), 0);
    assert.strictEqual(env.lastQuery, null);
  });

  test('sidebar lists the email with open count', () => {
    run('insertTracker({})'); // a second, still-pending one
    const card = run('onHomepage({})');
    const header = card.calls.find(c => c[0] === 'setHeader')[1][0];
    assert(JSON.stringify(header.calls).includes('1 sent · 1 opened'));
    const listSection = card.calls.filter(c => c[0] === 'addSection')[0][1][0];
    const items = listSection.calls.filter(c => c[0] === 'addWidget').map(c => c[1][0]);
    assert.strictEqual(items.length, 2);
    const first = JSON.stringify(items[0].calls);
    const second = JSON.stringify(items[1].calls);
    assert(first.includes('Waiting to be sent'), first);  // newest first
    assert(second.includes('Opened 2 times'), second);
    assert(second.includes('Application – Me'));
  });

  test('refreshHome returns a navigation update', () => {
    const r = run('refreshHome({})');
    assert(r.calls.some(c => c[0] === 'setNavigation'));
  });

  test('HTML in subjects is escaped in the sidebar', () => {
    assert.strictEqual(run('escapeHtml_("<b>A & B</b>")'), '&lt;b&gt;A &amp; B&lt;/b&gt;');
  });
}

// ---------- Scenario 2: stale pending tracker gives up ----------
{
  const env = makeEnv();
  const run = load(env, URL);
  run('setup()');
  run('insertTracker({})');
  const ss = Object.values(env.spreadsheets)[0];
  const emails = ss.getSheetByName('Tracked emails');
  emails._data[1][7] = new Date(Date.now() - 8 * 86400e3);
  env.setThreads([]);
  test('pending tracker older than GIVE_UP_AFTER_DAYS becomes Never sent', () => {
    run('matchSentEmails_(50)');
    assert.strictEqual(emails._data[1][2], 'Never sent');
    assert(/newer_than:8d/.test(env.lastQuery), env.lastQuery);
  });
  test('sidebar hides never-sent rows and shows empty-state hint', () => {
    const card = run('buildHomeCard_()');
    const listSection = card.calls.filter(c => c[0] === 'addSection')[0][1][0];
    assert(JSON.stringify(listSection.calls).includes('No tracked emails yet'));
  });
}

// ---------- Scenario 3: compose card guards ----------
{
  test('compose card warns when URL is empty', () => {
    const env = makeEnv();
    const run = load(env, '');
    const cards = run('onComposeTracker({})');
    const sec = cards[0].calls.find(c => c[0] === 'addSection')[1][0];
    assert(JSON.stringify(sec.calls).includes("Setup isn"));
  });
  test('compose card warns when URL is a /dev URL', () => {
    const env = makeEnv();
    const run = load(env, 'https://script.google.com/macros/s/ABC/dev');
    const cards = run('onComposeTracker({})');
    const sec = cards[0].calls.find(c => c[0] === 'addSection')[1][0];
    assert(JSON.stringify(sec.calls).includes('/exec'));
  });
}

// ---------- Scenario 4: user sorted the sheet between insert and match ----------
{
  const env = makeEnv();
  const run = load(env, URL);
  run('setup()');
  const r1 = run('insertTracker({})');
  const r2 = run('insertTracker({})');
  const getHtml = r => r.calls.find(c => c[0] === 'setUpdateDraftBodyAction')[1][0].calls.find(c => c[0] === 'addUpdateContent')[1][0];
  const h1 = getHtml(r1), h2 = getHtml(r2);
  const ss = Object.values(env.spreadsheets)[0];
  const emails = ss.getSheetByName('Tracked emails');
  // swap rows to simulate a sort
  [emails._data[1], emails._data[2]] = [emails._data[2], emails._data[1]];
  const t = new Date(Date.now() + 60e3);
  env.setThreads([{ messages: [msg({ date: t, body: h2, subject: 'Second' })] }]);
  test('matcher writes to the right row after a sort', () => {
    run('matchSentEmails_(50)');
    const id2 = h2.match(/id=(et[0-9a-f]{18})/)[1];
    const row = emails._data.find(r => r[8] === id2);
    assert.strictEqual(row[1], 'Second');
    assert.strictEqual(row[2], 'Sent');
    const id1 = h1.match(/id=(et[0-9a-f]{18})/)[1];
    assert.strictEqual(emails._data.find(r => r[8] === id1)[2], 'Not sent yet');
  });
}

console.log(`\n${passed} tests passed`);
