// Mock Apps Script environment to exercise Code.gs logic in Node.
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const assert = require('assert');

function makeEnv() {
  const props = {};
  const spreadsheets = {};
  const sentMail = [];
  const triggers = [];
  let threads = [];

  function makeSheet(name, ss) {
    const data = []; // array of row arrays, row 1 = data[0]
    const sheet = {
      _data: data,
      _name: name,
      setName(n) { sheet._name = n; return sheet; },
      getName() { return sheet._name; },
      getParent() { return ss; },
      getMaxRows() { return 1000; },
      setFrozenRows() { return sheet; },
      getLastRow() {
        for (let i = data.length - 1; i >= 0; i--) {
          if (data[i] && data[i].some(v => v !== '' && v !== undefined && v !== null)) return i + 1;
        }
        return 0;
      },
      appendRow(row) { data[sheet.getLastRow()] = row.slice(); return sheet; },
      getRange(r, c, nr = 1, nc = 1) {
        if (r < 1 || c < 1 || nr < 1 || nc < 1) throw new Error(`Bad range ${r},${c},${nr},${nc}`);
        const range = {
          getValues() {
            const out = [];
            for (let i = 0; i < nr; i++) {
              const row = data[r - 1 + i] || [];
              const o = [];
              for (let j = 0; j < nc; j++) {
                const v = row[c - 1 + j];
                o.push(v === undefined || v === null ? '' : v);
              }
              out.push(o);
            }
            return out;
          },
          setValues(vals) {
            assert.strictEqual(vals.length, nr, 'setValues row count mismatch');
            vals.forEach((rowVals, i) => {
              assert.strictEqual(rowVals.length, nc, 'setValues col count mismatch');
              const idx = r - 1 + i;
              data[idx] = data[idx] || [];
              rowVals.forEach((v, j) => { data[idx][c - 1 + j] = v; });
            });
            return range;
          },
          setValue(v) {
            assert.strictEqual(nr * nc, 1, 'setValue on multi-cell range');
            data[r - 1] = data[r - 1] || [];
            data[r - 1][c - 1] = v;
            return range;
          },
          setFontWeight() { return range; },
          setNumberFormat() { return range; },
          createTextFinder(text) {
            let entire = false;
            const tf = {
              matchEntireCell(b) { entire = b; return tf; },
              findNext() {
                for (let i = 0; i < nr; i++) {
                  const row = data[r - 1 + i] || [];
                  for (let j = 0; j < nc; j++) {
                    const v = String(row[c - 1 + j] ?? '');
                    if (entire ? v === text : v.includes(text)) {
                      return { getRow: () => r + i, getColumn: () => c + j };
                    }
                  }
                }
                return null;
              }
            };
            return tf;
          }
        };
        return range;
      }
    };
    return sheet;
  }

  function makeSpreadsheet(name) {
    const id = 'ss_' + Object.keys(spreadsheets).length;
    const ss = { _sheets: [] };
    Object.assign(ss, {
      getId: () => id,
      getUrl: () => 'https://docs.google.com/spreadsheets/d/' + id,
      setSpreadsheetTimeZone() {},
      getSheets: () => ss._sheets,
      insertSheet(n) { const s = makeSheet(n, ss); ss._sheets.push(s); return s; },
      getSheetByName: n => ss._sheets.find(s => s._name === n) || null
    });
    ss._sheets.push(makeSheet('Sheet1', ss));
    spreadsheets[id] = ss;
    return ss;
  }

  // Chainable recorder for CardService builders
  function recorder(kind) {
    const calls = [];
    const target = { kind, calls };
    const p = new Proxy(target, {
      get(t, prop) {
        if (prop in t) return t[prop];
        if (prop === 'build') return () => p;
        return (...args) => { calls.push([prop, args]); return p; };
      }
    });
    return p;
  }
  const CardService = new Proxy({}, {
    get(_, prop) {
      if (typeof prop === 'string' && prop.startsWith('new')) return () => recorder(prop.slice(3));
      return new Proxy({}, { get: (_, v) => `${String(prop)}.${String(v)}` });
    }
  });

  const ctx = {
    console,
    Date, // share the realm so instanceof Date works across test + script
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = v; }
      })
    },
    SpreadsheetApp: {
      create: makeSpreadsheet,
      openById: id => { if (!spreadsheets[id]) throw new Error('not found'); return spreadsheets[id]; }
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: fn => ({ timeBased: () => ({ everyMinutes: n => ({ create: () => {
        const t = { getHandlerFunction: () => fn, n }; triggers.push(t); return t; } }) }) })
    },
    ContentService: { createTextOutput: s => ({ text: s }) },
    GmailApp: {
      search: (q, start, max) => { env.lastQuery = q; return threads.slice(start, start + max); },
      getMessagesForThreads: ts => ts.map(t => t.messages),
      sendEmail: (to, subject, body, opts) => sentMail.push({ to, subject, body, opts })
    },
    Session: {
      getEffectiveUser: () => ({ getEmail: () => 'me@example.com' }),
      getScriptTimeZone: () => 'Asia/Kolkata'
    },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      formatDate: d => d.toISOString()
    },
    CardService
  };
  const env = { ctx, props, spreadsheets, sentMail, triggers, setThreads: t => { threads = t; } };
  return env;
}

function msg({ date, body, to = 'hr@acme.com', cc = '', subject = 'Application', draft = false }) {
  return {
    isDraft: () => draft, getDate: () => date, getBody: () => body,
    getTo: () => to, getCc: () => cc, getSubject: () => subject
  };
}

function load(env, webAppUrl) {
  let src = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
  src = src.replace("const WEB_APP_URL = '';", `const WEB_APP_URL = '${webAppUrl}';`);
  vm.createContext(env.ctx);
  vm.runInContext(src, env.ctx, { filename: 'Code.gs' });
  return (code) => vm.runInContext(code, env.ctx);
}

module.exports = { makeEnv, load, msg };
