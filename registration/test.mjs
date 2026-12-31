// Run with: node --test registration/test.mjs
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import vm from "node:vm";

const source = readFileSync(new URL("Code.gs", import.meta.url), "utf8");

function service({ quota = 100, fail = false } = {}) {
  const rows = [], mail = [], locks = { held: 0 };
  const sheet = { getLastRow: () => rows.length, appendRow: row => rows.push(row),
    getDataRange: () => ({ getValues: () => rows }) };
  const context = vm.createContext({ Date, console: { error() {} },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheets: () => [sheet] }), flush() {} },
    LockService: { getScriptLock: () => ({ waitLock: () => locks.held++, releaseLock: () => locks.held-- }) },
    MailApp: { getRemainingDailyQuota: () => quota, sendEmail(m) { if (fail) throw new Error("private detail"); mail.push(m); } },
    ContentService: { MimeType: { JSON: "json" }, createTextOutput: text => ({ setMimeType: () => JSON.parse(text) }) } });
  vm.runInContext(source, context);
  return { rows, mail, locks, post: parameter => context.doPost({ parameter }) };
}

test("registers and emails the installer link without submitted text", () => {
  const s = service();
  assert.equal(s.post({ name: "Buy now example.test", email: " Person@Example.com " }).ok, true);
  assert.deepEqual([...s.rows[1].slice(1)], ["Buy now example.test", "person@example.com"]);
  assert.equal(s.mail[0].to, "person@example.com");
  for (const text of [s.mail[0].body, s.mail[0].htmlBody]) {
    assert.match(text, /releases\/latest\/download\/FlowPilot-Setup\.msi/);
    assert.doesNotMatch(text, /Buy now/);
  }
  assert.equal(s.locks.held, 0);
});

test("rejects bad input, several recipients and bots", () => {
  const s = service();
  for (const email of ["", "none", "a@b.com,c@d.com", "a@b.com;c@d.com", "A <a@b.com>", "a@b.com\nx"])
    assert.equal(s.post({ name: "A", email }).ok, false, email);
  assert.equal(s.post({ email: "a@b.com" }).ok, false);
  assert.equal(s.post({ name: "A", email: "a@b.com", website: "x" }).ok, true);
  assert.equal(s.mail.length, 0);
});

test("limits each address, the day and the Google quota", () => {
  const s = service();
  for (let i = 0; i < 4; i++) s.post({ name: "A", email: "a@b.com" });
  assert.equal(s.mail.length, 3);
  for (let i = 0; i < 100; i++) s.post({ name: "A", email: `p${i}@b.com` });
  assert.equal(s.mail.length, 80);
  s.rows.slice(1).forEach(row => { row[0] = new Date(Date.now() - 25 * 3600e3); });
  assert.equal(s.post({ name: "A", email: "a@b.com" }).ok, true);
  assert.equal(service({ quota: 0 }).post({ name: "A", email: "a@b.com" }).ok, false);
});

test("neutralizes formulas and hides internal errors", () => {
  const s = service();
  s.post({ name: "=IMPORTXML(1)", email: "+a@b.com" });
  assert.deepEqual([...s.rows[1].slice(1)], ["'=IMPORTXML(1)", "'+a@b.com"]);
  const result = service({ fail: true }).post({ name: "A", email: "a@b.com" });
  assert.equal(result.ok, false);
  assert.doesNotMatch(result.message, /private/);
});
