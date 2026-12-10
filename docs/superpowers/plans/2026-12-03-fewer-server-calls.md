# ลดจำนวนครั้งที่เรียก server (แนว A) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** ใบจัดยา → บันทึกการรักษา เรียก server 4 ครั้ง (จาก 10), บวกชำระแยก 6 ครั้ง (จาก 15), เปิดเว็บ admin 2 / staff 1 ครั้ง

**Architecture:** การบันทึกส่งคำขอ `want` ไปกับ payload แล้ว server แนบข้อมูลใหม่กลับมาใน `fresh` หลังปล่อย lock หน้ารายการเก็บ "ใบที่ยังเหลือยา" และแถวบันทึกไว้ในหน่วยความจำ 5 นาทีเพื่อเปิดฟอร์มโดยไม่เรียก และตอนเปิดเว็บใช้ `getBootData` คำขอเดียว

**Tech Stack:** Google Apps Script (`gas/Code.js`), JavaScript ธรรมดาใน `gas/index.html`, เทส `node --test` กับชีตจำลองใน `.test-harness/`

**Spec:** `docs/superpowers/specs/2026-12-03-fewer-server-calls-design.md`

## Global Constraints
- branch `dispense-flow` ต่อจาก `acfb5c4` ห้าม `clasp push` จาก `gas/` ไปเว็บจริง ทดสอบบนเว็บ test เท่านั้น
- **commit / push / deploy เมื่อผู้ใช้สั่งเท่านั้น** ท้ายแต่ละ task เป็นจุดตรวจ ไม่ใช่ commit
- เขียนเทสให้ล้มก่อน เทสเดิมต้องผ่าน (ตอนเริ่ม 49/49): `node --test .test-harness/dispense.test.js .test-harness/port-*.test.js .test-harness/receipt-close.test.js .test-harness/fewer-*.test.js` (ด้านล่างเรียก **ALL**)
- `gas/index.html` เป็น CRLF, `gas/Code.js` เป็น LF แก้แล้วต้องคงแบบเดิม
- อายุข้อมูลที่เก็บไว้ `HELD_MS = 300000` และถูกล้างเมื่อมีการบันทึก
- การแนบ `fresh` ล้มต้องไม่ทำให้การบันทึกล้ม
- `keepSave_` จำเฉพาะผลการบันทึก ไม่จำ `fresh` และคำตอบ `{duplicate}` ไม่แนบ
- ข้อความกันเขียนทับ: `บันทึกนี้ถูกแก้ไขไปแล้วหลังจากที่เปิดฟอร์ม — กรุณาปิดแล้วเปิดใหม่ แล้วแก้อีกครั้ง`
- localStorage `valin_data` ไม่เก็บรายชื่อผู้ใช้ระบบ (`staff`) และรายชื่อคนไข้ ลบเมื่อ logout
- อ่านโค้ดเว็บจริงด้วย `git show main:gas/...` เป็นแบบได้ แต่ไม่ cherry-pick

## จุดที่แผนต่างจากเอกสารออกแบบ
เอกสารออกแบบเข้าใจว่า `assignReceiptNo_` อัปเดต `UpdatedAt` แล้วนับเป็นข้อดี แต่ปุ่ม "พิมพ์ใบเสร็จ" อยู่ในฟอร์มแก้ไขด้วย ถ้านับ ฟอร์มที่เปิดอยู่จะบันทึกไม่ได้หลังพิมพ์ `saveRecord` ใช้ `ReceiptNo` ของแถวเดิมเสมอ จึงให้ `assignReceiptNo_` **เลิกแตะ `UpdatedAt`** (Task 3)

## Review Focus
1. พิมพ์ใบเสร็จจากฟอร์มแก้ไขที่เปิดอยู่ แล้วกดบันทึก → ต้องบันทึกได้ (Task 3)
2. กด "บันทึกการรักษา" จากใบ ขณะมีรายการใบเก็บไว้ → ฟอร์มต้องเลือกใบนั้นให้ (Task 2)
3. เปลี่ยนหน้า / ตัวกรองระหว่างบันทึกยังไม่ตอบ → `fresh` ต้องไม่ทับรายการที่ดูอยู่ (Task 1)
4. เครื่องอื่นใช้ยา / แก้บันทึกไปก่อน การบันทึกถูกปฏิเสธ → เปิดใหม่ต้องได้ข้อมูลใหม่ ไม่ใช่ชุดที่เก็บไว้ (Task 3)
5. คนใช้ร่วมเครื่อง: login อีกคนต้องไม่เห็น `valin_data` ของคนก่อน และ staff ไม่ได้รายชื่อผู้ใช้ระบบ (Task 4)

## โครงไฟล์
- `gas/Code.js`: `fresh` (Task 1), `openDocs_` (2), `version` (3), boot (4)
- `gas/index.html`: ชั้น `call()` และตัวโหลดของแต่ละหน้า
- `.test-harness/fewer-lib.js`: ตัวช่วยเทสร่วม; `fewer-1..4.test.js`; `count.js`

---

### Task 1: คำตอบของการบันทึกแนบข้อมูลใหม่ (A1)

**Files:** Modify `gas/Code.js` (`saveMedWithdrawal`, `saveRecord`, `payRecord`), `gas/index.html` (`saveWithdrawModal`, `saveRecordModal`, `savePaymentModal`, `afterWithdrawWrite`, `afterRecordWrite`, `loadWithdrawals`, `loadRecords`); Create `.test-harness/fewer-lib.js`, `fewer-1.test.js`, `count.js`; Modify `port-resend.test.js`

**Interfaces — Produces:**
- Server `withFresh_(token, result, want) → result`; `freshData_(token, want) → {stock?: {data}, patients?: {data}, view?: {name, data}}`
- `want = {stock?: true, patients?: true, view?: {name: 'withdraw'|'records', args: {page, filters}} | {name: 'calendar', year, month} | {name: 'deposits'}}`
- Client `onScreen(id)`, `withdrawArgs()`, `recordsArgs()`, `viewKey(name)`, `askFresh({patients}) → {want, key}`, `applyFresh(res, asked) → {stock, patients, view}` (booleans), `afterWithdrawWrite(applied)`, `afterRecordWrite(applied)`

- [ ] **Step 1: ตัวช่วยเทส** `.test-harness/fewer-lib.js`

```js
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('node:assert');
const read = (f) => fs.readFileSync(path.join(__dirname, '..', 'gas', f), 'utf8').replace(/\r\n/g, '\n');
const html = read('index.html');
const TODAY = (() => { const d = new Date(), p = (n) => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; })();
const plain = (v) => JSON.parse(JSON.stringify(v));
const ok = (r) => { assert.ok(r.ok, r.message || JSON.stringify(r)); return r.data; };

/** Code.js on in-memory sheets with a working script cache and the real cache invalidators. */
function server() {
  const g = vm.createContext({ console });
  const run = (src, name) => vm.runInContext(src, g, { filename: name });
  run(fs.readFileSync(path.join(__dirname, 'runtime.js'), 'utf8'), 'runtime.js');
  run(read('Code.js'), 'Code.js');
  const real = ['invalidateMasterCache_', 'invalidateStockLiteCache_', 'invalidatePatientsLiteCache_'].map((n) => [n, g[n]]);
  run('__installStubs(globalThis)', 'stubs');
  real.forEach(([n, f]) => { g[n] = f; });
  const mem = {};
  g.CacheService = { getScriptCache: () => ({ get: (k) => (k in mem ? mem[k] : null), put: (k, v) => { mem[k] = v; }, remove: (k) => { delete mem[k]; }, getAll: (ks) => Object.fromEntries(ks.filter((k) => k in mem).map((k) => [k, mem[k]])), putAll: (o) => Object.assign(mem, o), removeAll: (ks) => ks.forEach((k) => delete mem[k]) }) };
  g.__T.Sales = [{ SalesID: 'S1', Name: 'เซลล์เอ', Status: 'active', CommissionRate: 10 }];
  g.__T.Doctors = [{ DoctorID: 'D1', Name: 'หมอหนึ่ง', Status: 'active', CommissionPct: 20 }];
  g.__T.Patients = [{ ID: 'P1', FirstName: 'คนไข้', LastName: 'หนึ่ง', Nickname: 'หนึ่ง', Phone: '0800000001', HN: 'HN1' }];
  g.__T.Stock = [{ ItemID: 'M1', Name: 'โบท็อกซ์', Unit: 'ขวด', Qty: 100, StockType: 'medicine', CostPrice: 50, Price1: 100 }];
  g.__T.Procedures = [{ ProcID: 'PR1', Name: 'หัตถการ', Price: 1000, Status: 'active' }];
  return g;
}
const doc = (extra) => Object.assign({ date: TODAY, docNo: 'JY-1', salesId: 'S1', lines: [{ itemId: 'M1', qty: 10 }] }, extra);
const record = (extra) => Object.assign({ date: TODAY, patientId: 'P1', salesId: '', useWithdraw: true, withdrawItems: [], useProcedure: true, procedureItems: [{ procId: 'PR1', amount: 1000, doctorId: 'D1' }] }, extra);

/** One top-level function of the client script, by name. */
function pick(name) {
  const a = html.indexOf('\n  function ' + name + '('); assert.ok(a > -1, 'no function ' + name);
  const eol = html.indexOf('\n', a + 1), first = html.slice(a + 1, eol);
  if (/\}\s*(\/\/.*)?$/.test(first)) return first;
  return html.slice(a + 1, html.indexOf('\n  }\n', a) + 4);
}
/** A VM holding the named client functions; `sent` collects call()s as {fn, args, answer(res)}. */
function client(names, globals) {
  const sent = [];
  const g = vm.createContext(Object.assign({ console, JSON, Object, Array, Math, Date, Promise, session: { token: 't', user: { username: 'u', level: 'admin' } }, render() {}, toast() {}, gsOpts: (o) => o,
    call: (fn, ...args) => ({ then: (done) => { sent.push({ fn, args, answer: done }); } }) }, globals));
  g.window = g;
  vm.runInContext(names.map(pick).join('\n'), g);
  return { g, sent, fns: () => sent.map((s) => s.fn) };
}
module.exports = { server, doc, record, client, pick, html, read, plain, ok, TODAY };
```

- [ ] **Step 2: เทสที่ต้องล้ม** `.test-harness/fewer-1.test.js`

```js
const test = require('node:test'), assert = require('node:assert');
const { server, doc, record, client, plain, ok } = require('./fewer-lib');
const WANT = { stock: true, view: { name: 'withdraw', args: { page: 1, filters: {} } } };

test('save ใบ carries stock and the asked list, as the loaders give them', () => {
  const g = server();
  const res = g.saveMedWithdrawal('t', doc({ want: WANT }));
  assert.deepStrictEqual(plain(res.fresh.stock.data), plain(ok(g.listAllStockLite('t'))));
  assert.equal(res.fresh.stock.data[0].qty, 90);
  assert.equal(res.fresh.view.name, 'withdraw');
  assert.deepStrictEqual(plain(res.fresh.view.data), plain(ok(g.listMedWithdrawals('t', WANT.view.args))));
});
test('saveRecord and payRecord carry the records list; a new patient list when asked', () => {
  const g = server();
  const view = { name: 'records', args: { page: 1, filters: {} } };
  const saved = g.saveRecord('t', record({ want: { patients: true, view } }));
  assert.equal(saved.fresh.view.data.items[0].id, saved.data.id);
  assert.equal(saved.fresh.patients.data.length, 1);
  assert.equal(saved.fresh.stock, undefined);
  const paid = g.payRecord('t', saved.data.id, { status: 'paid', paymentMethod: 'เงินสด', want: { view } });
  assert.equal(paid.fresh.view.data.items[0].status, 'paid');
});
test('no want, a refusal, or the repeated-number question: nothing attached', () => {
  const g = server();
  assert.equal(g.saveMedWithdrawal('t', doc()).fresh, undefined);
  assert.equal(g.saveMedWithdrawal('t', doc({ want: WANT })).fresh, undefined);
  assert.equal(g.saveRecord('t', record({ patientId: 'x', want: WANT })).fresh, undefined);
});
test('a list that fails to read does not fail the save', () => {
  const g = server();
  g.listMedWithdrawals = () => { throw new Error('boom'); };
  const res = g.saveMedWithdrawal('t', doc({ want: WANT }));
  assert.equal(res.ok, true);
  assert.equal(res.fresh.view, undefined);
  assert.ok(res.fresh.stock);
});
test('a resent save gets the first answer with newly read data', () => {
  const g = server();
  const a = g.saveMedWithdrawal('t', doc({ clientKey: 'k', want: WANT }));
  g.saveMedWithdrawal('t', doc({ docNo: 'JY-2' }));
  const b = g.saveMedWithdrawal('t', doc({ clientKey: 'k', want: WANT }));
  assert.equal(b.data.docId, a.data.docId);
  assert.equal(b.fresh.stock.data[0].qty, 80);
});

/* browser */
const NAMES = ['onScreen', 'withdrawArgs', 'withdrawKey', 'recordsArgs', 'recordsKey', 'viewKey', 'askFresh', 'applyFresh'];
const app = (screen, extra) => {
  const held = {};
  const c = client(NAMES.concat(extra || []), { swrPut: (k, v) => { held[k] = v; }, holdOpenDocs() {}, holdRows() {}, saveLocalData() {},
    state: { screen, suggestCache: {}, dataV: {}, withdraw: { page: 1, q: '', status: '', salesId: '', list: null }, records: { page: 1, q: '', doctorId: '', status: '', view: 'list', list: null, calYear: 2026, calMonth: 12 }, deposits: { list: null }, stock: { list: null } } });
  c.held = held; return c;
};
test('askFresh asks only for the screen that is showing', () => {
  assert.equal(app('withdraw').g.askFresh({}).want.view.name, 'withdraw');
  assert.equal(app('records').g.askFresh({}).want.view.name, 'records');
  const cal = app('records'); cal.g.state.records.view = 'calendar';
  assert.deepStrictEqual(plain(cal.g.askFresh({}).want.view), { name: 'calendar', year: 2026, month: 12 });
  assert.equal(app('patients').g.askFresh({}).want.view, undefined);
});
test('applyFresh fills the screen; an answer for a list no longer shown does not replace it', () => {
  const c = app('withdraw'), asked = c.g.askFresh({});
  const fresh = { stock: { data: [1] }, view: { name: 'withdraw', data: { items: [] } } };
  assert.deepStrictEqual(plain(c.g.applyFresh({ fresh }, asked)), { stock: true, patients: false, view: true });
  assert.ok(c.g.state.withdraw.list);
  const late = app('withdraw'), q = late.g.askFresh({});
  late.g.state.withdraw.page = 2; late.g.state.withdraw.list = 'page2';
  late.g.applyFresh({ fresh }, q);
  assert.equal(late.g.state.withdraw.list, 'page2');
});
test('after a write only what was not attached, and only the screen showing, is loaded', () => {
  const run = (screen, fn, applied) => {
    const loads = [];
    const c = client(['onScreen', fn], { state: { screen, stock: { list: 1 }, records: { view: 'list', calData: 1 }, withdraw: { list: 1 } },
      loadWithdrawals: () => loads.push('wd'), loadRecords: () => loads.push('rec'), loadCalendar: () => loads.push('cal'), loadStock: () => loads.push('stock'), loadDeposits: () => loads.push('dep'), refreshStockSuggestCache: () => loads.push('lite') });
    c.g[fn](applied); return loads;
  };
  assert.deepStrictEqual(run('withdraw', 'afterWithdrawWrite', { stock: true, view: true }), []);
  assert.deepStrictEqual(run('withdraw', 'afterWithdrawWrite'), ['lite', 'wd']);
  assert.deepStrictEqual(run('records', 'afterRecordWrite', { stock: true, view: true }), []);
  assert.deepStrictEqual(run('records', 'afterRecordWrite'), ['lite', 'rec']);
  assert.deepStrictEqual(run('patients', 'afterRecordWrite', { stock: true }), []);
});
```

- [ ] **Step 3:** `node --test .test-harness/fewer-1.test.js` → ล้มเพราะยังไม่มี `fresh` / `askFresh`
- [ ] **Step 4: server** — `withFresh_` ทำงานเฉพาะ `result.ok && result.data && !result.data.duplicate && want` ห่อผลของทั้งสามฟังก์ชันนอก `safeCall_` (หลังปล่อย lock และหลัง `keepSave_` รวมทางที่คืน `seen`) `freshData_` เรียกฟังก์ชันอ่านสาธารณะเดิม (`listAllStockLite`, `listAllPatientsLite`, `listMedWithdrawals`, `listRecords`, `listRecordsForCalendar`, `listDeposits`) ภายใน `beginWriteScope_()` / `endWriteScope_()` เพื่ออ่านชีตรอบเดียว ใส่เฉพาะส่วนที่ `ok` แต่ละส่วนมี try ของตัวเอง
- [ ] **Step 5: client** — `loadWithdrawals` / `loadRecords` ใช้ `withdrawArgs()` / `recordsArgs()`; สามฟังก์ชันบันทึกตั้ง `payload.want` **หลัง** `saveKey` แล้วเรียก `applyFresh` ก่อน `after…Write(applied)`; `patients: true` เมื่อสร้างคนไข้ใหม่; `applyFresh` ใช้ `swrPut(key, data)` และตั้ง `state.<view>.list` / `calData` เมื่อ `asked.key === viewKey(name)`; `after…Write` เรียก `refreshStockSuggestCache` เมื่อไม่มี `applied.stock` และโหลดเฉพาะ `onScreen` (หน้าสต๊อกด้วย) ลบ `refreshStockSuggestCache()` และ `loadStock()` ซ้ำใน `saveRecordModal` ปุ่มอื่นที่เรียก `after…Write()` ไม่มีอาร์กิวเมนต์ใช้ต่อได้
- [ ] **Step 6:** `port-resend.test.js` สองเทสของฟอร์ม เพิ่ม global `askFresh: () => ({ want: undefined })`, `applyFresh: () => ({})`
- [ ] **Step 7:** `.test-harness/count.js` — อ่าน `harness.html` แล้วเขียน `harness-count.html` โดยแทน `var r = window[k].apply(null, a);` ด้วยโค้ดที่ push `{fn: k, kb, reads, cells}` เข้า `window.__log` (`reads`/`cells` = ผลต่างของ `__api.reads` / `__api.cells`, `kb` = ความยาว JSON / 1024) และ throw ถ้าหาข้อความที่จะแทนไม่เจอ
- [ ] **Step 8:** ALL ผ่าน; `node .test-harness/build.js && node .test-harness/count.js` แล้วในหน้า `/harness-count.html`: บันทึกใบจัดยาได้ `__log` = `saveMedWithdrawal` ครั้งเดียว, บันทึกการรักษาได้ `saveRecord` ครั้งเดียว, ชำระได้ `payRecord` ครั้งเดียว และรายการบนจออัปเดต

---

### Task 2: ฟอร์มบันทึกการรักษาใหม่เปิดโดยไม่เรียก (A2)

**Files:** Modify `gas/Code.js` (`listOpenWithdrawals`, `listMedWithdrawals`), `gas/index.html` (`loadWithdrawals`, `applyFresh`, `newRecordModal`, `withdrawToRecord`, `loadDraftDocs`, `call`); Create `.test-harness/fewer-2.test.js`

**Interfaces — Produces:** server `openDocs_(medRows, records, recordId) → doc[]`; `listMedWithdrawals` data มี `openDocs`; client `HELD_MS`, `swrGen`, `holdOpenDocs(docs)`, `heldOpenDocs() → copy | null`, `newRecordModal(preselectDocId?)`

- [ ] **Step 1: เทสที่ต้องล้ม**

```js
const test = require('node:test'), assert = require('node:assert');
const { server, doc, client, html, plain, ok } = require('./fewer-lib');

test('listMedWithdrawals carries the open ใบ, whatever the filter, as listOpenWithdrawals gives them', () => {
  const g = server();
  ok(g.saveMedWithdrawal('t', doc()));
  const list = ok(g.listMedWithdrawals('t', { page: 1, filters: { state: 'done' } }));
  assert.equal(list.items.length, 0);
  assert.deepStrictEqual(plain(list.openDocs), plain(ok(g.listOpenWithdrawals('t', ''))));
});

const app = () => {
  const store = {}; let now = 1000;
  const c = client(['holdOpenDocs', 'heldOpenDocs'], { HELD_MS: 300000, Date: { now: () => now }, swrGet: (k) => store[k] || null, swrPut: (k, v) => { store[k] = v; } });
  return Object.assign(c, { store, later: (ms) => { now += ms; } });
};
test('held open ใบ: a copy, for 5 minutes', () => {
  const c = app();
  assert.equal(c.g.heldOpenDocs(), null);
  c.g.holdOpenDocs([{ docId: 'A' }]);
  c.g.heldOpenDocs()[0].docId = 'changed';
  assert.equal(c.g.heldOpenDocs()[0].docId, 'A');
  c.later(300001);
  assert.equal(c.g.heldOpenDocs(), null);
});
const form = (held, id, preselect) => {
  const c = client(['loadDraftDocs', 'newRecordModal', 'withdrawToRecord'], {
    state: { records: {}, draft: null }, todayStr: () => '2026-12-03', emptyLineItemGroups: () => ({ _picked: [''], _wd: {} }),
    openModal: (t, d) => { c.g.state.draft = d; }, heldOpenDocs: () => held, draftDoc: (d, i) => (d._docs || []).find((x) => x.docId === i), syncWdEntries() {}, updateRecordPreview() {} });
  return c;
};
test('Review focus 2: บันทึกการรักษา from a ใบ with held docs: no request, that ใบ picked', () => {
  const c = form([{ docId: 'A', salesId: 'S1', lines: [] }]);
  c.g.withdrawToRecord('A');
  assert.deepStrictEqual(c.fns(), []);
  assert.deepStrictEqual(plain(c.g.state.draft._picked), ['A']);
  assert.equal(c.g.state.draft.salesId, 'S1');
  assert.equal(c.g.state.draft.useWithdraw, true);
});
test('nothing held, or an existing record: the server is asked', () => {
  const none = form(null); none.g.newRecordModal();
  assert.deepStrictEqual(none.fns(), ['listOpenWithdrawals']);
  const edit = form([]); edit.g.state.draft = { id: 'R1', _picked: [], _wd: {} }; edit.g.loadDraftDocs();
  assert.deepStrictEqual(edit.fns(), ['listOpenWithdrawals']);
});
test('every answered, refused or lost save clears what is held', () => {
  const call = html.slice(html.indexOf('  function call(fnName)'), html.indexOf('  function gsOpts('));
  assert.match(call, /var settle = [^\n]*swrClear\(\)/);
  assert.match(html, /function swrClear\(\) \{[^}]*swrGen\+\+/);
});
```

- [ ] **Step 2:** รันแล้วล้ม
- [ ] **Step 3:** แยก `openDocs_` จาก `listOpenWithdrawals`; `listMedWithdrawals` ใส่ `openDocs` จากแถวที่อ่านแล้ว
- [ ] **Step 4:** client: ย้าย `swrClear()` ของการบันทึกจาก `.then` ไปไว้ใน `settle` ของ `call()` (ล้างเมื่อสำเร็จ ถูกปฏิเสธ หรือหาย); `swrClear` เพิ่ม `swrGen++`; `loadWithdrawals` เรียก `holdOpenDocs` เฉพาะเมื่อ `swrGen` ไม่เปลี่ยนตั้งแต่ส่ง; `applyFresh` เรียกเมื่อ view มี `openDocs`; เก็บใต้ `swrPut('openDocs', {docs, at})`; `newRecordModal(preselectDocId)` ตั้ง `useWithdraw` / `_preselect` ก่อน `loadDraftDocs` และ `withdrawToRecord(id)` เหลือเรียกฟังก์ชันนี้; `loadDraftDocs` ใช้ `heldOpenDocs()` เมื่อ `!d.id` ผ่านขั้นตอนเติมแบบเดียวกับคำตอบจาก server (แล้ว `render`)
- [ ] **Step 5:** ALL ผ่าน; หน้านับ: เปิดหน้าใบจัดยา → กดบันทึกการรักษาจากใบ → `__log` ไม่มีรายการใหม่ และใบถูกเลือกแล้ว

---

### Task 3: แก้ไข / ชำระเปิดจากรายการ และกันเขียนทับ (A3)

**Files:** Modify `gas/Code.js` (`mapRecordOut_`, `listRecords`, `saveRecord`, `payRecord`, `assignReceiptNo_`), `gas/index.html` (`loadRecords`, `applyFresh`, `editRecordModal`, `payRecordAction`, `savePaymentModal`); Create `.test-harness/fewer-3.test.js`

**Interfaces — Produces:** server `recordVersion_(r) → string` (`yyyy-MM-dd HH:mm:ss` ทั้งเมื่อชีตให้ข้อความหรือ Date), `mapRecordOut_().version`, `listRecords` items มี `patientNickname`; payload `version` ของ `saveRecord` / `payRecord` (ไม่ส่ง = ไม่ตรวจ); client `holdRows(items)`, `heldRow(id) → copy | null`, `openRecordForm(d)`

- [ ] **Step 1: เทสที่ต้องล้ม**

```js
const test = require('node:test'), assert = require('node:assert');
const { server, record, client, plain, ok, TODAY } = require('./fewer-lib');
const timed = () => { const g = server(); let s = 0; g.nowStr_ = () => `${TODAY} 10:00:${String(++s).padStart(2, '0')}`; return g; };

test('a list row is what getRecord gives', () => {
  const g = timed(); const a = ok(g.saveRecord('t', record()));
  const row = ok(g.listRecords('t', { page: 1, filters: {} })).items[0];
  assert.deepStrictEqual(plain(row), plain(ok(g.getRecord('t', a.id))));
  assert.ok(row.version);
});
test('saveRecord and payRecord from an old copy are refused; no version is not checked', () => {
  const g = timed(); const a = ok(g.saveRecord('t', record()));
  ok(g.saveRecord('t', record({ id: a.id, version: a.version, note: 'ใหม่' })));
  for (const r of [g.saveRecord('t', record({ id: a.id, version: a.version, note: 'เก่า' })), g.payRecord('t', a.id, { status: 'paid', paymentMethod: 'เงินสด', version: a.version })]) {
    assert.equal(r.ok, false);
    assert.equal(r.message, 'บันทึกนี้ถูกแก้ไขไปแล้วหลังจากที่เปิดฟอร์ม — กรุณาปิดแล้วเปิดใหม่ แล้วแก้อีกครั้ง');
  }
  assert.equal(g.__T.Records[0].Note, 'ใหม่');
  ok(g.saveRecord('t', record({ id: a.id })));
});
test('Review focus 1: printing a receipt from an open form does not make the form out of date', () => {
  const g = timed(); const a = ok(g.saveRecord('t', record()));
  ok(g.payRecord('t', a.id, { status: 'paid', paymentMethod: 'เงินสด' }));
  const open = ok(g.getRecord('t', a.id));
  g.assignReceiptNo_(a.id); // what พิมพ์ใบเสร็จ does to the row
  assert.ok(g.__T.Records[0].ReceiptNo);
  ok(g.saveRecord('t', record({ id: a.id, version: open.version, status: 'paid' })));
});
test('held rows: a copy for 5 minutes; edit and pay open from it with no request', () => {
  const store = {}; let now = 0; const opened = [];
  const c = client(['holdRows', 'heldRow', 'editRecordModal', 'payRecordAction'], { HELD_MS: 300000, Date: { now: () => now }, state: { records: {} },
    swrGet: (k) => store[k] || null, swrPut: (k, v) => { store[k] = v; }, openRecordForm: (d) => opened.push(['form', d.id]), openPaymentModal: (d) => opened.push(['pay', d.id]) });
  c.g.holdRows([{ id: 'R1', version: 'v' }]);
  c.g.editRecordModal('R1'); c.g.payRecordAction('R1');
  assert.deepStrictEqual(opened, [['form', 'R1'], ['pay', 'R1']]);
  assert.deepStrictEqual(c.fns(), []);
  now = 300001; c.g.editRecordModal('R1');
  assert.deepStrictEqual(c.fns(), ['getRecord']);
});
test('Review focus 4: the payment form sends the version it was opened with', () => {
  const c = client(['savePaymentModal'], { state: { draft: { id: 'R1', rec: { version: 'v7' } } }, payPayload: () => ({ status: 'paid' }), payTotal: () => 1, saveKey: () => 'k', askFresh: () => ({}), applyFresh: () => ({}) });
  c.g.savePaymentModal();
  assert.equal(c.sent[0].args[1].version, 'v7');
});
```

- [ ] **Step 2:** รันแล้วล้ม
- [ ] **Step 3:** server: เทียบ `version` ภายใน lock หลัง `seenSave_`; `listRecords` อ่านชีตคนไข้ครั้งเดียวเพื่อได้ทั้ง `hn` และ `patientNickname`; `assignReceiptNo_` ไม่เขียน `UpdatedAt` (ตรวจด้วย grep ว่าไม่มีที่อ่าน `UpdatedAt` ของ Records เพื่อรู้เรื่องใบเสร็จ)
- [ ] **Step 4:** client: `loadRecords` (เฉพาะเมื่อ `swrGen` ไม่เปลี่ยน) และ `applyFresh` ของ view `records` เรียก `holdRows`; เก็บใต้ `swrPut('row|' + id, {record, at})`; แยกการเตรียม draft ใน `editRecordModal` ออกเป็น `openRecordForm(d)`; `editRecordModal` / `payRecordAction` ใช้ `heldRow` ก่อน; `savePaymentModal` ใส่ `payload.version` จาก `d.rec` (ถ้ามี) ก่อน `saveKey`; `openRecordPanel` ไม่เปลี่ยน
- [ ] **Step 5:** ALL ผ่าน; หน้านับ: เปิดหน้าบันทึกการรักษา → แก้ไข และ ชำระ ไม่เพิ่ม `getRecord`

---

### Task 4: เปิดเว็บด้วยคำขอเดียว (A4)

**Files:** Modify `gas/Code.js` (CONFIG.CACHE, `invalidate*Cache_`, `listAllPatientsLite`, `listAllStockLite`, `freshData_`), `gas/index.html` (`init`, `doLogin`, `afterLogin`, `resetToLogin`, `refreshMaster`, `refresh*SuggestCache`, `applyFresh`); Modify `port-call.test.js`, `docs/superpowers/plans/2026-12-03-port-performance-to-dispense-flow.md`; Create `.test-harness/fewer-4.test.js`

**Interfaces — Produces:** `CONFIG.CACHE.DATA_VERSION_PREFIX: 'DATAVER_'`; `dataVersion_(key)`, `bumpDataVersion_(key)`, `masterPart_(session, have)`, `patientsLitePart_(have)`, `stockLitePart_(have)` แต่ละ part = `{ok: true, v, data}` หรือ `{ok: true, v, same: true}`; `getBootData(token, {master, patients, stock}) → {ok, user, master, patients, stock, pcheckPending}`; client `DATA_KEY = 'valin_data'`, `state.dataV`, `loadLocalData()`, `saveLocalData()`, `haveV(name)`, `applyBootData(res)`, `bootData() → Promise`, `enterApp(res)`

- [ ] **Step 1: เทสที่ต้องล้ม**

```js
const test = require('node:test'), assert = require('node:assert');
const { server, doc, client, plain, ok } = require('./fewer-lib');

test('getBootData gives master, patients, stock and the orders waiting; unchanged parts are not resent', () => {
  const g = server();
  g.__T.Orders = [{ PoID: 'PO1', Status: 'pending' }];
  const a = g.getBootData('t', {});
  assert.equal(a.ok, true);
  assert.equal(a.user.level, 'admin');
  assert.equal(a.pcheckPending, ok(g.listPurchaseChecks('t', {})).counts.pending);
  const b = g.getBootData('t', { master: a.master.v, patients: a.patients.v, stock: a.stock.v });
  assert.deepStrictEqual([b.master.same, b.patients.same, b.stock.same], [true, true, true]);
  ok(g.saveMedWithdrawal('t', doc()));
  const c = g.getBootData('t', { stock: a.stock.v });
  assert.equal(c.stock.data[0].qty, 90);
});
test('Review focus 5: staff get no staff list', () => {
  const g = server(); g.__LEVEL = 'staff';
  assert.equal(g.getBootData('t', {}).master.data.staff, undefined);
});
const local = (stored, user) => {
  const kept = Object.assign({}, stored);
  const c = client(['loadLocalData', 'saveLocalData', 'haveV'], { DATA_KEY: 'valin_data', session: { token: 't', user: { username: user } },
    state: { master: null, suggestCache: { patients: null, stock: null }, dataV: {} },
    localStorage: { getItem: (k) => kept[k] || null, setItem: (k, v) => { kept[k] = v; }, removeItem: (k) => { delete kept[k]; } } });
  return Object.assign(c, { kept });
};
test('local data: no staff list, no patients, and only for the same user', () => {
  const a = local({}, 'u1');
  a.g.state.master = { staff: [{ username: 'x' }], doctors: [1] };
  a.g.state.suggestCache = { patients: [{ phone: '08' }], stock: [2] };
  a.g.state.dataV = { master: 'm', stock: 's', patients: 'p' };
  a.g.saveLocalData();
  assert.doesNotMatch(a.kept.valin_data, /"staff"|"patients"|"08"/);
  const same = local(a.kept, 'u1'); same.g.loadLocalData();
  assert.equal(same.g.haveV('stock'), 's');
  const other = local(a.kept, 'u2'); other.g.loadLocalData();
  assert.equal(other.g.state.master, null);
  assert.equal(other.g.haveV('stock'), '');
});
```

เพิ่มเทสอีกสองข้อในไฟล์เดียวกัน: (ก) `resetToLogin` ลบ `valin_data` และล้าง `state.dataV`; (ข) `enterApp` ของ admin เรียกเพิ่มเฉพาะ `getDashboardData` และของ staff ไม่เรียกเลย (ไม่มี logo)

- [ ] **Step 2:** รันแล้วล้ม
- [ ] **Step 3:** server ตามแบบ `git show main:gas/Code.js` (`dataVersion_` อ่านเลขรุ่นก่อนอ่านข้อมูล); ต่างจากเว็บจริง: `getBootData` เรียก `ensureDispenseFlowMigrated_` แบบ `getMasterData` และนับ `pcheckPending` จากชีต Orders; `freshData_` ใช้ `stockLitePart_(null)` / `patientsLitePart_(null)`; ตรวจว่าทุกจุดที่เปลี่ยนข้อมูลหลัก สต๊อก คนไข้ เรียก `invalidate*Cache_`
- [ ] **Step 4:** client: `init` และ `doLogin` ใช้ `bootData()` → `enterApp(res)`; `init` ยังแยก AUTH (logout) กับเน็ตล้ม (`reloadApp`) แบบเดิม; `enterApp` ตั้ง `session.user`, `state.pcheck.pending`, โหลด logo และ dashboard (admin) ไม่เรียก `loadPurchaseChecks`; `state.master.logoUrl` ไม่เก็บลง `valin_data`; `saveLocalData` เก็บ `{user, master: {v, data ไม่มี staff}, stock: {v, data}}`; เพราะ `staff` ไม่ถูกเก็บ `haveV('master')` ต้องคืน `''` เมื่อผู้ใช้เป็น admin และ `state.master` ไม่มี `staff` (admin จึงได้ข้อมูลหลักใหม่หลังโหลดหน้า) เพิ่มข้อนี้ในเทส local data ด้วย `session.user.level = 'admin'`; จุดที่อัปเดตสต๊อก / ข้อมูลหลักโดยไม่มี `v` (`refresh*`) ตั้ง `state.dataV.<name> = ''`
- [ ] **Step 5:** `port-call.test.js` ส่วน start-up เปลี่ยน stub เป็น `bootData: () => ({ then: ... })`, `enterApp`, `loadLocalData` โดยคงข้อคาดหวังเดิม
- [ ] **Step 6:** ALL ผ่าน; หน้านับ: เปิดเว็บ admin ได้ `getBootData`, `getDashboardData`; ครั้งที่สอง `getBootData` เล็กลง (kb); staff ได้ `getBootData` ครั้งเดียว
- [ ] **Step 7:** นับ flow เต็มซ้ำ เทียบกับตารางในเอกสารออกแบบ (4 / 6 / 2 / 1) บันทึกผลและขนาดคำตอบลงท้ายแผนนี้ และติ๊กส่วนที่ครอบคลุมในแผน port (ขั้น 4 ยกเว้น `getColumnRows_`, ขั้น 7 เฉพาะกันเขียนทับ)

## ผลนับในหน้าจำลองหลังทำ (2026-12-03)

| | ก่อน | หลัง | เป้า |
|---|---|---|---|
| ใบจัดยา → บันทึกการรักษา (จากหน้าใบจัดยา) | 10 | 4 | 4 |
| บวกชำระแยกจากหน้าบันทึกการรักษา | 15 | 6 | 6 |
| เปิดเว็บ admin / staff | 6 / ยังไม่ได้นับ | 2 / 1 | 2 / 1 |

- 4 ครั้ง: `listMedWithdrawals` 5.6kb, `saveMedWithdrawal` 8.9kb, `listPatientDeposits` 0.2kb, `saveRecord` 10.4kb (เปิดฟอร์มบันทึกไม่เรียก)
- อีก 2 ครั้ง: `listRecords` 28.7kb, `payRecord` 32.5kb (เปิดฟอร์มชำระไม่เรียก)
- เปิดฟอร์มแก้ไขจากรายการ: `listPatientDeposits`, `listOpenWithdrawals` (ไม่มี `getRecord`) บันทึกแก้ไข 1 ครั้ง 32.5kb
- เปิดเว็บ: `getBootData` 7.5kb + `getDashboardData` 2.3kb (admin) เมื่อเลขรุ่นตรง `getBootData` เหลือ 0.3kb (เรียกฟังก์ชันตรงโดยติดตั้ง cache จำลอง)
- คำตอบของการบันทึกใหญ่ขึ้นตามที่ระบุในความเสี่ยง (สูงสุด 32.5kb ข้อมูลตัวอย่าง) ยังไม่ได้วัดบนเว็บ test
