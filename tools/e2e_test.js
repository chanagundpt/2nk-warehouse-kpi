// usage: node tools/e2e_test.js "$PWD" <output dir> <data.json>   (needs Playwright + Chromium)
//
// End-to-end test: the real apps-script/Code.gs runs in Node against a mock spreadsheet; docs/index.html runs
// in Chromium, and its requests to the web app URL are answered by Code.gs doPost().
// <data.json> is a copy of the page data (admin menu › ดาวน์โหลดข้อมูลสำรอง). It is not kept in this repository.
const fs = require('fs'), path = require('path'), vm = require('vm'), crypto = require('crypto'), http = require('http');
const { chromium } = require('playwright');
const ROOT = process.argv[2], OUT = process.argv[3], DATA = process.argv[4];
if (!ROOT || !OUT || !DATA) { console.error('usage: node tools/e2e_test.js <repo> <outdir> <data.json>'); process.exit(2); }

/* ---------- Apps Script mocks ---------- */
function makeSheet(name) {
  const cells = [];
  const get = (r, c) => (cells[r] && cells[r][c] !== undefined) ? cells[r][c] : '';
  const set = (r, c, v) => { (cells[r] = cells[r] || [])[c] = v; };
  const sh = {
    name, cells, hidden: false,
    getLastRow() { let l = 0; cells.forEach((row, r) => { if (row && row.some(v => v !== '' && v !== undefined)) l = r; }); return l; },
    getRange(r, c, nr = 1, nc = 1) {
      const o = {
        getValue: () => get(r, c),
        getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => get(r + i, c + j))),
        setValue: v => { set(r, c, v); return o; },
        setValues: vs => { if (vs.length !== nr || vs[0].length !== nc) throw new Error('range size mismatch ' + name); vs.forEach((row, i) => row.forEach((v, j) => set(r + i, c + j, v))); return o; },
        clearContent: () => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) set(r + i, c + j, ''); return o; },
        setNumberFormat: () => o, setFontWeight: () => o,
      };
      return o;
    },
    hideSheet() { sh.hidden = true; }, setFrozenRows() {}, clearContents() { cells.length = 0; },
    appendRow(row) { const r = sh.getLastRow() + 1; row.forEach((v, j) => set(r, j + 1, v)); },
  };
  return sh;
}
const sheets = {};
const ss = { getId: () => 'SHEET1', getUrl: () => 'https://docs.google.com/spreadsheets/d/SHEET1', getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = makeSheet(n)) };
const props = {}, cache = {};
const signed = b => Array.from(b).map(x => (x > 127 ? x - 256 : x));
const buf = x => Buffer.isBuffer(x) ? x : typeof x === 'string' ? Buffer.from(x, 'utf8') : Buffer.from(x.map(v => v & 255));
const ctx = {
  console: { log: () => {}, warn: console.warn, error: console.error },
  SpreadsheetApp: { getActiveSpreadsheet: () => ss, openById: () => ss },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; } }) },
  CacheService: { getScriptCache: () => ({ get: k => (k in cache ? cache[k] : null), put: (k, v) => { cache[k] = String(v); }, remove: k => { delete cache[k]; } }) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
  ContentService: { MimeType: { JSON: 'json' }, createTextOutput: s => { const o = { getContent: () => s, setMimeType: () => o }; return o; } },
  HtmlService: { createHtmlOutput: h => { const o = { html: h, setTitle: () => o }; return o; } },
  Utilities: {
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeHmacSha256Signature: (v, k) => signed(crypto.createHmac('sha256', buf(k)).update(buf(v)).digest()),
    computeDigest: (alg, v) => signed(crypto.createHash('sha256').update(buf(v)).digest()),
    base64EncodeWebSafe: b => buf(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
    base64DecodeWebSafe: s => signed(Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64')),
    newBlob: x => ({ getBytes: () => signed(buf(x)), getDataAsString: () => buf(x).toString('utf8') }),
    getUuid: () => crypto.randomUUID(),
    sleep: () => {},
  },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(ROOT, 'apps-script', 'Code.gs'), 'utf8'), ctx);
const gs = (fn, ...a) => vm.runInContext(fn, ctx)(...a);
const api = req => JSON.parse(gs('doPost', { postData: { contents: JSON.stringify(req) } }).getContent());

/* ---------- checks ---------- */
let fails = 0;
const log = (...a) => console.log(...a);
function check(label, ok, extra) { if (!ok) fails++; log((ok ? 'PASS ' : 'FAIL ') + label + (extra !== undefined ? '  → ' + (typeof extra === 'string' ? extra : JSON.stringify(extra)) : '')); }

(async () => {
  const html = fs.readFileSync(path.join(ROOT, 'docs', 'index.html'), 'utf8');
  const API = /var API = window\.__KPI_API \|\| '([^']+)'/.exec(html)[1];
  const DATA_JSON = fs.readFileSync(DATA, 'utf8');

  check('public page holds no data', /<script type="application\/json" id="jd-data"><\/script>/.test(html) && !html.includes(DATA_JSON.slice(0, 200)));

  // server: setup + status
  const st0 = api({ action: 'status' });
  check('status before setup: needsSetup', st0.needsSetup === true && st0.hasData === false, st0);
  const setupMsg = gs('setup');
  const CODE = /SETUP CODE: (\w+)/.exec(setupMsg)[1];
  check('setup prints a code', CODE.length === 10);
  check('no data without login', api({ action: 'getData' }).error === 'auth');
  check('doGet only links to the page', !/json|version/i.test(gs('doGet').html));

  // static server for docs/ (http origin like GitHub Pages)
  const srv = http.createServer((q, r) => { r.setHeader('content-type', 'text/html; charset=utf-8'); r.end(html); }).listen(0);
  const PAGE = 'http://127.0.0.1:' + srv.address().port + '/2nk-warehouse-kpi/';
  const b = await chromium.launch(); const errs = [];
  async function open(w = 1440, h = 900) {
    const c = await b.newContext({ reducedMotion: 'reduce', viewport: { width: w, height: h } });
    const p = await c.newPage();
    p.on('pageerror', e => errs.push(e.message));
    p.on('dialog', d => d.accept());
    await p.route(API + '*', async route => {
      let body; try { body = api(JSON.parse(route.request().postData() || '{}')); } catch (e) { console.log('GAS ERROR', e.stack.split('\n').slice(0, 3).join(' | ')); body = { error: 'server_error' }; }
      await route.fulfill({ status: 200, contentType: 'application/json', headers: { 'access-control-allow-origin': '*' }, body: JSON.stringify(body) });
    });
    await p.goto(PAGE + '#kpi-data'); await p.waitForTimeout(300);
    return { c, p };
  }
  const gateText = p => p.evaluate(() => { const g = document.getElementById('gate'); return g.hidden ? '(hidden)' : g.innerText.replace(/\s+/g, ' ').slice(0, 140); });
  const notice = p => p.evaluate(() => { const n = document.querySelector('.notice'); return n && !n.hidden ? n.className.replace('notice ', '') + ' | ' + n.innerText.replace(/\s+/g, ' ').slice(0, 120) : '(none)'; });
  async function login(p, u, pw) { await p.fill('#g-login [name=username]', u); await p.fill('#g-login [name=password]', pw); await p.click('#g-login button[type=submit]'); await p.waitForTimeout(400); }
  async function edit(p, cell, v) { await p.click(`td[data-ed="${cell}"]`); await p.click('[data-pact=edit]'); await p.fill(`td[data-ed="${cell}"] input`, v); await p.press(`td[data-ed="${cell}"] input`, 'Enter'); await p.click('[data-cf=ok]'); await p.waitForTimeout(500); }
  const tokenOf = p => p.evaluate(() => localStorage.getItem('kpi-token'));

  // 1. first visit shows the admin setup form
  const A = await open();
  check('first visit shows setup form', (await gateText(A.p)).includes('สร้างบัญชีผู้ดูแล'), await gateText(A.p));
  await A.p.screenshot({ path: OUT + '/1-setup.png' });
  await A.p.fill('#g-setup [name=code]', 'WRONGCODE1'); await A.p.fill('#g-setup [name=name]', 'Owner'); await A.p.fill('#g-setup [name=username]', 'owner');
  await A.p.fill('#g-setup [name=password]', 'owner-pass-1'); await A.p.fill('#g-setup [name=password2]', 'owner-pass-1');
  await A.p.click('#g-setup button[type=submit]'); await A.p.waitForTimeout(300);
  check('wrong setup code refused', (await A.p.innerText('#g-err')).includes('รหัสตั้งค่าไม่ถูกต้อง'));
  await A.p.fill('#g-setup [name=code]', CODE.toLowerCase());
  await A.p.click('#g-setup button[type=submit]'); await A.p.waitForTimeout(400);
  check('admin created → import screen (sheet empty)', (await gateText(A.p)).includes('ยังไม่มีข้อมูลใน Google Sheet'), await gateText(A.p));
  check('setup code is single-use', api({ action: 'bootstrap', code: CODE, username: 'evil', password: 'xxxxxxxx1' }).error === 'bad_code');
  const urow = sheets._users.cells[2];
  check('password stored hashed only', urow[1] === 'owner' && urow[3] === 'admin' && String(urow[5]).startsWith('h1$') && !JSON.stringify(sheets._users.cells).includes('owner-pass-1'));

  // 2. import data
  await A.p.fill('#g-paste', DATA_JSON);
  await A.p.click('#g-import-go'); await A.p.waitForTimeout(900);
  check('import saved v1 and app opened', sheets._data.cells[1][2] === 1 && (await gateText(A.p)) === '(hidden)' && (await A.p.$('td[data-ed="raw:prep.v.4"]')) !== null);
  check('readable tabs written', !!sheets['ข้อมูลดิบ 2026'] && !!sheets['น้ำหนัก 2026']);
  await A.p.screenshot({ path: OUT + '/2-app-admin.png' });

  // 3. admin adds an editor and a viewer through the UI
  await A.p.click('#app .acct'); await A.p.waitForTimeout(100);
  check('account menu (admin) has user management', (await A.p.innerText('#acct-menu')).includes('จัดการผู้ใช้งาน'));
  await A.p.screenshot({ path: OUT + '/2b-menu.png' });
  await A.p.click('[data-m=users]'); await A.p.waitForTimeout(300);
  async function addUser(name, u, role) {
    await A.p.fill('#am-add [name=name]', name); await A.p.fill('#am-add [name=username]', u); await A.p.selectOption('#am-add [name=role]', role);
    const pw = await A.p.inputValue('#am-add [name=password]');
    await A.p.click('#am-add button[type=submit]'); await A.p.waitForTimeout(300);
    return pw;
  }
  const edPw = await addUser('Staff One', 'staff1', 'editor');
  const vwPw = await addUser('Viewer One', 'view1', 'viewer');
  check('users listed', (await A.p.innerText('#am-list')).includes('staff1') && (await A.p.innerText('#am-list')).includes('view1'));
  check('hand-over box shows link + password', (await A.p.innerText('#am-give')).includes(vwPw));
  check('duplicate username refused', api({ action: 'addUser', token: await tokenOf(A.p), username: 'staff1', role: 'viewer', password: 'abcdefgh' }).error === 'exists');
  await A.p.screenshot({ path: OUT + '/3-users.png' });
  await A.p.click('.am-x'); await A.p.click('#app [data-users]'); await A.p.waitForTimeout(300);
  check('sidebar “ผู้ใช้งาน” opens user management', (await A.p.innerText('#am-list')).includes('view1'));
  await A.p.screenshot({ path: OUT + '/3c-sidebar-users.png' });
  const M = await open(390, 820);
  await login(M.p, 'owner', 'owner-pass-1');
  await M.p.screenshot({ path: OUT + '/3a-mobile-app.png' });
  await M.p.click('#app .acct'); await M.p.click('[data-m=users]'); await M.p.waitForTimeout(300);
  await M.p.screenshot({ path: OUT + '/3b-users-mobile.png' });
  const wide = await M.p.evaluate(() => [...document.querySelectorAll('.am-card, .am-card *')].filter(e => e.getBoundingClientRect().right > innerWidth + 0.5).slice(0, 5).map(e => e.tagName + '.' + e.className + ' →' + Math.round(e.getBoundingClientRect().right)));
  check('mobile: no horizontal scroll in user dialog', !wide.length, wide);
  await M.c.close();
  await A.p.click('.am-x');

  // 4. viewer: read only
  const V = await open();
  check('signed-out visitor sees login, not data', (await gateText(V.p)).includes('เข้าสู่ระบบ') && !(await V.p.$('td[data-ed]')));
  await V.p.screenshot({ path: OUT + '/4a-login.png' });
  await login(V.p, 'view1', 'wrong-password');
  check('wrong password refused', (await V.p.innerText('#g-err')).includes('ไม่ถูกต้อง'));
  await login(V.p, 'view1', vwPw);
  await V.p.click('td[data-ed="raw:prep.v.4"]'); await V.p.waitForTimeout(100);
  check('viewer has no “ผู้ใช้งาน” in sidebar', !(await V.p.$('#app [data-users]')));
  check('viewer sees read-only popover', (await V.p.innerText('.edpop')).includes('ดูอย่างเดียว'));
  const vTok = await tokenOf(V.p);
  check('viewer save refused by server', api({ action: 'saveData', token: vTok, json: DATA_JSON, baseVersion: 1 }).error === 'not_writer');
  check('viewer cannot list users', api({ action: 'listUsers', token: vTok }).error === 'forbidden');
  check('tampered token refused', api({ action: 'getData', token: vTok.slice(0, 5) + (vTok[5] === 'A' ? 'B' : 'A') + vTok.slice(6) }).error === 'auth');

  // 5. editor saves; admin's stale save gets a conflict and reloads
  const E = await open();
  await login(E.p, 'staff1', edPw);
  await edit(E.p, 'raw:prep.v.4', '0.85');
  check('editor save ok', (await notice(E.p)).startsWith('n-ok') && sheets._data.cells[1][2] === 2, await notice(E.p));
  const lastLog = sheets._log.cells[sheets._log.getLastRow()];
  check('log names the editor', String(lastLog[2]).includes('Staff One (staff1)'), lastLog.slice(2));
  await edit(A.p, 'raw:orders.v.4', '7');
  check('admin stale save → conflict', (await notice(A.p)).includes('มีคนบันทึกก่อนคุณ'), await notice(A.p));
  check('admin page reloaded editor value', (await A.p.innerText('td[data-ed="raw:prep.v.4"]')).includes('0.85'));
  await edit(A.p, 'raw:orders.v.4', '7');
  check('admin retry ok (v3)', sheets._data.cells[1][2] === 3, await notice(A.p));

  // 6. admin disables the editor → editor's next save asks to log in again
  await A.p.click('#app .acct'); await A.p.click('[data-m=users]'); await A.p.waitForTimeout(300);
  await A.p.click('tr[data-user="staff1"] [data-u=toggle]'); await A.p.waitForTimeout(300);
  check('editor disabled', (await A.p.innerText('tr[data-user="staff1"]')).includes('ปิดอยู่'));
  await edit(E.p, 'raw:po.v.4', '1');
  check('disabled editor: save refused, login shown', (await gateText(E.p)).includes('เข้าสู่ระบบอีกครั้ง'), await gateText(E.p));
  await E.p.screenshot({ path: OUT + '/6-relogin.png' });
  await login(E.p, 'staff1', edPw);
  check('disabled account cannot log in', (await E.p.innerText('#g-err')).includes('ปิดอยู่'));
  await A.p.click('tr[data-user="staff1"] [data-u=toggle]'); await A.p.waitForTimeout(300);
  await login(E.p, 'staff1', edPw);
  check('re-enabled editor back in, page kept', (await gateText(E.p)) === '(hidden)');
  await E.p.click('.notice [data-nact=retry]').catch(e => log('  (no retry button: ' + e.message.split('\n')[0] + ')')); await E.p.waitForTimeout(500);
  // the admin saved v3 after this page loaded v2, so the retry is a conflict and the page reloads v3
  check('retry after re-login reaches the server (stale → conflict)', (await notice(E.p)).includes('มีคนบันทึกก่อนคุณ'), await notice(E.p));
  await edit(E.p, 'raw:po.v.4', '1');
  check('editor saves again after re-login (v4)', sheets._data.cells[1][2] === 4, await notice(E.p));

  // 7. protections
  const aTok = await tokenOf(A.p);
  check('admin cannot demote self', api({ action: 'updateUser', token: aTok, username: 'owner', role: 'editor' }).error === 'self_admin');
  for (let i = 0; i < 5; i++) api({ action: 'login', username: 'view1', password: 'nope' + i });
  check('5 wrong passwords lock the name', api({ action: 'login', username: 'view1', password: vwPw }).error === 'locked');
  await A.p.click('tr[data-user="view1"] [data-u=reset]'); await A.p.waitForTimeout(300);
  const newPw = /รหัสผ่าน: (\S+)/.exec(await A.p.innerText('#am-give'))[1];
  check('admin reset unlocks + new password works', !!api({ action: 'login', username: 'view1', password: newPw }).token);
  check('old viewer session ended by reset', api({ action: 'getData', token: vTok }).error === 'auth');
  await A.p.click('.am-x');

  // 8. change own password
  await A.p.click('#app .acct'); await A.p.click('[data-m=pw]');
  await A.p.fill('#am-pw [name=old]', 'owner-pass-1'); await A.p.fill('#am-pw [name=n1]', 'owner-pass-2'); await A.p.fill('#am-pw [name=n2]', 'owner-pass-2');
  await A.p.click('#am-pw button[type=submit]'); await A.p.waitForTimeout(300);
  check('password changed', (await A.p.innerText('.am-msg')).includes('เปลี่ยนรหัสผ่านแล้ว'));
  check('new password logs in', !!api({ action: 'login', username: 'owner', password: 'owner-pass-2' }).token);
  await A.p.click('.am-x');
  await A.p.reload(); await A.p.waitForTimeout(500);
  await edit(A.p, 'raw:ira.v.4', '99');
  check('page keeps working with the new token (v5)', sheets._data.cells[1][2] === 5, await notice(A.p));

  // 9. reload stays signed in; logout clears it
  await A.p.reload(); await A.p.waitForTimeout(500);
  check('reload stays signed in', (await gateText(A.p)) === '(hidden)' && (await A.p.innerText('td[data-ed="raw:ira.v.4"]')).includes('99'));
  await A.p.click('#app .acct'); await A.p.click('[data-m=out]'); await A.p.waitForTimeout(500);
  check('logout shows login', (await gateText(A.p)).includes('เข้าสู่ระบบ'));

  const d = api({ action: 'getData', token: api({ action: 'login', username: 'owner', password: 'owner-pass-2' }).token });
  JSON.parse(d.json);
  check('stored JSON round-trips', d.version === 5, 'length ' + d.json.length + ', rows ' + (sheets._data.getLastRow() - 4));

  log('errs', errs); if (errs.length) fails++;
  await b.close(); srv.close();
  log(fails ? fails + ' FAILED' : 'ALL PASSED');
  process.exit(fails ? 1 : 0);
})();
