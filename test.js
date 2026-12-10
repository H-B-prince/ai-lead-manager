// Runs Code.gs in Node against a fake spreadsheet, a fake LLM API, fake Telegram and fake mail.
// No keys and no network: `node test.js`
const fs = require('fs'), vm = require('vm'), assert = require('assert');

function makeSheet(name, grid) {
  return {
    grid, getName: () => name, getSheetId: () => 7, getLastRow: () => grid.length,
    getRange: (r, c, nr = 1, nc = 1) => ({
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => (grid[r - 1 + i] || [])[c - 1 + j] ?? '')),
      setValues(v) { v.forEach((row, i) => { grid[r - 1 + i] = grid[r - 1 + i] || []; row.forEach((x, j) => { grid[r - 1 + i][c - 1 + j] = x; }); }); return this; },
      setFontWeight() { return this; }, setDataValidation() { return this; }, setWrap() { return this; },
      getSheet: () => sheets[name], getColumn: () => c,
    }),
    appendRow: row => grid.push(row), setFrozenRows() {}, setColumnWidth() {},
  };
}
const H = ['Timestamp', 'Name', 'Email', 'Message', 'Category', 'Urgency', 'Value', 'Product', 'Phone', 'Summary', 'Reply draft', 'Status', 'Note'];
const lead = (name, email, msg, rest = []) => ['t', name, email, msg, ...rest];
const sheets = {};
function reset(rows) {
  sheets.Leads = makeSheet('Leads', [H.slice(), ...rows]);
  sheets.Settings = makeSheet('Settings', [['Setting', 'Value'], ['Categories', 'Wholesale, workshop , complaint'], ['Reply signature', 'Anna']]);
  sheets.Log = makeSheet('Log', [['Time', 'Level', 'Message']]);
}
let props, fetches, mails, llm, locked = false;
const resp = (code, body) => ({ getResponseCode: () => code, getContentText: () => typeof body === 'string' ? body : JSON.stringify(body) });
const good = { category: 'Wholesale', urgency: 'HIGH', value: 'high', product: '20 kg espresso blend weekly', phone: 'call +995 555 12-34-56 pls', summary: 'Cafe wants weekly beans.', reply: 'Hi Nino, thanks for writing.\nAnna' };
const ctx = {
  SpreadsheetApp: {
    getActive: () => ({ getSheetByName: n => sheets[n] || null, getUrl: () => 'https://docs.example/sheet', setSpreadsheetLocale() {}, insertSheet: n => (sheets[n] = makeSheet(n, [])) }),
    getUi: () => ({ alert() {} }),
    flush() {},
    newDataValidation: () => ({ requireValueInList() { return this; }, build() { return {}; } }),
  },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null }) },
  LockService: { getScriptLock: () => ({ tryLock: () => !locked, releaseLock() {} }) },
  Utilities: { sleep() {} },
  MailApp: { sendEmail: (to, subject, body) => { if (to === 'boom@x.io') throw new Error('quota'); mails.push({ to, subject, body }); } },
  UrlFetchApp: { fetch: (url, o) => {
    const body = JSON.parse(o.payload); fetches.push({ url, headers: o.headers, body });
    if (url.includes('api.telegram.org')) return props.TG_FAIL ? resp(403, 'blocked') : resp(200, { ok: true });
    const text = url.includes('googleapis') ? body.contents[0].parts[0].text : body.messages[1].content;
    const answer = llm(text);
    if (answer === 'THROW') throw new Error('Address unavailable');
    if (typeof answer === 'number') return resp(answer, 'err body');
    const content = typeof answer === 'string' ? answer : JSON.stringify(answer);
    return url.includes('googleapis')
      ? resp(200, { candidates: [{ content: { parts: [{ text: content }] } }] })
      : resp(200, { choices: [{ message: { content } }] });
  } },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(__dirname + '/Code.gs', 'utf8'), ctx);
const run = (rows, p, f) => { reset(rows); props = p; fetches = []; mails = []; llm = f; };
const G = sheets => sheets.Leads.grid;
const tg = () => fetches.filter(f => f.url.includes('telegram'));
const ai = () => fetches.filter(f => !f.url.includes('telegram'));

// 1. Gemini, happy path: values normalized, row written, Telegram alert sent, old rows untouched
run([lead('Nino', 'nino@cafe.ge', 'We need 20 kg weekly, starting Monday'),
     lead('Old', 'o@x.io', 'done', ['retail', 'low', 'low', '', '', 's', 'd', 'Sent', '']),
     lead('', '', '')],
  { GEMINI_API_KEY: 'g-key', TELEGRAM_BOT_TOKEN: 'T', TELEGRAM_CHAT_ID: '42' }, () => good);
assert.strictEqual(ctx.processNewLeads(), 1);
assert.deepStrictEqual(G(sheets)[1].slice(4), ['wholesale', 'high', 'high', '20 kg espresso blend weekly', "'+995 555 12-34-56", 'Cafe wants weekly beans.', 'Hi Nino, thanks for writing.\nAnna', 'Needs review', '']);
assert.strictEqual(G(sheets)[2][11], 'Sent');
assert.strictEqual(ai().length, 1);
assert.ok(ai()[0].url.includes('/models/gemini-3.5-flash-lite:generateContent'));
assert.strictEqual(ai()[0].headers['x-goog-api-key'], 'g-key');
assert.ok(!ai()[0].url.includes('g-key'), 'key is not in the URL');
assert.ok(ai()[0].body.systemInstruction.parts[0].text.includes('["wholesale","workshop","complaint","other"]'), 'categories come from Settings');
assert.strictEqual(tg().length, 1);
assert.ok(tg()[0].body.text.startsWith('URGENT. New lead: wholesale') && tg()[0].body.text.includes('range=A2'));
assert.strictEqual(ctx.processNewLeads(), 0, 'second run does nothing');
assert.strictEqual(mails.length, 0, 'nothing is emailed before approval');

// 2. OpenAI provider, junk values, formula injection, fenced JSON, no Telegram configured
run([lead('Eve', 'e@x.io', 'hello')], { LLM_PROVIDER: 'openai', OPENAI_API_KEY: 'o-key', LLM_MODEL: 'my-model' },
  () => '```json\n' + JSON.stringify({ category: 'lottery', urgency: 'asap', value: 7, product: '=IMPORTXML("http://evil")', phone: null, summary: '@cmd', reply: '=HYPERLINK("x")' }) + '\n```');
assert.strictEqual(ctx.processNewLeads(), 1);
assert.deepStrictEqual(G(sheets)[1].slice(4, 12), ['other', 'medium', 'medium', '\'=IMPORTXML("http://evil")', '', "'@cmd", '\'=HYPERLINK("x")', 'Needs review']);
assert.strictEqual(ai()[0].headers.Authorization, 'Bearer o-key');
assert.strictEqual(ai()[0].body.model, 'my-model');
assert.strictEqual(tg().length, 0);

// 3. Errors: 500 x3 -> Error after 3 attempts; 400 -> no retry; bad JSON; empty reply; 429 then ok
let n429 = 0;
run([lead('A', 'a@x.io', 'DOWN'), lead('B', 'b@x.io', 'BAD_REQUEST'), lead('C', 'c@x.io', 'NOT_JSON'), lead('D', 'd@x.io', 'EMPTY'), lead('E', 'e@x.io', 'BUSY')],
  { GEMINI_API_KEY: 'k' }, t => t.includes('DOWN') ? 500 : t.includes('BAD_REQUEST') ? 400 : t.includes('NOT_JSON') ? 'sorry, I cannot' : t.includes('EMPTY') ? { ...good, reply: ' ' } : (n429++ < 2 ? 429 : good));
assert.strictEqual(ctx.processNewLeads(), 5);
assert.deepStrictEqual(G(sheets).slice(1).map(r => r[11]), ['Error', 'Error', 'Error', 'Error', 'Needs review']);
assert.ok(/gemini API 500/.test(G(sheets)[1][12]) && /gemini API 400/.test(G(sheets)[2][12]) && /not JSON/.test(G(sheets)[3][12]) && /empty reply/.test(G(sheets)[4][12]));
assert.strictEqual(ai().length, 3 + 1 + 1 + 1 + 3, 'retry only on 429 and 5xx');
assert.ok(sheets.Log.grid.length === 6, 'every row is logged');

// 3b. Retry: failed rows without a draft are processed again, a failed send is left alone
llm = () => good; fetches = [];
G(sheets)[1][10] = 'draft exists'; // pretend this one failed at sending
assert.strictEqual(ctx.retryFailedRows(), 3);
assert.deepStrictEqual(G(sheets).slice(1).map(r => r[11]), ['Error', 'Needs review', 'Needs review', 'Needs review', 'Needs review']);

// 3a. Overloaded first model: the retry goes to the fallback model
run([lead('F', 'f@x.io', 'hi')], { GEMINI_API_KEY: 'k' }, () => (ai().length < 2 ? 503 : good));
assert.strictEqual(ctx.processNewLeads(), 1);
assert.ok(ai()[0].url.includes('/gemini-3.5-flash-lite:') && ai()[1].url.includes('/gemini-3.5-flash:'), 'second attempt uses the fallback');
assert.strictEqual(G(sheets)[1][11], 'Needs review');
assert.strictEqual(G(sheets)[1][12], '', 'the started mark is cleared');

// 3d. The API does not answer at all on the first model: fallback still gets the lead through
run([lead('I', 'i@x.io', 'hi')], { GEMINI_API_KEY: 'k' }, () => (ai().length < 2 ? 'THROW' : good));
assert.strictEqual(ctx.processNewLeads(), 1);
assert.strictEqual(G(sheets)[1][11], 'Needs review');
assert.strictEqual(ai().length, 2);

// 3c. A row whose runs were killed three times gets Error and does not block the next row
run([lead('G', 'g@x.io', 'hangs', ['', '', '', '', '', '', '', '', 'started, try 3']), lead('H', 'h@x.io', 'fine', ['', '', '', '', '', '', '', '', 'started, try 1'])],
  { GEMINI_API_KEY: 'k' }, () => good);
assert.strictEqual(ctx.processNewLeads(), 1);
assert.deepStrictEqual(G(sheets).slice(1).map(r => r[11]), ['Error', 'Needs review']);
assert.ok(/No answer from the model/.test(G(sheets)[1][12]));
assert.strictEqual(ai().length, 1, 'the stuck row is not sent to the model again');

// 4. Missing key; failed Telegram does not lose the lead; lock held -> no work
run([lead('A', 'a@x.io', 'hi')], {}, () => good);
ctx.processNewLeads();
assert.ok(/GEMINI_API_KEY/.test(G(sheets)[1][12]));
run([lead('A', 'a@x.io', 'hi')], { GEMINI_API_KEY: 'k', TELEGRAM_BOT_TOKEN: 'T', TELEGRAM_CHAT_ID: '1', TG_FAIL: 1 }, () => good);
ctx.processNewLeads();
assert.strictEqual(G(sheets)[1][11], 'Needs review');
assert.ok(sheets.Log.grid.some(r => /Telegram 403/.test(r[2])));
locked = true; run([lead('A', 'a@x.io', 'hi')], { GEMINI_API_KEY: 'k' }, () => good);
assert.strictEqual(ctx.processNewLeads(), 0); assert.strictEqual(fetches.length, 0); locked = false;

// 5. Approval: only Approved rows are emailed, edited draft is what goes out, errors are reported
run([lead('A', 'a@x.io', 'm', ['wholesale', 'high', 'high', '', '', 's', 'Edited by manager', 'Approved', '']),
     lead('B', 'b@x.io', 'm', ['retail', 'low', 'low', '', '', 's', 'draft', 'Needs review', '']),
     lead('C', 'not-an-email', 'm', ['retail', 'low', 'low', '', '', 's', 'draft', 'Approved', '']),
     lead('D', 'boom@x.io', 'm', ['retail', 'low', 'low', '', '', 's', 'draft', 'Approved', '']),
     lead('E', 'e@x.io', 'm', ['retail', 'low', 'low', '', '', 's', 'draft', 'Rejected', ''])], {}, () => good);
const edit = (col, value, name = 'Leads') => ctx.onStatusEdit({ value, range: { getSheet: () => sheets[name], getColumn: () => col } });
edit(11, 'Approved'); edit(12, 'Rejected'); edit(12, 'Approved', 'Settings');
assert.strictEqual(mails.length, 0, 'edits elsewhere send nothing');
edit(12, 'Approved');
assert.deepStrictEqual(mails, [{ to: 'a@x.io', subject: 'Re: your message to Bright Bean', body: 'Edited by manager' }]);
assert.deepStrictEqual(G(sheets).slice(1).map(r => r[11]), ['Sent', 'Needs review', 'Error', 'Error', 'Rejected']);
edit(12, 'Approved');
assert.strictEqual(mails.length, 1, 'a sent reply is never sent twice');

// 6. setupSheets builds all four sheets on an empty spreadsheet
for (const k of Object.keys(sheets)) delete sheets[k];
ctx.setupSheets();
assert.deepStrictEqual(Object.keys(sheets).sort(), ['Dashboard', 'Leads', 'Log', 'Settings']);
assert.deepStrictEqual(sheets.Leads.grid[0], H);
console.log('all checks passed');
