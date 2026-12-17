// Runs the real server and page against an in-memory stand-in for Google.
import assert from 'node:assert';
import http from 'node:http';
import fs from 'node:fs';
import ExcelJS from 'exceljs';
Object.assign(process.env, { GOOGLE_CLIENT_ID: 'cid', SHEET_ID: 'sheet', MASTER_FOLDER_ID: 'master', SESSION_SECRET: 'x'.repeat(40), ADMIN_EMAILS: 'admin@t.org' });

const tabs = { Sheet1: [['S: No', 'Date', 'Facilatators name'], [1, '17.12.2026', 'Earlier', 'Cuddalore']] };
const drive = [], sessions = {};
let seq = 0, breakOnce = false;
const res = (b, h) => new Response(JSON.stringify(b), { headers: h });
const serial = v => {
  if (typeof v !== 'string') return v;
  if (v.startsWith("'")) return v.slice(1);
  if (/^\d{4}-\d\d-\d\d$/.test(v)) return Date.parse(v) / 86400000 + 25569;
  if (/^\d\d:\d\d$/.test(v)) return (+v.slice(0, 2) * 60 + +v.slice(3)) / 1440;
  return v;
};
globalThis.fetch = async (input, o = {}) => {
  const u = new URL(input), body = typeof o.body === 'string' ? JSON.parse(o.body) : null;
  if (u.pathname === '/token') return res({ access_token: 't', expires_in: 3600 });
  if (u.pathname === '/tokeninfo') return res({ aud: 'cid', iss: 'accounts.google.com', email_verified: 'true', exp: 2e9, email: u.searchParams.get('id_token') });
  if (u.host === 'sheets.googleapis.com') {
    const path = decodeURIComponent(u.pathname.split('/sheet')[1] || '');
    if (!path) return res({ sheets: Object.keys(tabs).map(title => ({ properties: { title } })) });
    if (path === ':batchUpdate') { tabs[body.requests[0].addSheet.properties.title] ||= []; return res({}); }
    const [, name, c1, r1, r2] = /values\/'?([^'!]+)'?!([A-Z])(\d*)(?::[A-Z](\d*))?/.exec(path);
    const t = tabs[name], col = c1.charCodeAt(0) - 65;
    if (path.endsWith(':append')) { t.push(body.values[0].map(serial)); return res({ updates: { updatedRange: `'${name}'!A${t.length}:L${t.length}` } }); }
    if (path.endsWith(':clear')) { t[r1 - 1] = []; return res({}); }
    if (o.method === 'PUT') { body.values.forEach((row, i) => { t[+r1 - 1 + i] ||= []; row.forEach((v, j) => t[+r1 - 1 + i][col + j] = serial(v)); }); return res({}); }
    return res({ values: t.slice((+r1 || 1) - 1, +r2 || undefined).map(r => [...r]) });
  }
  if (u.pathname.startsWith('/upload/')) { const id = 's' + ++seq; sessions[id] = { meta: body, size: +o.headers['x-upload-content-length'], got: 0 }; return res({}, { location: 'https://www.googleapis.com/session/' + id }); }
  const id = u.pathname.split('/files/')[1];
  if (id) { const f = drive.find(f => f.id === id); if (o.method === 'PATCH') f.trashed = true; return res(f || {}); }
  if (o.method === 'POST') { const f = { id: 'f' + ++seq, ...body }; drive.push(f); return res(f); }
  const q = u.searchParams.get('q');
  const parent = /'([^']+)' in parents/.exec(q)[1], name = /name = '([^']+)'/.exec(q)?.[1], key = /value='([^']+)'/.exec(q)?.[1];
  return res({ files: drive.filter(f => !f.trashed && f.parents[0] === parent && (!name || f.name === name) && (!key || f.appProperties?.uploadKey === key)) });
};

const { handle, ist } = await import('../lib/app.mjs');
async function call(path, { body, cookie } = {}) {
  const r = await handle(new Request('https://app.test/api/' + path, { method: body ? 'POST' : 'GET', body: body && JSON.stringify(body),
    headers: { ...(cookie && { cookie }), ...(body && { origin: 'https://app.test', 'content-type': 'application/json' }) } }));
  return { status: r.status, res: r, data: r.headers.get('content-type').includes('json') ? await r.json() : null };
}
const login = async email => (await call('login', { body: { credential: email } })).res.headers.get('set-cookie')?.split(';')[0];
const finish = url => { const s = sessions[url.split('/').pop()]; const f = { id: 'f' + ++seq, ...s.meta }; drive.push(f); return f.id; };

await call('login', { body: { credential: 'nobody@t.org' } }).then(r => assert.equal(r.status, 403));
for (let i = 1; i <= 40; i++) tabs.Users.push([`f${i}@t.org`, `Facilitator ${i}`, 'facilitator', 'yes']);
const admin = await login('admin@t.org'), one = await login('f1@t.org'), two = await login('f2@t.org');
assert.equal((await call('me')).status, 401);

// uploads: first time, repeat, same day, another facilitator
const meta = { name: 'a.mp4', size: 500e6, type: 'video/mp4', lastModified: 1 };
const u1 = await call('upload', { cookie: one, body: meta });
const file1 = finish(u1.data.url);
assert.equal((await call('upload', { cookie: one, body: meta })).data.fileId, file1);
finish((await call('upload', { cookie: one, body: { ...meta, name: 'b.jpg', type: 'image/jpeg' } })).data.url);
await call('upload', { cookie: two, body: meta });
const folders = () => drive.filter(f => f.mimeType && !f.trashed).map(f => f.name);
assert.deepEqual(folders(), ['Facilitator 1', ist().date, 'Facilitator 2', ist().date]);
assert.equal((await call('upload', { cookie: one, body: { ...meta, name: 'x.exe', type: 'application/x-msdownload' } })).status, 400);
// a new day makes a new date folder
const RealDate = Date;
globalThis.Date = class extends RealDate { constructor(...a) { super(...(a.length ? a : [RealDate.now() + 86400000])); } };
await call('upload', { cookie: one, body: { ...meta, name: 'c.pdf', type: 'application/pdf' } });
assert.equal(folders().length, 5);
globalThis.Date = RealDate;

// submissions
const form = { id: 'submission-1', date: ist().date, district: 'Madurai', start: '09:00', end: '11:00', count: '20', remarks: '=HYPERLINK("x")', fileIds: [file1] };
assert.equal((await call('submit', { cookie: two, body: form })).status, 403);   // someone else's file
assert.equal((await call('submit', { cookie: one, body: form })).data.serial, 2);
assert.equal((await call('submit', { cookie: one, body: form })).data.serial, 2); // retry
assert.equal((await call('submit', { cookie: one, body: { ...form, id: 'submission-2' } })).status, 409);
assert.equal((await call('submit', { cookie: two, body: { ...form, id: 'submission-3', fileIds: [], end: '08:00' } })).status, 400);
assert.equal(tabs.Sheet1.length, 3);
assert.match(tabs.Sheet1[2][7], /Folder: https:\/\/drive[\s\S]+Video_/);
// simultaneous
const many = await Promise.all(Array.from({ length: 40 }, async (_, i) => {
  const cookie = await login(`f${i + 1}@t.org`);
  return call('submit', { cookie, body: { ...form, id: 'parallel-' + i, start: '13:00', end: '14:00', fileIds: [] } });
}));
assert.equal(new Set(many.map(r => r.data.serial)).size, 40);

// access control and export
assert.equal((await call('records', { cookie: two })).data.rows.every(r => r.name === 'Facilitator 2'), true);
assert.equal((await call('records', { cookie: admin })).data.rows.length, 42);
assert.equal((await call('records?name=Facilitator+1&district=Madurai', { cookie: admin })).data.rows.length > 0, true);
assert.equal((await call('export', { cookie: one })).status, 403);
const book = new ExcelJS.Workbook();
await book.xlsx.load(Buffer.from(await (await call('export', { cookie: admin })).res.arrayBuffer()));
assert.equal(book.worksheets[0].rowCount, 43);
assert.equal((await call('records', { cookie: one.slice(0, -2) + 'zz' })).status, 401);
console.log('server: all checks passed');

// browser: phone-sized page, a large video, a dropped connection
const { chromium } = (await import('node:module')).createRequire(process.env.GLOBAL_MODULES + '/')('playwright');
const server = http.createServer((req, out) => {
  const p = req.url === '/' ? '/index.html' : req.url;
  out.setHeader('content-type', p.endsWith('.js') ? 'text/javascript' : p.endsWith('.css') ? 'text/css' : 'text/html');
  out.end(fs.readFileSync(new URL('../public' + p, import.meta.url)));
}).listen(0);
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 390, height: 844 }, serviceWorkers: 'block' });
let cookie = await login('f3@t.org'); const errors = []; page.on('pageerror', e => errors.push(e.message));
await page.route('**/api/**', async route => {
  const r = route.request(), u = new URL(r.url());
  const out = await call(u.pathname.slice(5) + u.search, { cookie, body: r.postData() ? JSON.parse(r.postData()) : undefined });
  route.fulfill({ status: out.status, json: out.data });
});
const cors = { 'access-control-allow-origin': '*', 'access-control-allow-headers': '*', 'access-control-allow-methods': 'PUT', 'access-control-expose-headers': 'Range' };
let drops = 0;
await page.route('https://www.googleapis.com/session/**', async route => {
  const r = route.request();
  if (r.method() === 'OPTIONS') return route.fulfill({ status: 204, headers: cors });
  const s = sessions[r.url().split('/').pop()], range = r.headers()['content-range'];
  const m = /bytes (\d+)-(\d+)/.exec(range);
  if (m && +m[1] > 0 && !drops++) return route.abort();
  if (m) s.got = +m[2] + 1;
  if (s.got >= s.size) return route.fulfill({ json: { id: finish(r.url()) }, headers: cors });
  route.fulfill({ status: 308, headers: { ...cors, ...(s.got && { Range: `bytes=0-${s.got - 1}` }) } });
});
await page.goto(`http://localhost:${server.address().port}/`);
await page.waitForSelector('#app:not([hidden])');
await page.click('#submit');
assert.match(await page.textContent('#message'), /district/);
await page.selectOption('#district', 'Salem'); await page.fill('#start', '15:00'); await page.fill('#end', '16:00'); await page.fill('#count', '12');
fs.writeFileSync('/tmp/big-test-video.mp4', Buffer.alloc(5 * 1024 * 1024));
await page.setInputFiles('#files', '/tmp/big-test-video.mp4');
await page.click('#submit');
await page.waitForSelector('#message.success', { timeout: 30000 });
assert.equal(drops > 0, true);
assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true);
await page.click('#load'); await page.waitForSelector('article');
assert.deepEqual(errors, []);
await page.screenshot({ path: '/home/claude/app-mobile.png', fullPage: true });
await browser.close(); server.close();
console.log('browser: validation, 5 MB chunked upload with a dropped connection, and layout passed');
