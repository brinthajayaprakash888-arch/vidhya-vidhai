import crypto from 'node:crypto';
import ExcelJS from 'exceljs';
import * as g from './google.mjs';

export const DISTRICTS = ['Ariyalur','Chengalpattu','Chennai','Coimbatore','Cuddalore','Dharmapuri','Dindigul','Erode','Kallakurichi','Kancheepuram','Kanniyakumari','Karur','Krishnagiri','Madurai','Mayiladuthurai','Nagapattinam','Namakkal','Nilgiris','Perambalur','Pudukkottai','Ramanathapuram','Ranipet','Salem','Sivaganga','Tenkasi','Thanjavur','Theni','Thoothukudi','Tiruchirappalli','Tirunelveli','Tirupathur','Tiruppur','Tiruvallur','Tiruvannamalai','Tiruvarur','Vellore','Viluppuram','Virudhunagar'];
const HEADERS = ['S: No','Date','Facilatators name','District','Start time','End time','No of voice record','Drive link','Remarks','Submission ID','Facilitator email','Submitted at (IST)'];
const MAX_FILE = 2 * 1024 ** 3;

const tab = () => `'${process.env.SHEET_TAB || 'Sheet1'}'`;
const fail = (status, message) => Object.assign(new Error(message), { status });
const json = (data, status = 200, headers = {}) => new Response(JSON.stringify(data), { status, headers: { 'content-type': 'application/json', 'cache-control': 'no-store', ...headers } });

export function ist(date = new Date()) {
  const s = new Date(date.getTime() + 330 * 60000).toISOString();
  return { date: s.slice(0, 10), time: s.slice(11, 19) };
}

// ---------- accounts ----------
let ready = false, users = { at: 0, rows: [] };

async function prepare() {
  if (ready) return;
  const existing = await g.tabs();
  if (!existing.includes('Users')) {
    await g.addTab('Users').catch(async e => { if (!(await g.tabs()).includes('Users')) throw e; });
    await g.write('Users!A1:E1', [['Email', 'Full name', 'Role (facilitator or admin)', 'Active (yes or no)', 'Drive folder ID']]);
  }
  const head = (await g.read(`${tab()}!A1:L1`))[0] || [];
  if (HEADERS.some((h, i) => !head[i])) await g.write(`${tab()}!A1:L1`, [HEADERS.map((h, i) => head[i] || h)]);
  ready = true;
}

async function findUser(email, fresh = false) {
  if (fresh || Date.now() - users.at > 60000) users = { at: Date.now(), rows: await g.read('Users!A2:E500') };
  const i = users.rows.findIndex(r => String(r[0] || '').trim().toLowerCase() === email);
  const admins = (process.env.ADMIN_EMAILS || '').toLowerCase().split(',').map(s => s.trim());
  const r = users.rows[i] || [];
  if (i >= 0 && String(r[3] || 'yes').trim().toLowerCase() === 'no') return null;
  if (i < 0 && !admins.includes(email)) return null;
  const admin = admins.includes(email) || String(r[2] || '').trim().toLowerCase() === 'admin';
  return { email, name: String(r[1] || email).trim().replace(/\s+/g, ' '), admin, row: i < 0 ? 0 : i + 2, folderId: r[4] || '' };
}

const sign = text => crypto.createHmac('sha256', process.env.SESSION_SECRET).update(text).digest('base64url');
const makeCookie = (value, age) => `session=${value}; Path=/; HttpOnly; Secure; SameSite=Strict; Max-Age=${age}`;

async function currentUser(request) {
  const value = /(?:^|;\s*)session=([^;]+)/.exec(request.headers.get('cookie') || '')?.[1] || '';
  const [payload, mac = ''] = value.split('.');
  const good = payload && mac.length === sign(payload).length && crypto.timingSafeEqual(Buffer.from(mac), Buffer.from(sign(payload)));
  if (!good) throw fail(401, 'Please sign in.');
  const { email, exp } = JSON.parse(Buffer.from(payload, 'base64url'));
  if (exp < Date.now()) throw fail(401, 'Please sign in again.');
  const user = await findUser(email);
  if (!user) throw fail(403, 'This account is not active. Ask your administrator.');
  return user;
}

async function login(body) {
  const res = await fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(body.credential || ''));
  const t = res.ok ? await res.json() : {};
  if (t.aud !== process.env.GOOGLE_CLIENT_ID || !['accounts.google.com', 'https://accounts.google.com'].includes(t.iss) ||
      String(t.email_verified) !== 'true' || Number(t.exp) * 1000 < Date.now()) throw fail(401, 'Google sign-in failed. Please try again.');
  const email = t.email.toLowerCase();
  if (!await findUser(email, true)) throw fail(403, `${email} is not registered. Ask your administrator to add it.`);
  const payload = Buffer.from(JSON.stringify({ email, exp: Date.now() + 30 * 86400000 })).toString('base64url');
  return json({ ok: true }, 200, { 'set-cookie': makeCookie(`${payload}.${sign(payload)}`, 30 * 86400) });
}

// ---------- files ----------
async function facilitatorFolder(user) {
  if (user.folderId) return user.folderId;
  const id = await g.folder(process.env.MASTER_FOLDER_ID, user.name);
  if (user.row) await g.write(`Users!E${user.row}`, [[id]]);
  users.at = 0;
  return id;
}

async function startUpload(user, body, origin) {
  const size = Number(body.size), name = String(body.name || '').slice(0, 200), type = String(body.type || 'application/octet-stream');
  if (!name || !(size > 0) || size > MAX_FILE) throw fail(400, 'Each file must be between 1 byte and 2 GB.');
  const ext = (/\.([a-z0-9]{1,8})$/i.exec(name)?.[1] || '').toLowerCase();
  const kind = type.startsWith('image/') ? 'Photo' : type.startsWith('video/') ? 'Video' : type.startsWith('audio/') ? 'Audio'
    : ['pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'txt', 'csv'].includes(ext) ? 'Report' : null;
  if (!kind) throw fail(400, `${name}: only photos, videos, audio and documents can be uploaded.`);
  const now = ist();
  const parent = await g.folder(await facilitatorFolder(user), now.date);
  const uploadKey = crypto.createHash('sha256').update([user.email, name, size, body.lastModified].join('|')).digest('hex').slice(0, 40);
  const [same] = await g.list(`'${g.quote(parent)}' in parents and appProperties has { key='uploadKey' and value='${uploadKey}' }`);
  if (same) return json({ fileId: same.id });
  const newName = `${kind}_${now.date}_${now.time.replace(/:/g, '-')}_${crypto.randomBytes(3).toString('hex')}${ext ? '.' + ext : ''}`;
  // appProperties values are limited in length, so the owner is stored as a hash.
  const url = await g.uploadSession({ name: newName, parents: [parent], appProperties: { uploadKey, owner: owner(user), folder: parent } }, type, size, origin);
  return json({ url });
}
const owner = user => crypto.createHash('sha256').update(user.email).digest('hex').slice(0, 40);

// ---------- records ----------
const toDate = v => typeof v === 'number' ? new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10)
  : String(v || '').replace(/^(\d\d)\.(\d\d)\.(\d{4})$/, '$3-$2-$1');
const toTime = v => typeof v === 'number' ? new Date(Math.round(v * 1440) * 60000).toISOString().slice(11, 16) : String(v || '');
const text = v => /^[=+\-@']/.test(v) ? "'" + v : v;   // never let typed text run as a formula

async function allRecords() {
  return (await g.read(`${tab()}!A2:L`)).map((r, i) => ({
    row: i + 2, serial: r[0], date: toDate(r[1]), name: r[2] || '', district: r[3] || '', start: toTime(r[4]), end: toTime(r[5]),
    count: r[6] ?? '', links: r[7] || '', remarks: r[8] || '', id: r[9] || '', email: r[10] || '', submitted: r[11] || ''
  })).filter(r => r.name);
}

async function submit(user, b) {
  const t = v => String(v ?? '').trim();
  const d = { id: t(b.id), date: t(b.date), district: t(b.district), start: t(b.start), end: t(b.end), count: t(b.count), remarks: t(b.remarks).slice(0, 2000) };
  const clock = /^([01]\d|2[0-3]):[0-5]\d$/;
  if (!/^[\w-]{8,60}$/.test(d.id)) throw fail(400, 'Please reload the page and try again.');
  if (!/^\d{4}-\d\d-\d\d$/.test(d.date) || d.date > ist().date) throw fail(400, 'Choose a date that is not in the future.');
  if (!DISTRICTS.includes(d.district)) throw fail(400, 'Choose a district.');
  if (!clock.test(d.start) || !clock.test(d.end)) throw fail(400, 'Enter the start and end time.');
  if (d.end <= d.start) throw fail(400, 'End time must be after start time.');
  if (!/^\d{1,5}$/.test(d.count)) throw fail(400, 'Enter the number of voice records as a whole number.');
  const ids = [...new Set(Array.isArray(b.fileIds) ? b.fileIds.map(String) : [])];
  if (ids.length > 30) throw fail(400, 'Attach up to 30 files per submission.');

  const before = await allRecords();
  const sent = before.find(r => r.id === d.id);
  if (sent) return json({ serial: sent.serial });
  const twin = before.find(r => r.email === user.email && r.date === d.date && r.start === d.start && r.end === d.end);
  if (twin) throw fail(409, `This session is already saved as S.No. ${twin.serial}.`);

  const links = [];
  const folders = new Set();
  for (const id of ids) {
    const f = await g.file(id);
    if (f.trashed || f.appProperties?.owner !== owner(user)) throw fail(403, 'One of the files does not belong to you.');
    folders.add(f.appProperties.folder);
    links.push(`${f.name}: https://drive.google.com/file/d/${f.id}/view`);
  }
  for (const id of folders) links.unshift(`Folder: https://drive.google.com/drive/folders/${id}`);

  const now = ist();
  const added = await g.append(`${tab()}!A:L`, ['', d.date, text(user.name), d.district, d.start, d.end, Number(d.count),
    links.join('\n'), text(d.remarks), d.id, user.email, `${now.date} ${now.time}`]);
  const row = Number(/![A-Z]+(\d+)/.exec(added.updates.updatedRange)[1]);
  const first = (await allRecords()).find(r => r.id === d.id);
  if (first && first.row < row) { await g.clear(`${tab()}!A${row}:L${row}`); return json({ serial: first.serial }); }
  await g.write(`${tab()}!A${row}`, [[row - 1]]);
  return json({ serial: row - 1 });
}

/** Facilitators only ever receive their own rows; administrators may filter all rows. */
async function visible(user, q) {
  return (await allRecords()).filter(r => (user.admin || r.email === user.email) &&
    (!q.get('from') || r.date >= q.get('from')) && (!q.get('to') || r.date <= q.get('to')) &&
    (!q.get('district') || r.district === q.get('district')) &&
    (!q.get('name') || r.name.toLowerCase().includes(q.get('name').toLowerCase())));
}

async function exportXlsx(rows) {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Records', { views: [{ state: 'frozen', ySplit: 1 }] });
  const widths = [8, 12, 24, 18, 10, 10, 12, 60, 50];
  sheet.columns = widths.map((width, i) => ({ header: HEADERS[i], width }));
  sheet.getRow(1).font = { bold: true };
  for (const r of rows) sheet.addRow([r.serial, r.date, r.name, r.district, r.start, r.end, r.count, r.links, r.remarks]).alignment = { wrapText: true, vertical: 'top' };
  return new Response(await book.xlsx.writeBuffer(), { headers: {
    'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'content-disposition': `attachment; filename="voice-records-${ist().date}.xlsx"`, 'cache-control': 'no-store' } });
}

// ---------- routes ----------
export async function handle(request) {
  try {
    const url = new URL(request.url);
    const route = `${request.method} ${url.pathname.replace(/^\/api\//, '')}`;
    if (route === 'GET config') return json({ clientId: process.env.GOOGLE_CLIENT_ID, districts: DISTRICTS });
    let body = {};
    if (request.method === 'POST') {
      const origin = request.headers.get('origin');
      if (origin !== url.origin || !request.headers.get('content-type')?.startsWith('application/json')) throw fail(403, 'Request refused.');
      body = await request.json();
    }
    if (route === 'POST logout') return json({ ok: true }, 200, { 'set-cookie': makeCookie('', 0) });
    if ((process.env.SESSION_SECRET || '').length < 32) throw new Error('SESSION_SECRET must be at least 32 characters.');
    await prepare();
    if (route === 'POST login') return await login(body);
    const user = await currentUser(request);
    if (route === 'GET me') return json({ name: user.name, email: user.email, admin: user.admin });
    if (route === 'POST upload') return await startUpload(user, body, url.origin);
    if (route === 'POST submit') return await submit(user, body);
    if (route === 'GET records') {
      const rows = await visible(user, url.searchParams);
      return json({ rows: rows.reverse().slice(0, 500).map(({ row, id, email, links, ...r }) => ({ ...r, links: user.admin ? links : '', files: links.split('\n').filter(l => l.includes('/file/d/')).length })) });
    }
    if (route === 'GET export') {
      if (!user.admin) throw fail(403, 'Administrators only.');
      return await exportXlsx(await visible(user, url.searchParams));
    }
    throw fail(404, 'Not found.');
  } catch (e) {
    if (!e.status) console.error(e);
    return json({ error: e.status ? e.message : 'The server could not reach Google. Please try again.' }, e.status || 500);
  }
}
