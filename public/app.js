const $ = id => document.getElementById(id);
const store = {
  get: k => { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } },
  set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} }
};
const FIELDS = ['date', 'district', 'start', 'end', 'count', 'remarks'];
const CHUNK = 2 * 1024 * 1024;   // Drive needs multiples of 256 KB
const sleep = ms => new Promise(r => setTimeout(r, ms));
const today = () => new Date(Date.now() + 330 * 60000).toISOString().slice(0, 10);
const newId = () => Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 12);
let user, sending = false, done = new Map();

function show(text, kind = 'error') { const m = $('message'); m.textContent = text; m.className = kind; m.hidden = !text; if (text) m.scrollIntoView({ block: 'nearest' }); }

async function api(path, body) {
  let res;
  try {
    res = await fetch('/api/' + path, body ? { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) } : {});
  } catch { throw new Error('No internet connection. Your entries are kept; try again when you have signal.'); }
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    if (res.status === 401 && path !== 'login') signedOut();
    throw Object.assign(new Error(data.error || 'Something went wrong. Please try again.'), { status: res.status });
  }
  return data;
}

function options(select, values, first) {
  select.replaceChildren(new Option(first, ''), ...values.map(v => new Option(v)));
}

/** One chunk. Resolves with the status, the next byte to send and, when finished, the file ID. */
function put(url, blob, range, onBytes) {
  return new Promise((resolve, reject) => {
    const x = new XMLHttpRequest();
    x.open('PUT', url);
    x.setRequestHeader('Content-Range', range);
    x.upload.onprogress = e => onBytes?.(e.loaded);
    x.onerror = x.ontimeout = () => reject(new Error('Connection lost'));
    x.timeout = 180000;
    x.onload = () => {
      if (x.status === 200 || x.status === 201) return resolve({ fileId: JSON.parse(x.responseText).id });
      if (x.status === 308) {
        const end = /-(\d+)$/.exec(x.getResponseHeader('Range') || '');
        return resolve({ next: end ? Number(end[1]) + 1 : 0 });
      }
      reject(Object.assign(new Error('Upload failed (' + x.status + ')'), { gone: x.status === 404 || x.status === 410 }));
    };
    x.send(blob);
  });
}

/** Resumable upload: continues from the last byte Drive holds, including after the page is reopened. */
async function upload(file, onProgress) {
  const key = `upload:${user.email}:${today()}:${file.name}:${file.size}:${file.lastModified}`;
  let url = store.get(key), failures = 0, offset = null;
  while (true) {
    try {
      if (!url) {
        const r = await api('upload', { name: file.name, size: file.size, type: file.type, lastModified: file.lastModified });
        if (r.fileId) return r.fileId;
        store.set(key, url = r.url); offset = 0;
      }
      let r;
      if (offset === null) r = await put(url, null, `bytes */${file.size}`);
      else {
        const end = Math.min(offset + CHUNK, file.size);
        r = await put(url, file.slice(offset, end), `bytes ${offset}-${end - 1}/${file.size}`, n => onProgress((offset + n) / file.size));
      }
      if (r.fileId) { onProgress(1); store.set(key, null); return r.fileId; }
      if (offset !== null && r.next <= offset) throw new Error('Upload is not advancing');
      offset = r.next; failures = 0;
    } catch (e) {
      if (e.gone) { url = null; store.set(key, null); }
      if ((e.status && e.status < 500) || ++failures > 6) throw e;
      offset = null;
      await sleep(Math.min(30000, 1000 * 2 ** failures));
    }
  }
}

function saveDraft() {
  const d = store.get('draft:' + user.email) || { id: newId() };
  FIELDS.forEach(f => d[f] = $(f).value);
  store.set('draft:' + user.email, d);
  return d;
}

function loadDraft() {
  const d = store.get('draft:' + user.email) || {};
  FIELDS.forEach(f => $(f).value = d[f] || '');
  $('date').max = today();
  if (!$('date').value) $('date').value = today();
  if (!$('district').value) $('district').value = store.get('district') || '';
}

$('form').addEventListener('input', () => user && saveDraft());

$('form').addEventListener('submit', async event => {
  event.preventDefault();
  if (sending) return;
  const d = saveDraft();
  const problem = !d.date || d.date > today() ? 'Choose a date that is not in the future.'
    : !d.district ? 'Choose a district.' : !d.start || !d.end ? 'Enter the start and end time.'
    : d.end <= d.start ? 'End time must be after start time.'
    : !/^\d{1,5}$/.test(d.count) ? 'Enter the number of voice records as a whole number.' : '';
  if (problem) return show(problem);
  sending = true; $('submit').disabled = true; $('submit').textContent = 'Saving… keep this page open'; show('');
  $('progress').replaceChildren();
  try {
    const ids = [];
    for (const file of $('files').files) {
      const li = document.createElement('li'), bar = document.createElement('progress');
      bar.max = 1; bar.value = 0; li.append(file.name, bar); $('progress').append(li);
      const key = [file.name, file.size, file.lastModified].join('|');
      try {
        if (!done.has(key)) done.set(key, await upload(file, v => bar.value = v));
      } catch (e) { li.append(' failed'); throw new Error(`${file.name}: ${e.message}. Press Submit to retry.`); }
      bar.value = 1; li.append(' uploaded'); ids.push(done.get(key));
    }
    const r = await api('submit', { ...d, fileIds: ids });
    store.set('draft:' + user.email, null); store.set('district', d.district);
    done = new Map(); $('form').reset(); loadDraft();
    show(`Saved. Your record is S.No. ${r.serial}.`, 'success');
  } catch (e) { show(e.message); }
  sending = false; $('submit').disabled = false; $('submit').textContent = 'Submit';
});

window.addEventListener('beforeunload', e => { if (sending) e.preventDefault(); });

const query = () => new URLSearchParams(user.admin ? new FormData($('filters')) : '').toString();

async function loadRecords() {
  try {
    const { rows } = await api('records?' + query());
    $('records').replaceChildren(...rows.map(r => {
      const a = document.createElement('article');
      a.textContent = `S.No. ${r.serial} · ${r.date} · ${r.name} · ${r.district}\n${r.start} to ${r.end} · ${r.count} voice records · ${r.files} files${r.remarks ? '\n' + r.remarks : ''}`;
      for (const line of r.links.split('\n')) {
        const m = /^(.*?): (https:\/\/drive\.google\.com\/\S+)$/.exec(line);
        if (!m) continue;
        const link = Object.assign(document.createElement('a'), { href: m[2], textContent: m[1], target: '_blank', rel: 'noopener' });
        a.append('\n', link);
      }
      return a;
    }));
    if (!rows.length) $('records').textContent = 'No submissions found.';
  } catch (e) { show(e.message); }
}
$('load').onclick = loadRecords;
$('filters').onsubmit = e => { e.preventDefault(); loadRecords(); };
$('export').onclick = () => location.assign('/api/export?' + query());
$('logout').onclick = async () => { await api('logout', {}).catch(() => {}); location.reload(); };

function signedOut() {
  $('app').hidden = true; $('signin').hidden = false;
  if ($('gsi')) return;
  const s = Object.assign(document.createElement('script'), { src: 'https://accounts.google.com/gsi/client', id: 'gsi' });
  s.onload = () => {
    google.accounts.id.initialize({ client_id: config.clientId, callback: async r => {
      try { await api('login', { credential: r.credential }); show(''); start(); } catch (e) { show(e.message); }
    } });
    google.accounts.id.renderButton($('google'), { theme: 'outline', size: 'large' });
  };
  s.onerror = () => { s.remove(); show('Sign-in needs an internet connection. Reload when you have signal.'); };
  document.head.append(s);
}

let config;
async function start() {
  try {
    config ||= await api('config').then(c => (store.set('config', c), c), () => store.get('config'));
    if (!config) throw new Error('Connect to the internet to open the form for the first time.');
    options($('district'), config.districts, 'Select district');
    options($('filters').elements.district, config.districts, 'All districts');
    try { user = await api('me'); store.set('user', user); }
    catch (e) {
      if (e.status === 401) return;
      user = !e.status && store.get('user');   // offline: let them keep filling in the draft
      if (!user) throw e;
      show(e.message);
    }
    $('who').textContent = `Signed in as ${user.name}`;
    $('signin').hidden = true; $('app').hidden = false;
    $('filters').hidden = !user.admin;
    $('listTitle').textContent = user.admin ? 'All submissions' : 'My submissions';
    loadDraft();
  } catch (e) { show(e.message); }
}
if ('serviceWorker' in navigator) navigator.serviceWorker.register('/sw.js').catch(() => {});
start();
