// Server-side calls to Google. Secrets are read from environment variables and never reach the browser.
let cached = { token: '', until: 0 };

async function accessToken() {
  if (Date.now() < cached.until) return cached.token;
  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    body: new URLSearchParams({
      client_id: process.env.GOOGLE_CLIENT_ID, client_secret: process.env.GOOGLE_CLIENT_SECRET,
      refresh_token: process.env.GOOGLE_REFRESH_TOKEN, grant_type: 'refresh_token'
    })
  });
  if (!res.ok) throw new Error('Google authorisation failed: ' + await res.text());
  const data = await res.json();
  cached = { token: data.access_token, until: Date.now() + (data.expires_in - 60) * 1000 };
  return cached.token;
}

const wait = ms => new Promise(r => setTimeout(r, ms));

/** fetch with sign-in and backoff. retry5xx is off for appends, which must not be repeated blindly. */
export async function google(url, { method = 'GET', body, headers = {}, retry5xx = true, raw = false } = {}) {
  for (let attempt = 0; ; attempt++) {
    const res = await fetch(url, {
      method, body: body && JSON.stringify(body),
      headers: { authorization: 'Bearer ' + await accessToken(), ...(body && { 'content-type': 'application/json' }), ...headers }
    });
    if (res.ok) return raw ? res : res.json();
    const busy = res.status === 429 || (retry5xx && res.status >= 500);
    if (!busy || attempt === 4) throw new Error(`Google ${res.status}: ${await res.text()}`);
    await wait(2 ** attempt * 500 + Math.random() * 500);
  }
}

const DRIVE = 'https://www.googleapis.com/drive/v3/files';
const FOLDER = 'application/vnd.google-apps.folder';
export const quote = s => String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'");

export async function list(q) {
  const params = new URLSearchParams({ q: q + ' and trashed = false', orderBy: 'createdTime', pageSize: '100',
    fields: 'files(id,name,createdTime,appProperties)', supportsAllDrives: 'true', includeItemsFromAllDrives: 'true' });
  return (await google(`${DRIVE}?${params}`)).files;
}

/** Returns the one folder with this name under parent, creating it if needed. */
export async function folder(parent, name) {
  const q = `'${quote(parent)}' in parents and name = '${quote(name)}' and mimeType = '${FOLDER}'`;
  const found = await list(q);
  if (found.length) return found[0].id;
  const made = await google(`${DRIVE}?supportsAllDrives=true`, { method: 'POST', body: { name, parents: [parent], mimeType: FOLDER } });
  // If two requests created it at once, both settle on the oldest and the spare is binned.
  const all = await list(q);
  const winner = all.length ? all[0].id : made.id;
  if (winner !== made.id) await google(`${DRIVE}/${made.id}?supportsAllDrives=true`, { method: 'PATCH', body: { trashed: true } });
  return winner;
}

export const file = id => google(`${DRIVE}/${encodeURIComponent(id)}?fields=id,name,appProperties,trashed&supportsAllDrives=true`);

export async function uploadSession(metadata, type, size, origin) {
  const res = await google('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true&fields=id', {
    method: 'POST', body: metadata, raw: true,
    headers: { origin, 'x-upload-content-type': type, 'x-upload-content-length': String(size) }
  });
  return res.headers.get('location');
}

const sheetUrl = path => `https://sheets.googleapis.com/v4/spreadsheets/${process.env.SHEET_ID}${path}`;
const cells = range => '/values/' + encodeURIComponent(range);

export const read = async range =>
  (await google(sheetUrl(cells(range) + '?valueRenderOption=UNFORMATTED_VALUE'))).values || [];
export const write = (range, values) =>
  google(sheetUrl(cells(range) + '?valueInputOption=USER_ENTERED'), { method: 'PUT', body: { values } });
export const append = (range, row) =>
  google(sheetUrl(cells(range) + ':append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS'), { method: 'POST', body: { values: [row] }, retry5xx: false });
export const clear = range => google(sheetUrl(cells(range) + ':clear'), { method: 'POST', body: {} });
export const tabs = async () => (await google(sheetUrl('?fields=sheets.properties.title'))).sheets.map(s => s.properties.title);
export const addTab = title => google(sheetUrl(':batchUpdate'), { method: 'POST', body: { requests: [{ addSheet: { properties: { title } } }] } });
