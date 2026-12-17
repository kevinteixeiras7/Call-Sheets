// Freelancer emails from the "Creative and Freelance Bookings" Google Sheet, used to fill in
// crew emails that WorkBook doesn't hold. The function's service account needs Viewer access to the sheet.
export const FREELANCE_SHEET_ID = '1s725lar8QxN3gWQQw1WAQCYdecS_oyq2ObFJ-F96i8I';
const SKIP_TAB = /applicants|dnu/i;
const EMAIL = /[\w.+'-]+@[\w-]+(?:\.[\w-]+)+/;
export const normName = n => String(n || '').toLowerCase().normalize('NFKD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z' -]/g, ' ').replace(/\s+/g, ' ').trim();

// rows: array of arrays of cell strings for one tab. Returns [[name, email], ...].
export function parseTab(rows) {
  const headerAt = rows.slice(0, 6).findIndex(r => (r || []).some(c => /^\s*name\s*$/i.test(String(c))));
  const nameCol = headerAt >= 0 ? rows[headerAt].findIndex(c => /^\s*name\s*$/i.test(String(c))) : 0;
  const out = [];
  for (const row of rows.slice(headerAt + 1)) {
    const name = String(row?.[nameCol] || '').split('\n')[0].trim();
    const email = (row || []).map(String).join(' ').match(EMAIL)?.[0];
    if (name && email && !EMAIL.test(name) && name.split(' ').length >= 2) out.push([name, email]);
  }
  return out;
}

export function emailMap(tabs) {
  const map = new Map();
  for (const { title, rows } of tabs) {
    if (SKIP_TAB.test(title)) continue;
    for (const [name, email] of parseTab(rows)) { const k = normName(name); if (k && !map.has(k)) map.set(k, email); }
  }
  return map;
}

async function accessToken(fetchImpl) {
  const r = await fetchImpl('http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/token?scopes=https://www.googleapis.com/auth/spreadsheets.readonly', { headers: { 'Metadata-Flavor': 'Google' } });
  if (!r.ok) throw Error('No service account token');
  return (await r.json()).access_token;
}

let cache = { at: 0, map: null };
export async function freelancerEmails(fetchImpl = fetch, maxAgeMs = 30 * 60 * 1000) {
  if (cache.map && Date.now() - cache.at < maxAgeMs) return cache.map;
  try {
    const token = await accessToken(fetchImpl), auth = { headers: { Authorization: `Bearer ${token}` } };
    const base = `https://sheets.googleapis.com/v4/spreadsheets/${FREELANCE_SHEET_ID}`;
    const meta = await (await fetchImpl(`${base}?fields=sheets.properties.title`, auth)).json();
    const titles = (meta.sheets || []).map(s => s.properties.title).filter(t => !SKIP_TAB.test(t));
    if (!titles.length) throw Error(meta.error?.message || 'Sheet not readable');
    const qs = titles.map(t => 'ranges=' + encodeURIComponent(`'${t.replace(/'/g, "''")}'!A1:AD`)).join('&');
    const data = await (await fetchImpl(`${base}/values:batchGet?${qs}`, auth)).json();
    const tabs = (data.valueRanges || []).map((v, i) => ({ title: titles[i], rows: v.values || [] }));
    cache = { at: Date.now(), map: emailMap(tabs) };
  } catch (e) {
    console.warn('Freelancer sheet unavailable:', e?.message);
    cache = { at: Date.now() - (maxAgeMs - 5 * 60 * 1000), map: cache.map || new Map() };
  }
  return cache.map;
}

// Fill missing crew emails from the sheet, matching on the person's name.
export function addFreelancerEmails(jobs, map) {
  if (!map?.size) return jobs;
  const fill = p => p && !p.email && map.get(normName(p.name)) ? { ...p, email: map.get(normName(p.name)), emailFrom: 'sheet' } : p;
  return jobs.map(j => ({ ...j, days: (j.days || []).map(d => ({ ...d, crew: (d.crew || []).map(fill) })) }));
}
