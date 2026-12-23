// Seventy7 Call Sheets: every call sheet field filled from WorkBook, Daily Schedule and studio settings.
import { buildCallSheetDocx, logoSize } from './docx.js?v=5';
import { SETTINGS } from './settings.js?v=7';
import { logoFor, clientName } from './logos.js?v=1';

const FIREBASE = { apiKey: 'AIzaSyAivEc83DU9sy44qgeU40aLY_dO24WgGAA', authDomain: 'seventy7-daily-schedule-prod.firebaseapp.com', projectId: 'seventy7-daily-schedule-prod', appId: '1:167301960239:web:e4d6d6c46a221db3efacda' };
const API_BASE = 'https://europe-west2-seventy7-daily-schedule-prod.cloudfunctions.net/callSheetApi';
const LIVE_LOCAL = location.hostname === 'localhost' && new URLSearchParams(location.search).has('live');
const DEMO = window.CALL_SHEET_DEMO === true || (!/\.github\.io$/.test(location.hostname) && !LIVE_LOCAL) || new URLSearchParams(location.search).has('demo');
const LOCAL_KEY = k => 'seventy7-callsheet:v2:' + k;

const ROLE_ROWS = [
  ['photographer', 'Photographer', true], ['videographer', 'Videographer', false], ['stylist', 'Stylist', true], ['artDirector', 'Art Director', true],
  ['hmu', 'Hair and Makeup', true], ['assistant', 'Assistant / Digi Op / Set Builder', true], ['other', 'Other crew', false]
];
const LIST_FIELDS = {
  crew: [['label', 'Role'], ['name', 'Name'], ['detail', 'Phone / email (optional)']],
  talent: [['name', 'Model name'], ['label', 'Agency c/o'], ['detail', 'Agency contact']],
  client: [['label', 'Job title'], ['name', 'Name'], ['detail', 'Contact details']],
  schedule: [['time', 'Time'], ['activity', 'Activity']]
};
const SRC = { wb: 'WorkBook', ds: 'Daily Schedule', set: 'Settings', calc: 'Worked out' };

const $ = id => document.getElementById(id);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const todayLocal = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/London' }).format(new Date());
const shiftDay = (d, n) => { const x = new Date(d + 'T12:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
const ordinal = n => n + (n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th');
function longDate(d, withDay) {
  if (!d) return '';
  const p = dateParts(d);
  const day = withDay ? new Date(d + 'T12:00:00Z').toLocaleString('en-GB', { weekday: 'long', timeZone: 'UTC' }) + ' ' : '';
  return `${day}${p.day}${p.ordinal} ${p.monthYear}`;
}
function dateParts(d) {
  if (!d) return { day: '', ordinal: '', monthYear: '' };
  const x = new Date(d + 'T12:00:00Z'), n = x.getUTCDate();
  return { day: String(n), ordinal: ordinal(n).slice(String(n).length), monthYear: `${x.toLocaleString('en-GB', { month: 'long', timeZone: 'UTC' })} ${x.getUTCFullYear()}` };
}
const toMin = c => { const m = String(c).match(/^(\d{1,2})[.:](\d{2})\s*(am|pm)$/i); return m ? ((+m[1] % 12) + (m[3].toLowerCase() === 'pm' ? 12 : 0)) * 60 + +m[2] : null; };
const fromMin = n => { const h = Math.floor(n / 60) % 24, m = n % 60; return `${h % 12 || 12}.${String(m).padStart(2, '0')} ${h < 12 ? 'am' : 'pm'}`; };
const studioLabel = room => {
  if (!room) return '';
  let m = room.match(/^STUDIO (\d+) - (\d+)$/); if (m) return `Studio ${m[1]}, Set ${m[2]}`;
  m = room.match(/^STUDIO (\d+)$/); if (m) return `Studio ${m[1]}`;
  return room;
};
// The sheet already says "Studio" beside it, so the template writes just "6 Set 2".
const sheetStudio = label => String(label || '').replace(/^Studio (\d+)(?:, Set (\d+))?$/, (_, n, set) => set ? `${n} Set ${set}` : n);
const contactLine = p => [p?.phone, p?.email].filter(Boolean).join(' / ');
const rotaText = a => (!a?.am && !a?.pm) ? '' : (a.am && a.pm && a.am === a.pm) ? a.am : [a.am && `AM: ${a.am}`, a.pm && `PM: ${a.pm}`].filter(Boolean).join(' · ');

const state = { data: null, client: null, jobId: null, date: null, sheet: null, api: null, saveTimer: 0, dirty: false, open: null };
const jobs = () => state.data?.jobs || [];
const currentJob = () => jobs().find(j => j.jobId === state.jobId);
// The shape fromJob() expects: the job plus one scheduled day.
function shoot(jobId, date) {
  const j = jobs().find(x => x.jobId === jobId), d = j?.days.find(x => x.date === date);
  return j && d ? { ...j, ...d, jobId: j.jobId, date } : null;
}
const jobKey = s => `${s.jobId}_${s.date}`;
const shortDate = d => new Date(d + 'T12:00:00Z').toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: 'short', timeZone: 'UTC' });

/* ---------- WorkBook data ---------- */
/* ---------- WorkBook data ---------- */
async function connect() {
  const [{ initializeApp }, auth] = await Promise.all([
    import('https://www.gstatic.com/firebasejs/12.0.0/firebase-app.js'),
    import('https://www.gstatic.com/firebasejs/12.0.0/firebase-auth.js')
  ]);
  const a = auth.getAuth(initializeApp(FIREBASE));
  state.api = async (path, opts = {}) => {
    if (!a.currentUser) throw Error('Please sign in again.');
    const ctrl = new AbortController(), timer = setTimeout(() => ctrl.abort(), opts.timeout || 90000);
    const res = await fetch(API_BASE + path, { signal: ctrl.signal, method: opts.method || 'GET', headers: { Authorization: `Bearer ${await a.currentUser.getIdToken()}`, ...(opts.body ? { 'Content-Type': 'application/json' } : {}) }, ...(opts.body ? { body: JSON.stringify(opts.body) } : {}), cache: 'no-store' }).catch(e => { throw Error(e.name === 'AbortError' ? 'WorkBook is taking too long to answer. Press Refresh to try again.' : 'Call Sheets could not be reached. Check your connection and press Refresh.'); }).finally(() => clearTimeout(timer));
    const body = await res.json().catch(() => ({}));
    if (res.status === 403) { $('authMessage').textContent = (body.error || 'This account does not have access to Call Sheets.') + ' Sign in with your Seventy7 Google account.'; await auth.signOut(a); throw Error(body.error || 'No access'); }
    if (!res.ok) throw Error(body.error || 'The request failed.');
    return body;
  };
  $('signIn').onclick = async () => {
    try { const p = new auth.GoogleAuthProvider(); p.setCustomParameters({ prompt: 'select_account' }); await auth.signInWithPopup(a, p); }
    catch (e) { $('authMessage').textContent = `Sign-in could not complete. Please try again. (${e.code})`; }
  };
  $('signOut').onclick = async () => { await auth.signOut(a); location.reload(); };
  await new Promise(resolve => auth.onAuthStateChanged(a, user => {
    $('authGate').hidden = !!user; $('app').hidden = !user;
    if (user) resolve();
  }));
}

function demoData() {
  const t = todayLocal(), d = n => shiftDay(t, n);
  const p = (name, title, phone, email) => ({ name, title, phone, email });
  const c = (role, name, phone = '', email = '') => ({ role, name, phone, email });
  const rota = n => [{ am: 'Kit Moran', pm: 'Kit Moran / Ella Shaw' }, { am: 'Ella Shaw', pm: 'Ella Shaw' }, { am: 'Jordan Pike', pm: 'Kit Moran' }][n % 3];
  // producers and client services
  const lena = p('Lena Fox', 'Producer', '07700 900120', 'lena.fox@example.com'), dev = p('Dev Shah', 'Senior Producer', '07700 900150', 'dev.shah@example.com'),
    nia = p('Nia Brooks', 'Producer', '07700 900160', 'nia.brooks@example.com'), tom = p('Tom Reyes', 'Client Services', '07700 900121', 'tom.reyes@example.com'),
    mo = p('Mo Ahmed', 'Account Manager', '', 'mo.ahmed@example.com'), cara = p('Cara Wilde', 'Client Services Director', '07700 900122', 'cara.wilde@example.com');
  // crew
  const sam = c('photographer', 'Sam Okafor', '07700 900111', 'sam.okafor@example.com'), ines = c('photographer', 'Ines Duarte', '07700 900140', 'ines.duarte@example.com'),
    leo = c('photographer', 'Leo Tran', '07700 900141'), priya = c('stylist', 'Priya Lane', '07700 900112', 'priya.lane@example.com'), ruth = c('stylist', 'Ruth Abara', '', 'ruth.abara@example.com'),
    jo = c('hmu', 'Jo Marsh', '07700 900113'), kemi = c('hmu', 'Kemi Adeyemi', '07700 900114'), theo = c('assistant', 'Theo Grant'), finn = c('assistant', 'Finn Doyle', '07700 900117'),
    ana = c('videographer', 'Ana Kim', '07700 900118', 'ana.kim@example.com'), maya = c('artDirector', 'Maya Fenn', '', 'maya.fenn@example.com'), raf = c('other', 'Rafa Silva (set build)');
  const day = (n, category, crew, callCrew, room) => ({ date: d(n), category, crew, callCrew, room, assistants: rota(n) });
  return { extractedAt: new Date().toISOString(), jobs: [
    { jobId: 15420, jobName: 'AW27 Knitwear Campaign', client: 'Northbank Knitwear', producer: lena, clientServices: tom, clientContact: p('Jane Whitlow', 'Brand Manager', '07700 900130', 'jane@example.com'),
      days: [day(0, 'Model', [sam, priya, jo, theo, c('talent', 'Ava Rhodes'), c('talent', 'Kofi Mensah')], '8.30 am', 'STUDIO 6 - 2'), day(1, 'Model', [sam, priya, jo, theo, c('talent', 'Ava Rhodes')], '8.30 am', 'STUDIO 6 - 2'), day(2, 'Stills', [leo, priya], null, 'STUDIO 6 - 3')] },
    { jobId: 15466, jobName: 'Knitwear Ecom Stills', client: 'Northbank Knitwear', producer: dev, clientServices: tom, clientContact: null,
      days: [day(4, 'Stills', [ines, ruth, finn], null, 'STUDIO 7'), day(5, 'Stills', [ines, ruth], null, 'STUDIO 7')] },
    { jobId: 15388, jobName: 'SS27 Bags Stills', client: 'Halden Leather', producer: lena, clientServices: mo, clientContact: p('Oscar Hale', 'Ecommerce Lead', '', 'oscar@example.com'),
      days: [day(0, 'Stills', [ines, ruth], null, 'STUDIO 7')] },
    { jobId: 15402, jobName: 'Spring Home Film', client: 'Marlow Home', producer: dev, clientServices: cara, clientContact: p('Ruby Lane', 'Creative Lead', '07700 900131', 'ruby@example.com'),
      days: [day(1, 'Prep', [raf, finn], '7.30 am', 'STUDIO 4'), day(2, 'Creative', [sam, ana, maya, finn, c('talent', 'Isla Grey')], '7.00 am', 'STUDIO 4'), day(3, 'Pack Down', [raf], '10.00 am', 'STUDIO 4')] },
    { jobId: 15431, jobName: 'Holiday Gift Sets', client: 'Oriel Beauty', producer: nia, clientServices: null, clientContact: null,
      days: [day(3, 'Stills', [ines], null, null)] },
    { jobId: 15412, jobName: 'Resort 27 Lookbook', client: 'Calder & Vine', producer: nia, clientServices: cara, clientContact: p('Elena Ruiz', 'Head of Marketing', '07700 900132', 'elena@example.com'),
      days: [day(1, 'Model', [leo, priya, kemi, theo, c('talent', 'Mae Okoro'), c('talent', 'Lucas Brandt'), c('talent', 'Sofia Lind')], '8.00 am', 'STUDIO 4'), day(6, 'Model', [leo, priya, kemi, c('talent', 'Mae Okoro')], '8.00 am', 'STUDIO 4')] },
    { jobId: 15447, jobName: 'Trainer Launch Social Cutdowns', client: 'Pace Athletic', producer: dev, clientServices: tom, clientContact: p('Jamie Cole', 'Social Producer', '', 'jamie@example.com'),
      days: [day(4, 'Creative', [ana, maya, finn, c('talent', 'Dani Shaw')], '9.30 am', 'STUDIO 5')] },
    { jobId: 15455, jobName: 'Fine Jewellery Close-ups', client: 'Aurelia Fine Jewellery', producer: lena, clientServices: mo, clientContact: p('Hugo Marchetti', 'Creative Director', '07700 900133', 'hugo@example.com'),
      days: [day(2, 'Stills', [sam, c('stylist', 'Grace Wu (jewellery stylist)', '07700 900119')], null, 'STUDIO 2'), day(5, 'Model', [sam, kemi, c('talent', 'Hand model: Nina Patel')], '9.00 am', 'STUDIO 2')] },
    { jobId: 15460, jobName: 'Kids Winter Range', client: 'Little Fern', producer: nia, clientServices: tom, clientContact: p('Amy Ford', 'Brand Manager', '07700 900134', 'amy@example.com'),
      days: [day(7, 'Model', [ines, ruth, jo, theo, c('talent', 'Two child models (chaperoned)')], '9.30 am', 'STUDIO 7')] },
    { jobId: 15471, jobName: 'Homeware 360 Spins', client: 'Marlow Home', producer: dev, clientServices: cara, clientContact: null,
      days: [day(6, 'Stills', [leo, finn], null, 'STUDIO 2')] }
  ] };
}

async function loadJobs(refresh) {
  $('syncText').textContent = 'Reading WorkBook…'; $('syncDot').classList.remove('warn');
  try {
    state.data = DEMO ? demoData() : await state.api(`/api/jobs${refresh ? '?refresh=1' : ''}`);
    const first = todayLocal(), last = state.data.end || shiftDay(first, 7);
    state.data.end = last;
    state.data.jobs = (state.data.jobs || []).map(j => ({ ...j, days: (j.days || []).filter(x => x.date >= first && x.date <= last) })).filter(j => j.days.length);
    const at = new Date(state.data.extractedAt);
    $('syncText').textContent = DEMO ? 'Sample data' : `WorkBook read ${at.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' })}`;
  } catch (e) {
    $('syncDot').classList.add('warn'); $('syncText').textContent = e.message || 'WorkBook could not be loaded';
  }
  // keep the current choice if it is still scheduled
  if (state.jobId && !currentJob()) { state.jobId = null; state.date = null; }
  if (state.date && !currentJob()?.days.some(d => d.date === state.date)) state.date = null;
  renderPickers();
  if (state.date) openSheet(); else { $('work').hidden = true; state.sheet = null; }
}

/* ---------- Build a call sheet from WorkBook ---------- */
function fromJob(j, date) {
  const src = {};
  const set = (k, v, s) => { if (String(v ?? '').trim()) src[k] = s; return v ?? ''; };
  const byRole = r => j.crew.filter(c => c.role === r);
  const crew = ROLE_ROWS.filter(([k]) => byRole(k).length).map(([k, label]) => {
    const ppl = byRole(k);
    return { label, name: ppl.map(p => p.name).join(' / '), detail: '', src: ppl.length ? 'wb' : '' };
  });
  if (j.producer?.name) crew.push({ label: 'Production', name: j.producer.name, detail: contactLine(j.producer), src: 'wb' });
  if (j.clientServices?.name) crew.push({ label: 'Client Services', name: j.clientServices.name, detail: contactLine(j.clientServices), src: 'wb' });
  if (rotaText(j.assistants)) crew.push({ label: 'Seventy7 Studio Assistant', name: rotaText(j.assistants), detail: '', src: 'ds' });
  const talentPeople = byRole('talent');
  const call = j.callCrew || SETTINGS.defaultCall;
  const shift = (toMin(call) ?? 540) - 540;
  const base = talentPeople.length || j.category === 'Model' ? SETTINGS.schedule : SETTINGS.scheduleNoTalent;
  const producer = j.producer ? [j.producer.name, j.producer.phone || j.producer.email].filter(Boolean).join(' ') : '';
  const f = {
    shootTitle: set('shootTitle', j.jobName || `${j.client} ${j.category}`, 'wb'),
    jobNumber: set('jobNumber', String(j.jobId), 'wb'),
    date: set('date', date, 'wb'),
    location: set('location', SETTINGS.address, 'set'),
    studio: set('studio', sheetStudio(studioLabel(j.room)), 'ds'),
    producerContact: set('producerContact', producer, 'wb'),
    callCrew: set('callCrew', call, j.callCrew ? 'wb' : 'set'),
    callTalent: set('callTalent', call, j.callCrew ? 'wb' : 'set'),
    callClient: set('callClient', call, j.callCrew ? 'wb' : 'set'),
    callClientLabel: 'Client',
    clientHeading: set('clientHeading', clientName(j.client).toUpperCase() + ':', 'wb'),
    cateringFor: talentPeople.length ? 'all' : 'crew', lunchTime: SETTINGS.lunchTime, wrap: SETTINGS.wrapText,
    police: set('police', SETTINGS.nearestPolice, 'set')
  };
  return {
    key: `${j.jobId}_${date}`, jobId: j.jobId, wbSnapshot: snapshot(j), src, f, crew,
    talent: talentPeople.length ? talentPeople.map(p => ({ name: p.name, label: 'c/o Seventy7', detail: contactLine(p) || [j.producer?.name, j.producer?.phone].filter(Boolean).join(' ') , src: 'wb' })) : [{ name: 'No talent booked', label: '', detail: '' }],
    client: j.clientContact ? [{ label: j.clientContact.title || 'Client contact', name: j.clientContact.name, detail: contactLine(j.clientContact), src: 'wb' }] : [{ label: 'Client contact', name: j.clientServices?.name ? `Via ${j.clientServices.name}, Seventy7 Client Services` : 'Via Seventy7 Client Services', detail: '', src: 'calc' }],
    schedule: base.map(([time, activity]) => ({ time: shift && toMin(time) != null ? fromMin(toMin(time) + shift) : time, activity }))
  };
}
const snapshot = j => JSON.stringify({ crew: j.crew.map(c => c.role + c.name), room: j.room, producer: j.producer?.name, cs: j.clientServices?.name, a: j.assistants });

function exportData(s) {
  const f = s.f, date = dateParts(f.date);
  const cat = { all: 'Lunches for all to be provided at ', talent: 'Lunches for talent to be provided at ', crew: 'Lunches for crew to be provided at ' }[f.cateringFor];
  return {
    fields: {
      title: [f.shootTitle, f.jobNumber].filter(x => x?.trim()).join(' – '),
      dateDay: date.day, dateOrdinal: date.ordinal, dateMonthYear: date.monthYear, location: f.location, studio: f.studio,
      contact: [f.producerContact, SETTINGS.productionEmail].filter(x => x?.trim()).join('; '),
      callCrew: f.callCrew, callTalent: f.callTalent, callClientLabel: f.callClientLabel, callClient: f.callClient,
      clientHeading: f.clientHeading, catering: f.catering ?? (cat ? `${cat}${f.lunchTime || SETTINGS.lunchTime}.` : 'No lunch provided. Please bring your own.'),
      wrap: f.wrap ?? SETTINGS.wrapText,
      police: f.police
    },
    crew: s.crew.filter(r => r.label || r.name),
    talent: s.talent.filter(r => r.name || r.label || r.detail),
    client: s.client.filter(r => r.label || r.name || r.detail),
    schedule: s.schedule.filter(r => r.time || r.activity)
  };
}

/* ---------- Glass pill dropdowns ---------- */
function options(kind) {
  if (kind === 'client') {
    const map = new Map();
    for (const j of jobs()) { const e = map.get(j.client) || { value: j.client, label: j.client, n: 0 }; e.n++; map.set(j.client, e); }
    return [...map.values()].sort((a, b) => a.label.localeCompare(b.label)).map(e => ({ ...e, note: `${e.n} job${e.n > 1 ? 's' : ''}` }));
  }
  if (kind === 'job') return jobs().filter(j => j.client === state.client).map(j => ({ value: j.jobId, label: j.jobName || 'Job', note: `JN ${j.jobId}` }));
  return (currentJob()?.days || []).map(d => ({ value: d.date, label: longDate(d.date, true), note: d.room ? studioLabel(d.room) : 'No room yet' }));
}
const PICKERS = {
  client: { label: 'Client', ph: 'Choose a client', show: v => v },
  job: { label: 'Job name and number', ph: 'Choose a job', show: v => jobs().find(x => x.jobId === v)?.jobName || '' },
  date: { label: 'Shoot date', ph: 'Choose a date', show: v => v ? `${shortDate(v)} ${v.slice(0, 4)}` : '' }
};
const valueOf = k => ({ client: state.client, job: state.jobId, date: state.date })[k];
const enabled = k => k === 'client' ? jobs().length > 0 : k === 'job' ? !!state.client : !!state.jobId;
function renderPickers() {
  const none = !!state.data && !jobs().length;
  $('emptyNote').hidden = !none;
  if (none) $('emptyNote').textContent = `No shoots are scheduled in WorkBook between today and ${shortDate(state.data.end)}. A shoot shows here once it is booked in WorkBook.`;
  for (const k of Object.keys(PICKERS)) {
    const p = PICKERS[k], v = valueOf(k), open = state.open === k, shown = v != null ? p.show(v) : '';
    const opts = open ? options(k) : [];
    const search = open && k === 'client' && opts.length > 7;
    $('pick-' + k).innerHTML = `<button type="button" class="pill ${shown ? 'done' : ''}" id="btn-${k}" aria-haspopup="listbox" aria-expanded="${open}" ${enabled(k) ? '' : 'disabled'}>
      <span class="txt"><small>${k === 'job' && v != null ? `Job · JN ${esc(v)}` : p.label}</small><b class="${shown ? '' : 'ph'}">${esc(shown || (k === 'client' && !jobs().length ? (state.data ? 'Nothing scheduled' : 'Loading…') : p.ph))}</b></span><span class="chev" aria-hidden="true">▾</span></button>
      ${open ? `<div class="menu glass">${search ? `<input id="menuSearch" type="search" placeholder="Search clients" aria-label="Search clients" autocomplete="off">` : ''}
        <ul role="listbox" id="list-${k}" aria-label="${p.label}">${optionItems(k, opts)}</ul></div>` : ''}`;
  }
}
function optionItems(k, opts, q = '') {
  const shown = opts.filter(o => !q || o.label.toLowerCase().includes(q.toLowerCase()));
  return shown.length ? shown.map((o, i) => `<li role="option" id="opt-${k}-${i}" data-v="${esc(o.value)}" aria-selected="${String(o.value) === String(valueOf(k))}"><span>${esc(o.label)}</span><small>${esc(o.note || '')}</small></li>`).join('') : '<li class="none" aria-disabled="true">No matches</li>';
}
function openMenu(k) {
  state.open = state.open === k ? null : k; renderPickers();
  if (state.open) { const s = $('menuSearch'); (s || $('btn-' + k)).focus(); highlight(k, Math.max(0, [...document.querySelectorAll(`#list-${k} li[role=option]`)].findIndex(li => li.getAttribute('aria-selected') === 'true'))); }
}
function highlight(k, i) {
  const items = [...document.querySelectorAll(`#list-${k} li[role=option]`)]; if (!items.length) return;
  i = (i + items.length) % items.length; items.forEach((li, n) => li.classList.toggle('active', n === i));
  items[i].scrollIntoView({ block: 'nearest' }); state.active = i;
}
function choose(k, raw) {
  state.open = null;
  if (k === 'client') { if (raw !== state.client) { state.client = raw; state.jobId = null; state.date = null; } }
  if (k === 'job') { const v = Number(raw); if (v !== state.jobId) { state.jobId = v; state.date = null; } }
  if (k === 'date') state.date = raw;
  // Only one choice left? Take it, so the producer is not asked twice.
  if (k === 'client') { const o = options('job'); if (o.length === 1) { state.jobId = o[0].value; state.date = null; } }
  if (k !== 'date' && state.jobId && !state.date) { const o = options('date'); if (o.length === 1) state.date = o[0].value; }
  renderPickers();
  if (state.date) openSheet();
  else { $('work').hidden = true; state.sheet = null; const next = !state.jobId ? 'job' : 'date'; if (enabled(next)) openMenu(next); }
}
function factsHtml(s) {
  const f = s.f, crew = s.crew.filter(r => r.name).length;
  return [['Job', `${f.shootTitle} · JN ${f.jobNumber}`], ['Date', longDate(f.date, true)], ['Studio', f.studio || 'Not placed yet'], ['Crew call', f.callCrew], ['Producer', f.producerContact || 'Not set in WorkBook'], ['Crew', `${crew} people`]]
    .map(([a, b]) => `<dt>${esc(a)}</dt><dd>${esc(b)}</dd>`).join('');
}
async function openSheet() {
  writeDraft();
  const sh = shoot(state.jobId, state.date); if (!sh) return;
  const draft = await loadDraft(jobKey(sh));
  state.sheet = draft || fromJob(sh, sh.date);
  state.sheet.f.wrap ??= SETTINGS.wrapText;
  // Sheets saved before the December 2026 template.
  state.sheet.f.callClientLabel ??= 'Client';
  state.sheet.f.studio = sheetStudio(state.sheet.f.studio);
  if (!state.sheet.f.police?.trim()) state.sheet.f.police = SETTINGS.nearestPolice;
  $('draftState').textContent = draft ? `Edited ${new Date(draft.savedAt).toLocaleString('en-GB', { dateStyle: 'medium', timeStyle: 'short' })}` : '';
  $('exportMsg').textContent = '';
  $('work').hidden = false;
  renderEditor();
  shareLink(state.sheet.key).catch(() => {});
}

function rowHtml(list, r, i) {
  const tag = r.src ? `<span class="src">${SRC[r.src]}</span>` : '';
  return `<div class="row ${list}">${LIST_FIELDS[list].map(([k, label], n) => `<label><span>${esc(label)}${n === 0 ? tag : ''}</span><input data-list="${list}" data-i="${i}" data-k="${k}" value="${esc(r[k])}"></label>`).join('')}
    <button type="button" class="x" data-del="${list}" data-i="${i}" aria-label="Remove ${esc(r.label || r.name || r.time || 'row')}">×</button></div>`;
}
function renderEditor() {
  const s = state.sheet;
  $('work').hidden = !s; if (!s) return;
  const j = shoot(s.jobId, s.f.date) || shoot(state.jobId, state.date);
  $('editorTitle').textContent = j ? j.client : 'Call sheet';
  $('facts').innerHTML = factsHtml(s);
  for (const el of document.querySelectorAll('[data-f]')) {
    el.value = s.f[el.dataset.f] ?? '';
    const lab = el.closest('label')?.querySelector('.src');
    if (lab) lab.textContent = s.src?.[el.dataset.f] ? SRC[s.src[el.dataset.f]] : '';
  }
  for (const list of Object.keys(LIST_FIELDS)) $('list-' + list).innerHTML = s[list].map((r, i) => rowHtml(list, r, i)).join('');
  const changed = j && s.wbSnapshot !== snapshot(j);
  $('wbNotice').hidden = !changed;
  if (changed) $('wbNotice').innerHTML = 'WorkBook or Daily Schedule has changed for this job since this draft was saved.<button type="button" id="pullCrew">Use the latest</button>';
  renderPreview();
}

// Every value that goes into the Word file is editable in place on the sheet.
const ed = (path, v, ph, opt) => `<span class="ed${String(v ?? '').trim() ? '' : opt ? ' empty opt' : ' empty'}" contenteditable="plaintext-only" spellcheck="true" role="textbox" aria-label="${esc(ph)}" data-p="${path}" data-ph="${esc(ph)}">${esc(v ?? '')}</span>`;
const rowX = (list, i) => `<button type="button" class="row-x" data-del="${list}" data-i="${i}" aria-label="Remove row" title="Remove row">×</button>`;
const addBtn = (list, label) => `<button type="button" class="row-add" data-add="${list}">+ ${label}</button>`;
/* ---------- Client logo ---------- */
// A logo added on this sheet comes first, then the built-in one, then one added earlier in this browser for the same client.
const LOGO_KEY = client => 'seventy7-callsheet:logo:' + clientName(client).toLowerCase();
const clientOf = s => shoot(s.jobId, s.f.date)?.client || state.client || '';
function sheetLogo(s) {
  const client = clientOf(s), name = clientName(client);
  if (s.logo) return { ...s.logo, name };
  const own = logoFor(client);
  if (own) return { src: window.CALL_SHEET_LOGOS?.[own.file] || `assets/logos/${own.file}`, w: own.w, h: own.h, name };
  try { const saved = JSON.parse(localStorage.getItem(LOGO_KEY(client)) || 'null'); if (saved) return { ...saved, name }; } catch {}
  return null;
}
async function logoBytes(src) {
  if (src.startsWith('data:')) return Uint8Array.from(atob(src.slice(src.indexOf(',') + 1)), c => c.charCodeAt(0));
  const r = await fetch(src); if (!r.ok) throw Error('The client logo could not be loaded.');
  return new Uint8Array(await r.arrayBuffer());
}
async function wordData(s) {
  const logo = sheetLogo(s);
  return { ...exportData(s), logo: logo && { ...logo, bytes: await logoBytes(logo.src) } };
}
// Any picture the browser can open becomes a PNG cropped to the artwork, small enough to save with the sheet.
async function readLogo(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = new Image(); img.src = url;
    await img.decode().catch(() => { throw Error('That file could not be opened as a picture. Try a PNG or JPG.'); });
    const draw = (sx, sy, sw, sh, w, h) => { const c = Object.assign(document.createElement('canvas'), { width: w, height: h }); c.getContext('2d', { willReadFrequently: true }).drawImage(img, sx, sy, sw, sh, 0, 0, w, h); return c; };
    const iw = img.naturalWidth || 600, ih = img.naturalHeight || 300, k = Math.min(1, 1000 / Math.max(iw, ih));
    const w = Math.max(1, Math.round(iw * k)), h = Math.max(1, Math.round(ih * k));
    const px = draw(0, 0, iw, ih, w, h).getContext('2d').getImageData(0, 0, w, h).data;
    let x0 = w, y0 = h, x1 = -1, y1 = -1;
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4;
      if (px[i + 3] < 12 || Math.min(px[i], px[i + 1], px[i + 2]) > 244) continue; // see-through or white
      if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
    }
    if (x1 < 0) throw Error('That logo is white, so it would not show on the sheet. Try a dark version.');
    const cw = x1 - x0 + 1, ch = y1 - y0 + 1;
    for (let max = 700; ; max *= 0.8) {
      const s = Math.min(1, max / Math.max(cw, ch)), ow = Math.max(1, Math.round(cw * s)), oh = Math.max(1, Math.round(ch * s));
      const src = draw(x0 / k, y0 / k, cw / k, ch / k, ow, oh).toDataURL('image/png');
      if (src.length < 120000 || max < 150) return { src, w: ow, h: oh };
    }
  } finally { URL.revokeObjectURL(url); }
}
async function addLogo(file) {
  const s = state.sheet; if (!s || !file) return;
  try {
    s.logo = await readLogo(file);
    try { localStorage.setItem(LOGO_KEY(clientOf(s)), JSON.stringify(s.logo)); } catch {}
    $('exportMsg').textContent = ''; renderPreview(); saveDraft();
  } catch (e) { $('exportMsg').textContent = e.message; }
}
const HEAD_CM = 18.88; // width of the page header in the Word template, so the preview keeps its proportions
function logoHtml(s) {
  const logo = sheetLogo(s);
  if (!logo) return '<button type="button" class="logo-slot empty" title="Add the client logo">Add client logo</button>';
  return `<button type="button" class="logo-slot" title="Change logo" aria-label="${esc(logo.name)} logo. Click to change it" style="width:${(logoSize(logo.w, logo.h).width / HEAD_CM * 100).toFixed(2)}%"><img src="${esc(logo.src)}" alt="${esc(logo.name)}" width="${logo.w}" height="${logo.h}"></button>`;
}
function renderPreview() {
  const s = state.sheet, f = s.f;
  const d = exportData(s);
  const cell = (list, i, k, ph, opt) => ed(`${list}.${i}.${k}`, s[list][i][k], ph, opt);
  const crew = s.crew.map((r, i) => `<tr><td>${cell('crew', i, 'label', 'Role')}</td><td>${cell('crew', i, 'name', 'Name')}<span class="detail">${cell('crew', i, 'detail', 'Add phone / email', true)}</span>${rowX('crew', i)}</td></tr>`).join('');
  const talent = s.talent.map((r, i) => `<tr><td>${cell('talent', i, 'label', 'Agency c/o Seventy7/client', r.name === 'No talent booked')}<span class="detail">${cell('talent', i, 'detail', 'Add contact details', true)}</span></td><td>${cell('talent', i, 'name', 'Model name')}${rowX('talent', i)}</td></tr>`).join('');
  const client = s.client.map((r, i) => `<tr><td>${cell('client', i, 'label', 'Job Title')}</td><td>${cell('client', i, 'name', 'Name')}<span class="detail">${cell('client', i, 'detail', 'Add contact details', true)}</span>${rowX('client', i)}</td></tr>`).join('');
  const sched = s.schedule.map((r, i) => `<tr><td>${cell('schedule', i, 'time', 'Time')}</td><td>${cell('schedule', i, 'activity', 'Activity')}${rowX('schedule', i)}</td></tr>`).join('');
  const lunch = ed('f.catering', d.fields.catering, 'Lunch details');
  $('preview').innerHTML = `
  <div class="head"><img src="${esc(window.CALL_SHEET_LOGO || 'assets/call-sheet-logo.png')}" alt="Seventy7">${logoHtml(s)}</div>
  <h2 class="name">Call Sheet</h2>
  <p class="title">${ed('f.shootTitle', f.shootTitle, 'Shoot brief/title')} – ${ed('f.jobNumber', f.jobNumber, 'job number')}</p>
  <div class="kv"><span>Date</span><span>${esc(d.fields.dateDay)}<sup>${esc(d.fields.dateOrdinal)}</sup> ${esc(d.fields.dateMonthYear)}</span><span>Location</span><span>${ed('f.location', f.location, 'Address')}</span><span>Studio</span><span>${ed('f.studio', f.studio, '6 Set 2')}</span><span>Contact</span><span>${ed('f.producerContact', f.producerContact, 'Producer cell or Teams phone')}; ${esc(SETTINGS.productionEmail)}</span></div>
  <hr><h3>Call times:</h3>
  <div class="kv"><span>Crew</span><span>${ed('f.callCrew', f.callCrew, '9.00 am')}</span><span>Talent</span><span>${ed('f.callTalent', f.callTalent, '9.00 am')}</span><span>${ed('f.callClientLabel', f.callClientLabel, 'Client')}</span><span>${ed('f.callClient', f.callClient, '9.00 am')}</span></div>
  <p class="red">Everyone attending must sign in at the studio on arrival and sign out on departure.</p>
  <p>This is a fire safety measure and must be adhered to, please sign in as a visitor for your producer or account manager.</p>
  <hr><h3>Crew:</h3><table>${crew}</table>${addBtn('crew', 'Add crew')}
  <h3>Talent:</h3><table>${talent}</table>${addBtn('talent', 'Add talent')}
  <p>n.b. All models please come with seamless nude underwear and tidy nails (hands and toes).</p>
  <h3>${ed('f.clientHeading', f.clientHeading, 'CLIENT:')}</h3><table>${client}</table>${addBtn('client', 'Add client contact')}
  <h3>Point of contact:</h3><p class="redb">For any questions or issues on set please speak to your Producer.</p><p class="redb">For any equipment support, please speak to your Producer or the Studio Assistant.</p>
  <hr class="page"><h3>Shoot day schedule:</h3><table class="times">${sched}</table>${addBtn('schedule', 'Add schedule row')}
  <hr><h3>Shoot notes:</h3>
  <div class="kv wide"><span>Catering</span><span>${lunch}</span><span>Wrap</span><span>${ed('f.wrap', d.fields.wrap, 'Wrap time and details')}</span>
  <span>BTS + content</span><span>No behind-the-scenes, social or other content with any product or aspects of the shoot creative to be shared until the project is live. Please check with your producer or client contact for dates, or if you want to check whether any shots are safe to share.</span>
  <span>Health and Safety</span><span>Please report any accidents to the producer immediately.<br>If any hazardous situation is identified, please report this to the producer immediately and call a stop to any work that endangers the safety of yourself or others until it is resolved.<ul><li>Nearest Hospital: Chelsea and Westminster Hospital</li><li>Nearest Police: ${ed('f.police', f.police, 'Nearest police station')}</li><li>Non-emergency healthline: 111</li></ul>Any electrical equipment brought on set needs to be safety tagged and tested.</span></div>
  <hr class="page"><h3>Location:</h3>
  <div class="kv wide"><span>Public Transport:</span><span>We are based on Peterborough Road, a 15-minute walk from the District Line at Parsons Green Station or the overground at Imperial Wharf station, and a 10-minute walk from Southwestern Railway at Wandsworth Town Station.
  <img class="map" src="${window.CALL_SHEET_MAP_STUDIO || 'assets/map-studio.jpg'}" alt="Map showing the Seventy7 studio on Peterborough Road, near Hurlingham Park and the river"></span>
  <span>Driving:</span><span>Please note, the area is part of a ‘Clean Air Neighbourhood,’ if driving to the studios please refer to the map below. If you pass through the cameras shown you will receive a fine.<br>More information available here: <a href="https://www.lbhf.gov.uk/transport-and-roads/clean-air-neighbourhoods/south-fulham-clean-air-neighbourhood-project" target="_blank" rel="noopener">https://www.lbhf.gov.uk/transport-and-roads/clean-air-neighbourhoods/south-fulham-clean-air-neighbourhood-project</a>
  <img class="map" src="${window.CALL_SHEET_MAP_CLEAN_AIR || 'assets/map-clean-air.jpg'}" alt="South Fulham Clean Air Neighbourhood map showing entry points and traffic cameras"></span>
  <span>Parking:</span><span>Secure off-street parking is available on site for £20 per day.<br>If you have booked parking client service will share directions with you.</span></div>
  <footer><p><b>SEVENTY7 MANCHESTER LIMITED</b><br>St Thomas’s Parish Rooms, Niven Street, Manchester M12 6PQ, United Kingdom<br>Company Reg. No. 121 1027 Vat Reg. No. 150 2202 32</p>
  <p><b>SEVENTY7 LONDON LIMITED</b><br>Unit 16, The Piper Building, Peterborough Road, London SW6 3EF, United Kingdom<br>Company Reg. No. 840 9690 Vat Reg. No. 312 6204 50</p>
  <p><b>SEVENTY7 GROUP LIMITED</b><br>Company Reg. No. 100 94686 Vat Reg. No. 314 9383 94</p><p><b>SEVENTY7GROUP.COM</b></p></footer>`;
  updateCounts();
}
const blanks = () => $('preview').querySelectorAll('.ed.empty:not(.opt), .logo-slot.empty').length;
function updateCounts() {
  const left = blanks();
  $('leftCount').textContent = left ? `${left} ${left === 1 ? 'item' : 'items'} still to fill` : 'Everything is filled';
  $('leftCount').classList.toggle('ok', !left);
  $('readyState').textContent = left ? `Nearly ready: ${left} to fill` : 'Ready to send';
  if (state.sheet) $('facts').innerHTML = factsHtml(state.sheet);
}
// Keep the side form in step with edits made on the sheet, without redrawing the sheet.
function syncForm(path, value) {
  const [a, b, c] = path.split('.');
  const el = a === 'f' ? document.querySelector(`#editor [data-f="${b}"]`) : document.querySelector(`#editor [data-list="${a}"][data-i="${b}"][data-k="${c}"]`);
  if (el && el.value !== value) el.value = value;
  if (a === 'f') { const lab = el?.closest('label')?.querySelector('.src'); if (lab) lab.textContent = ''; }
}
function setPath(path, value) {
  const s = state.sheet, [a, b, c] = path.split('.');
  if (a === 'f') { s.f[b] = value; if (s.src) delete s.src[b]; }
  else if (s[a]?.[+b]) s[a][+b][c] = value;
}

/* ---------- Drafts: saved to the server, with a local copy ---------- */
function writeDraft() {
  clearTimeout(state.saveTimer); state.saveTimer = 0;
  if (!state.dirty || !state.sheet) return;
  state.dirty = false;
  const s = { ...state.sheet, savedAt: new Date().toISOString() };
  try { localStorage.setItem(LOCAL_KEY(s.key), JSON.stringify(s)); } catch {}
  if (DEMO || !state.api) { $('draftState').textContent = 'Draft saved in this browser'; return; }
  state.api(`/api/draft?key=${encodeURIComponent(s.key)}`, { method: 'PUT', body: s })
    .then(() => { $('draftState').textContent = 'Draft saved'; })
    .catch(() => { $('draftState').textContent = 'Saved in this browser only, the server could not be reached'; });
}
function writeDraftSoon() { if (state.dirty) { clearTimeout(state.saveTimer); writeDraft(); } }
function saveDraft() { state.dirty = true; clearTimeout(state.saveTimer); state.saveTimer = setTimeout(writeDraft, 800); }
async function loadDraft(key) {
  let local = null; try { local = JSON.parse(localStorage.getItem(LOCAL_KEY(key)) || 'null'); } catch {}
  if (DEMO || !state.api) return local;
  try { const r = await state.api(`/api/draft?key=${encodeURIComponent(key)}`); const remote = r.draft ? JSON.parse(r.draft.json) : null; return [remote, local].filter(Boolean).sort((a, b) => (b.savedAt || '').localeCompare(a.savedAt || ''))[0] || null; }
  catch { return local; }
}

/* ---------- Export ---------- */
let templateBytes = null;
async function template() {
  if (templateBytes) return templateBytes;
  if (window.CALL_SHEET_TEMPLATE_B64) templateBytes = Uint8Array.from(atob(window.CALL_SHEET_TEMPLATE_B64), c => c.charCodeAt(0));
  else { const r = await fetch('assets/call-sheet-template.docx?v=5'); if (!r.ok) throw Error('The call sheet template could not be loaded.'); templateBytes = await r.arrayBuffer(); }
  return templateBytes;
}
async function saveFile(blob, name) {
  const host = window.claude?.use ? await window.claude.use('downloads') : null;
  if (host) { await host.save({ filename: name, data: blob }); return; }
  const url = URL.createObjectURL(blob);
  const a = Object.assign(document.createElement('a'), { href: url, download: name });
  document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 2000);
}
function fileName(sheet) { const s = sheet.f; return `Call Sheet - ${[s.shootTitle, s.jobNumber].filter(x => x?.trim()).join(' ').replace(/[\\/:*?"<>|]+/g, '-')} - ${s.date}.docx`; }
async function download() {
  writeDraft();
  const left = blanks(), name = fileName(state.sheet);
  $('exportMsg').textContent = 'Building the Word file…';
  try {
    await saveFile(await buildCallSheetDocx(await template(), await wordData(state.sheet)), name);
    $('exportMsg').textContent = left ? `Downloaded. ${left} highlighted ${left === 1 ? 'item is' : 'items are'} still blank.` : 'Downloaded.';
  } catch (e) { $('exportMsg').textContent = `Download did not complete${e?.message ? ': ' + e.message : '.'}`; }
}


/* ---------- Outlook ---------- */
const mailSubject = s => `Call sheet: ${s.f.shootTitle} – JN ${s.f.jobNumber} – ${longDate(s.f.date, true)}`;
function mailBody(s, url) {
  const f = s.f;
  return `Hi all,\n\nHere is the call sheet for ${f.shootTitle} (JN ${f.jobNumber}) on ${longDate(f.date, true)}:\n${url}\n\nCrew call: ${f.callCrew}\nStudio: ${f.studio || 'TBC'}\nLocation: ${f.location || 'TBC'}\n\nPlease sign in at the studio on arrival and sign out on departure.\n\nThanks`;
}
// Everyone on the sheet who has an email, apart from the producer, who sends it: addresses typed on the sheet,
// plus WorkBook (or freelancer sheet) emails for the people named on it.
function recipients(s) {
  const j = shoot(s.jobId, s.f.date);
  const skip = new Set([SETTINGS.productionEmail, j?.producer?.email].filter(Boolean).map(e => e.toLowerCase()));
  const found = [], seen = new Set();
  const add = e => { const k = e.toLowerCase(); if (!seen.has(k) && !skip.has(k)) { seen.add(k); found.push(e); } };
  const rows = [...s.crew.filter(r => !/^production$/i.test((r.label || '').trim())), ...s.talent, ...s.client];
  (rows.flatMap(r => [r.name, r.detail]).join(' ').match(/[\w.+'-]+@[\w-]+(\.[\w-]+)+/g) || []).forEach(add);
  if (j) {
    const named = rows.map(r => (r.name || '').toLowerCase()).join(' | ');
    [...(j.crew || []), j.clientServices, j.clientContact].forEach(p => { if (p?.email && p.name && named.includes(p.name.toLowerCase())) add(p.email); });
  }
  return found;
}
const DEMO_LINK = 'https://europe-west2-seventy7-daily-schedule-prod.cloudfunctions.net/callSheetApi/s/sample-link-only';
// Each call sheet has one fixed download link. It is fetched when the sheet opens, so the button can open Outlook straight away.
const shareLinks = {};
function shareLink(key) {
  if (DEMO || !state.api) return Promise.resolve(DEMO_LINK);
  return shareLinks[key] ||= state.api(`/api/share?key=${encodeURIComponent(key)}`).then(r => r.url).catch(e => { delete shareLinks[key]; throw e; });
}
async function toBase64(blob) {
  const bytes = new Uint8Array(await blob.arrayBuffer()); let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}
// Opens a new Outlook email (the Mac's mail app) with the subject, message and a link to the call sheet.
// The latest version of the sheet is uploaded behind that link, so re-sending after edits keeps the same link up to date.
// Default: Outlook's own link (ms-outlook://emails/new) opens the Outlook app whatever the Mac's
// default mail app is. useMailto = true falls back to the default mail app.
// Outlook reads the body as HTML, so lines are joined with <br>.
const htmlLines = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').split('\n').join('<br>');
async function outlookDraft(useMailto) {
  writeDraft();
  const s = state.sheet, msg = $('exportMsg');
  let url;
  try { url = await shareLink(s.key); }
  catch (e) { msg.textContent = `The call sheet link could not be made${e?.message ? ': ' + e.message : '.'} Please try again.`; return; }
  const to = recipients(s).map(encodeURIComponent).join(','), subject = encodeURIComponent(mailSubject(s)), text = mailBody(s, url);
  const href = useMailto === true
    ? `mailto:${to}?subject=${subject}&body=${encodeURIComponent(text)}`
    : `ms-outlook://emails/new?to=${to.replace(/%40/g, '@')}&subject=${subject}&body=${encodeURIComponent(htmlLines(text))}`;
  const a = Object.assign(document.createElement('a'), { href });
  document.body.append(a); a.click(); a.remove();
  if (DEMO || !state.api) { msg.textContent = 'Outlook is open with the email and a sample link. On the live site the link downloads this call sheet.'; return; }
  msg.textContent = 'Outlook is open. Putting the latest call sheet behind the link…';
  try {
    const docx = await buildCallSheetDocx(await template(), await wordData(s));
    await state.api(`/api/share?key=${encodeURIComponent(s.key)}`, { method: 'PUT', body: { name: fileName(s), b64: await toBase64(docx) } });
    msg.textContent = 'Ready. The link in the email downloads this call sheet. Check the recipients and send.';
  } catch (e) { msg.textContent = `Outlook is open, but the call sheet could not be uploaded${e?.message ? ': ' + e.message : '.'} Click Open in Outlook again before sending.`; }
}

/* ---------- Events ---------- */
function bind() {
  const pk = document.querySelector('.pickers');
  pk.addEventListener('click', e => {
    e.stopPropagation();
    const li = e.target.closest('li[role=option]'); if (li) { choose(li.closest('ul').id.slice(5), li.dataset.v); return; }
    const b = e.target.closest('.pill'); if (b && !b.disabled) openMenu(b.id.slice(4));
  });
  pk.addEventListener('input', e => { if (e.target.id === 'menuSearch') { $('list-client').innerHTML = optionItems('client', options('client'), e.target.value); highlight('client', 0); } });
  pk.addEventListener('keydown', e => {
    const k = state.open;
    if (!k) { if ((e.key === 'ArrowDown') && e.target.classList.contains('pill')) { e.preventDefault(); openMenu(e.target.id.slice(4)); } return; }
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); highlight(k, (state.active ?? -1) + (e.key === 'ArrowDown' ? 1 : -1)); }
    else if (e.key === 'Enter') { const li = document.querySelector(`#list-${k} li.active`); if (li) { e.preventDefault(); choose(k, li.dataset.v); } }
    else if (e.key === 'Escape') { e.preventDefault(); state.open = null; renderPickers(); $('btn-' + k).focus(); }
  });
  document.addEventListener('click', e => { if (state.open && !e.target.closest('.pickers')) { state.open = null; renderPickers(); } });
  $('refreshBtn').onclick = () => loadJobs(true);
  const ed = $('editor');
  ed.addEventListener('submit', e => e.preventDefault());
  ed.addEventListener('input', e => {
    const t = e.target, s = state.sheet; if (!s) return;
    if (t.dataset.f) { s.f[t.dataset.f] = t.value; if (t.dataset.f === 'cateringFor' || t.dataset.f === 'lunchTime') delete s.f.catering; if (s.src) delete s.src[t.dataset.f]; const lab = t.closest('label')?.querySelector('.src'); if (lab) lab.textContent = ''; }
    else if (t.dataset.list) { s[t.dataset.list][+t.dataset.i][t.dataset.k] = t.value; }
    else return;
    renderPreview(); saveDraft();
  });
  ed.addEventListener('change', e => { if (e.target.tagName === 'SELECT') e.target.dispatchEvent(new Event('input', { bubbles: true })); });
  ed.addEventListener('click', e => {
    const s = state.sheet; if (!s) return;
    const del = e.target.closest('[data-del]'), add = e.target.closest('[data-add]');
    if (del) { s[del.dataset.del].splice(+del.dataset.i, 1); renderEditor(); saveDraft(); }
    if (add) {
      const list = add.dataset.add; s[list].push(Object.fromEntries(LIST_FIELDS[list].map(([k]) => [k, ''])));
      renderEditor(); saveDraft();
      const inputs = $('list-' + list).querySelectorAll('input'); inputs[inputs.length - LIST_FIELDS[list].length]?.focus();
    }
    if (e.target.id === 'pullCrew') {
      const fresh = fromJob(shoot(s.jobId, s.f.date), s.f.date);
      const extra = s.crew.filter(r => !fresh.crew.some(n => n.label === r.label));
      s.crew = [...fresh.crew.map(r => { const old = s.crew.find(o => o.label === r.label); return { ...r, detail: r.detail || old?.detail || '' }; }), ...extra];
      for (const k of ['studio', 'location', 'producerContact', 'callCrew', 'callTalent', 'callClient']) s.f[k] = fresh.f[k];
      s.wbSnapshot = fresh.wbSnapshot; renderEditor(); saveDraft();
    }
  });
  const pv = $('preview');
  pv.addEventListener('input', e => {
    const el = e.target.closest('.ed'); if (!el || !state.sheet) return;
    let v = el.textContent.replace(/\u00a0/g, ' ').replace(/\n$/, '');
    if (!v.trim()) { v = ''; if (el.innerHTML) el.innerHTML = ''; }
    setPath(el.dataset.p, v);
    el.classList.toggle('empty', !v); if (v) el.classList.remove('opt'); else if (/\.detail$/.test(el.dataset.p)) el.classList.add('opt');
    syncForm(el.dataset.p, v); updateCounts(); saveDraft();
  });
  pv.addEventListener('keydown', e => {
    const el = e.target.closest('.ed'); if (!el) return;
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); el.blur(); }
    if (e.key === 'Escape') el.blur();
  });
  pv.addEventListener('paste', e => {
    if (!e.target.closest('.ed')) return;
    e.preventDefault();
    document.execCommand('insertText', false, (e.clipboardData?.getData('text/plain') || '').replace(/\r/g, ''));
  });
  pv.addEventListener('focusout', e => { if (e.target.closest('.ed')) writeDraftSoon(); });
  pv.addEventListener('click', e => {
    const s = state.sheet; if (!s) return;
    if (e.target.closest('.logo-slot')) { $('logoFile').click(); return; }
    const del = e.target.closest('.row-x'), add = e.target.closest('.row-add');
    if (del) { s[del.dataset.del].splice(+del.dataset.i, 1); renderEditor(); saveDraft(); }
    if (add) {
      const list = add.dataset.add; s[list].push(Object.fromEntries(LIST_FIELDS[list].map(([k]) => [k, ''])));
      renderEditor(); saveDraft();
      pv.querySelector(`.ed[data-p^="${list}.${s[list].length - 1}."]`)?.focus();
    }
  });
  $('resetBtn').onclick = () => {
    const sh = shoot(state.jobId, state.date); if (!sh) return;
    try { localStorage.removeItem(LOCAL_KEY(jobKey(sh))); } catch {}
    state.sheet = fromJob(sh, sh.date); state.dirty = true; writeDraft();
    $('draftState').textContent = ''; renderEditor();
  };
  $('logoFile').onchange = e => { addLogo(e.target.files[0]); e.target.value = ''; };
  $('downloadBtn').onclick = download;
  $('outlookBtn').onclick = () => outlookDraft(false);
  $('mailtoBtn').onclick = () => outlookDraft(true);
  if (window.claude) $('printBtn').hidden = true;
  $('printBtn').onclick = () => window.print();
  addEventListener('pagehide', writeDraft);
}

async function main() {
  bind();
  if (DEMO) { $('app').hidden = false; $('demoNote').hidden = false; $('signOut').hidden = true; }
  else await connect();
  renderPickers();
  await loadJobs();
}
main();
