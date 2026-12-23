import { onRequest } from 'firebase-functions/v2/https';
import { initializeApp } from 'firebase-admin/app';
import { getAuth } from 'firebase-admin/auth';
import { getDatabase } from 'firebase-admin/database';
import { randomBytes } from 'node:crypto';
import { workbookClient, scheduledJobs, placementFor, addDays, daysAhead } from './workbook.mjs';
import { freelancerEmails, addFreelancerEmails } from './freelancers.mjs';

initializeApp({ databaseURL: 'https://seventy7-daily-schedule-prod-default-rtdb.europe-west1.firebasedatabase.app' });
const OWNERS = new Set(['kevin.teixeira@seventy7group.com', 'kevinlester002@gmail.com']);
// Any Seventy7 Google Workspace account can make call sheets (producers), plus the owners above.
const allowed = email => OWNERS.has(email) || /^[^@\s]+@seventy7group\.com$/.test(email);
// localhost:5178 is for trying live data on Kevin's Mac before the site is published.
const ORIGINS = new Set(['https://kevinteixeiras7.github.io', 'http://localhost:5178']);
const CACHE_MS = 10 * 60 * 1000;
const todayLondon = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/London' }).format(new Date());
const PUBLIC_BASE = 'https://europe-west2-seventy7-daily-schedule-prod.cloudfunctions.net/callSheetApi/s/';
const SHARE_DAYS = 45;
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const draftKey = v => /^\d{1,9}_\d{4}-\d{2}-\d{2}$/.test(v) ? v : null;

export const callSheetApi = onRequest({ region: 'europe-west2', timeoutSeconds: 300, memory: '512MiB', maxInstances: 2, concurrency: 10, invoker: 'public', secrets: ['DAILY_SCHEDULE_WORKBOOK_TOKEN'] }, async (req, res) => {
  const origin = req.get('Origin');
  res.set('Vary', 'Origin'); res.set('Cache-Control', 'private, no-store');
  if (ORIGINS.has(origin)) { res.set('Access-Control-Allow-Origin', origin); res.set('Access-Control-Allow-Methods', 'GET, PUT, OPTIONS'); res.set('Access-Control-Allow-Headers', 'Authorization, Content-Type'); }
  if (req.method === 'OPTIONS') return res.status(ORIGINS.has(origin) ? 204 : 403).send('');
  // Public call sheet links sent in emails: anyone with the unguessable link can download that one call sheet.
  const shared = req.path.match(/^\/s\/([A-Za-z0-9_-]{22})(?:\.docx)?$/);
  if (shared && req.method === 'GET') {
    try {
      const doc = (await getDatabase().ref('callSheets/shared/' + shared[1]).get()).val();
      if (!doc?.b64 || Date.parse(doc.expiresAt) < Date.now()) return res.status(404).type('text/plain').send('This call sheet link has expired or no longer exists. Please ask your Seventy7 producer for the latest call sheet.');
      const name = String(doc.name || 'Call Sheet.docx');
      res.set('Content-Type', DOCX);
      res.set('Content-Disposition', `attachment; filename="${name.replace(/[^\x20-\x7e]|"/g, '-')}"; filename*=UTF-8''${encodeURIComponent(name)}`);
      res.set('X-Robots-Tag', 'noindex');
      return res.send(Buffer.from(doc.b64, 'base64'));
    } catch (error) { console.error('Shared call sheet failed', error?.message); return res.status(502).type('text/plain').send('The call sheet could not be loaded. Please try again.'); }
  }
  try {
    const token = req.get('Authorization')?.match(/^Bearer (.+)$/)?.[1];
    if (!token) return res.status(401).json({ error: 'Sign in to use Call Sheets.' });
    let user; try { user = await getAuth().verifyIdToken(token, true); } catch { return res.status(401).json({ error: 'Please sign in again.' }); }
    if (!user.email_verified || user.firebase?.sign_in_provider !== 'google.com' || !allowed(String(user.email || '').toLowerCase())) return res.status(403).json({ error: 'This account does not have access to Call Sheets.' });
    if (req.method !== 'GET' && !ORIGINS.has(origin)) return res.status(403).json({ error: 'Request not supported.' });
    const db = getDatabase();
    const path = req.path, q = req.query || {};

    // Every client job scheduled in WorkBook from today to one week ahead (daysAhead).
    if (path === '/api/jobs' && req.method === 'GET') {
      const today = todayLondon(), start = today, end = addDays(today, daysAhead(today));
      const cacheRef = db.ref('callSheets/cache/jobs');
      const cached = (await cacheRef.get()).val();
      let data = cached && cached.start === start && cached.end === end && q.refresh !== '1' && Date.now() - Date.parse(cached.extractedAt) < CACHE_MS ? cached : null;
      if (!data) {
        const config = JSON.parse((await db.ref('dailySchedule/sourceConfig').get()).val() || '{}');
        if (!Array.isArray(config.roster)) throw Object.assign(Error('The resource roster is not configured.'), { status: 503 });
        const jobs = await scheduledJobs(workbookClient(process.env.DAILY_SCHEDULE_WORKBOOK_TOKEN), config.roster, start, end);
        data = { start, end, extractedAt: new Date().toISOString(), jobs };
        await cacheRef.set(data);
      }
      // Room and studio assistants are read from Daily Schedule at request time, so moves show straight away.
      const [live, rota] = await Promise.all([db.ref('dailySchedule/live').get(), db.ref('dailySchedule/rota').get()]);
      const placed = (data.jobs || []).map(j => ({ ...j, days: (j.days || []).map(d => ({ ...d, ...placementFor(live.val(), rota.val(), d.date, j.jobId) })) }));
      // Crew emails WorkBook lacks come from the freelancer bookings sheet.
      const jobs = addFreelancerEmails(placed, await freelancerEmails());
      return res.json({ ...data, jobs });
    }
    if (path === '/api/draft') {
      const key = draftKey(String(q.key || ''));
      if (!key) return res.status(400).json({ error: 'Unknown call sheet.' });
      const ref = db.ref('callSheets/drafts/' + key);
      if (req.method === 'GET') return res.json({ draft: (await ref.get()).val() });
      if (req.method === 'PUT') {
        const body = JSON.stringify(req.body || {});
        if (body.length > 200000) return res.status(413).json({ error: 'This call sheet is too large to save.' });
        await ref.set({ json: body, savedAt: new Date().toISOString(), savedBy: user.email });
        return res.json({ ok: true });
      }
    }
    // One stable link per call sheet: the email carries the link, and re-sharing updates the file behind it.
    if (path === '/api/share') {
      const key = draftKey(String(q.key || ''));
      if (!key) return res.status(400).json({ error: 'Unknown call sheet.' });
      const idRef = db.ref('callSheets/shareIds/' + key);
      let id = (await idRef.get()).val();
      if (!id) { id = randomBytes(16).toString('base64url'); await idRef.set(id); }
      if (req.method === 'PUT') {
        const b64 = String(req.body?.b64 || ''), name = String(req.body?.name || 'Call Sheet.docx').slice(0, 180);
        if (!b64 || b64.length > 4_000_000 || !/^[A-Za-z0-9+/=]+$/.test(b64)) return res.status(413).json({ error: 'This call sheet could not be shared.' });
        const shootDate = key.split('_')[1];
        const expiresAt = new Date(Date.parse(shootDate + 'T00:00:00Z') + SHARE_DAYS * 86400000).toISOString();
        await db.ref('callSheets/shared/' + id).set({ b64, name, key, updatedAt: new Date().toISOString(), updatedBy: user.email, expiresAt });
      }
      return res.json({ url: PUBLIC_BASE + id });
    }
    return res.status(404).json({ error: 'Not found.' });
  } catch (error) {
    console.error('Call Sheets request failed', error?.message);
    return res.status(error.status || 502).json({ error: error.status ? error.message : 'WorkBook could not be reached. Please try again.' });
  }
});
