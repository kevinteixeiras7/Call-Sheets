import { onRequest } from 'firebase-functions/v2/https';
import { initializeApp } from 'firebase-admin/app';
import { getAuth } from 'firebase-admin/auth';
import { getDatabase } from 'firebase-admin/database';
import { workbookClient, scheduledJobs, placementFor, addDays } from './workbook.mjs';

initializeApp({ databaseURL: 'https://seventy7-daily-schedule-prod-default-rtdb.europe-west1.firebasedatabase.app' });
const OWNERS = new Set(['kevin.teixeira@seventy7group.com', 'kevinlester002@gmail.com']);
// localhost:5178 is for trying live data on Kevin's Mac before the site is published.
const ORIGINS = new Set(['https://kevinteixeiras7.github.io', 'http://localhost:5178']);
const CACHE_MS = 10 * 60 * 1000;
const todayLondon = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/London' }).format(new Date());
const draftKey = v => /^\d{1,9}_\d{4}-\d{2}-\d{2}$/.test(v) ? v : null;

export const callSheetApi = onRequest({ region: 'europe-west2', timeoutSeconds: 300, memory: '512MiB', maxInstances: 2, concurrency: 10, invoker: 'public', secrets: ['DAILY_SCHEDULE_WORKBOOK_TOKEN'] }, async (req, res) => {
  const origin = req.get('Origin');
  res.set('Vary', 'Origin'); res.set('Cache-Control', 'private, no-store');
  if (ORIGINS.has(origin)) { res.set('Access-Control-Allow-Origin', origin); res.set('Access-Control-Allow-Methods', 'GET, PUT, OPTIONS'); res.set('Access-Control-Allow-Headers', 'Authorization, Content-Type'); }
  if (req.method === 'OPTIONS') return res.status(ORIGINS.has(origin) ? 204 : 403).send('');
  try {
    const token = req.get('Authorization')?.match(/^Bearer (.+)$/)?.[1];
    if (!token) return res.status(401).json({ error: 'Sign in to use Call Sheets.' });
    let user; try { user = await getAuth().verifyIdToken(token, true); } catch { return res.status(401).json({ error: 'Please sign in again.' }); }
    if (!user.email_verified || user.firebase?.sign_in_provider !== 'google.com' || !OWNERS.has(user.email?.toLowerCase())) return res.status(403).json({ error: 'This account does not have access to Call Sheets.' });
    if (req.method !== 'GET' && !ORIGINS.has(origin)) return res.status(403).json({ error: 'Request not supported.' });
    const db = getDatabase();
    const path = req.path, q = req.query || {};

    // Every client job scheduled in WorkBook from today to one week ahead.
    if (path === '/api/jobs' && req.method === 'GET') {
      const today = todayLondon(), start = today, end = addDays(today, 7);
      const cacheRef = db.ref('callSheets/cache/jobs');
      const cached = (await cacheRef.get()).val();
      let data = cached && cached.start === start && q.refresh !== '1' && Date.now() - Date.parse(cached.extractedAt) < CACHE_MS ? cached : null;
      if (!data) {
        const config = JSON.parse((await db.ref('dailySchedule/sourceConfig').get()).val() || '{}');
        if (!Array.isArray(config.roster)) throw Object.assign(Error('The resource roster is not configured.'), { status: 503 });
        const jobs = await scheduledJobs(workbookClient(process.env.DAILY_SCHEDULE_WORKBOOK_TOKEN), config.roster, start, end);
        data = { start, end, extractedAt: new Date().toISOString(), jobs };
        await cacheRef.set(data);
      }
      // Room and studio assistants are read from Daily Schedule at request time, so moves show straight away.
      const [live, rota] = await Promise.all([db.ref('dailySchedule/live').get(), db.ref('dailySchedule/rota').get()]);
      const jobs = (data.jobs || []).map(j => ({ ...j, days: (j.days || []).map(d => ({ ...d, ...placementFor(live.val(), rota.val(), d.date, j.jobId) })) }));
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
    return res.status(404).json({ error: 'Not found.' });
  } catch (error) {
    console.error('Call Sheets request failed', error?.message);
    return res.status(error.status || 502).json({ error: error.status ? error.message : 'WorkBook could not be reached. Please try again.' });
  }
});
