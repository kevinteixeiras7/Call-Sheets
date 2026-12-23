// WorkBook extraction for call sheets.
// Uses only endpoints already proven by Daily Schedule (weekly schedule, tasks,
// task -> job link, jobs) plus the documented GET /resource/{Id} for contact details.
const BASE = 'https://seventy7.workbook.net/api';

export async function mapLimit(items, limit, fn) {
  const out = new Array(items.length); let next = 0;
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, async () => { while (next < items.length) { const i = next++; out[i] = await fn(items[i]); } }));
  return out;
}

export function workbookClient(key, fetchImpl = fetch) {
  return async function request(path, body) {
    const res = await fetchImpl(BASE + path, {
      method: body ? 'POST' : 'GET',
      headers: { Authorization: `Bearer ${String(key).trim()}`, Accept: 'application/json', ...(body ? { 'Content-Type': 'application/json' } : {}) },
      ...(body ? { body: JSON.stringify(body) } : {}), redirect: 'error', signal: AbortSignal.timeout(45000)
    });
    if (!res.ok) throw Error(`WorkBook request failed (${res.status}) for ${path.split('?')[0]}.`);
    return res.json();
  };
}

// Role and on-set rules match Daily Schedule's placement rules.
export function taskRole(taskName = '', dept = '') {
  const t = taskName.toLowerCase();
  if (/model|talent/.test(t) && !/model shoot|model stills|model -|on model/.test(t)) return 'talent';
  if (/assistant|digi|set build/.test(t)) return 'assistant';
  if (/photograph/.test(t)) return 'photographer';
  if (/video/.test(t)) return 'videographer';
  if (/stylist|styling/.test(t)) return 'stylist';
  if (/art direct/.test(t)) return 'artDirector';
  if (/hair|makeup|hmu|groom/.test(t)) return 'hmu';
  return { photography: 'photographer', videography: 'videographer', styling: 'stylist', 'art direction': 'artDirector' }[dept.toLowerCase()] || 'other';
}
export function taskCategory(v = '') {
  const t = v.toLowerCase();
  if (/pack\s*down/.test(t)) return 'Pack Down'; if (/set\s*build|prep|pre[- ]?light/.test(t)) return 'Prep';
  if (/creative|campaign|video/.test(t)) return 'Creative'; if (/model|fashion/.test(t)) return 'Model';
  if (/still|flat\s?lay|360|product/.test(t)) return 'Stills'; return 'Shoot';
}
export function isOnSet(name = '') {
  return !/retouch|editing|image processing|amends|outputs|\bqa\b|colour match|copy|concept|wardrobe audit|packing|unpack|meeting|catch up|manager|brand bible|content curation|holiday|illness|\blocation\b/i.test(name)
    && /model|stills?|creative|video|photograph|stylist|styling|art direct|pre[- ]?light|set\s*build|pack\s*down|prep|hair|makeup|hmu|assist|shoot|digi/i.test(name);
}

// "2026-12-18T08:30:00" -> "8.30 am"; midnight or date-only values give null.
export function clockOf(value, date) {
  const m = String(value || '').match(/^(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2})/);
  if (!m || m[1] !== date || (m[2] === '00' && m[3] === '00')) return null;
  const h = +m[2], mm = m[3];
  return `${h % 12 || 12}.${mm} ${h < 12 ? 'am' : 'pm'}`;
}
const minutes = clock => { const m = clock.match(/^(\d+)\.(\d{2}) (am|pm)$/); return m ? ((+m[1] % 12) + (m[3] === 'pm' ? 12 : 0)) * 60 + +m[2] : 0; };

function person(resource, id) {
  if (!resource) return null;
  const phone = resource.CellPhone || resource.Phone1 || resource.Phone2 || '';
  return { id, name: resource.Name || resource.EmployeeName || '', title: resource.Title || '', email: resource.Email || '', phone };
}

const addDays = (d, n) => { const x = new Date(d + 'T12:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
const daysBetween = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5) + 1;

/**
 * Every client job scheduled in WorkBook between start and end, with the
 * information for each shoot day. roster: [{id,name,dept,end?}] (Daily Schedule's roster).
 * Returns [{jobId, jobName, client, producer, clientServices, clientContact, days:[{date, category, crew, callCrew, taskNames}]}]
 */
export async function scheduledJobs(request, roster, start, end) {
  const active = roster.filter(p => p.active !== false && (!p.end || p.end >= start));
  const [weekly, taskLists] = await Promise.all([
    request('/schedule/weekly/visualization/data', { ResourceIds: active.map(p => p.id), Date: start, PeriodType: 1, Interval: daysBetween(start, end), OnlyApprovedBookings: false, InactiveScheduleEstimation: false }),
    mapLimit(active, 4, p => request('/tasks?' + new URLSearchParams({ ResourceId: p.id, Start: start, End: end, IncludeExpiredTasks: 'true', IncludeFutureTasks: 'true' })))
  ]);
  if (!Array.isArray(weekly) || taskLists.some(l => !Array.isArray(l))) throw Error('WorkBook returned an invalid booking list.');
  const tasks = new Map(taskLists.flat().map(t => [t.Id, t]));
  const people = new Map(active.map(p => [p.id, p]));
  const rows = [];
  for (const emp of weekly) {
    const who = people.get(emp.Employee?.Id); if (!who) continue;
    for (const day of Object.values(emp.Data || {})) {
      const date = String(day.FromDate || '').slice(0, 10);
      if (date < start || date > end) continue;
      for (const d of day.Details || []) {
        if (!d.TaskId || Number(d.Hours || 0) <= 0) continue;
        const task = tasks.get(d.TaskId); if (!task || !isOnSet(task.TaskName)) continue;
        rows.push({ date, resourceId: who.id, name: who.name, dept: who.dept, taskId: task.Id, taskName: task.TaskName, start: task.Start || task.StartDate, hours: Number(d.Hours) });
      }
    }
  }
  const taskIds = [...new Set(rows.map(r => r.taskId))];
  const links = new Map(await mapLimit(taskIds, 6, async id => { const l = await request(`/task/${id}/jobid`); return [id, l?.JobId]; }));
  const jobIds = [...new Set([...links.values()].filter(Number.isSafeInteger))];
  const jobs = new Map();
  for (let i = 0; i < jobIds.length; i += 75) {
    const list = await request('/jobs?' + new URLSearchParams({ JobIds: JSON.stringify(jobIds.slice(i, i + 75)) }));
    for (const j of Array.isArray(list) ? list : []) jobs.set(j.Id, j);
  }
  const client = j => j?.CustomerName && !/^[·.]/.test(j.CustomerName); // drop internal jobs (holiday etc.)
  const ids = new Set(rows.filter(r => client(jobs.get(links.get(r.taskId)))).map(r => r.resourceId));
  for (const j of jobs.values()) if (client(j)) for (const k of ['ResponsibleId', 'JobResponsibleId', 'ContactId']) if (Number.isSafeInteger(j[k]) && j[k] > 0) ids.add(j[k]);
  const resources = new Map(await mapLimit([...ids], 6, async id => { try { return [id, await request(`/resource/${id}`)]; } catch { return [id, null]; } }));

  const out = [];
  for (const jobId of jobIds) {
    const job = jobs.get(jobId); if (!client(job)) continue;
    const mine = rows.filter(r => links.get(r.taskId) === jobId);
    const days = [...new Set(mine.map(r => r.date))].sort().map(date => {
      const today = mine.filter(r => r.date === date), crew = new Map();
      for (const r of today) {
        const role = taskRole(r.taskName, r.dept), key = role + '|' + r.resourceId;
        if (!crew.has(key)) crew.set(key, { role, ...(person(resources.get(r.resourceId), r.resourceId) || { id: r.resourceId, email: '', phone: '' }), name: r.name, task: r.taskName });
      }
      const starts = today.map(r => clockOf(r.start, date)).filter(Boolean).sort((a, b) => minutes(a) - minutes(b));
      return { date, category: taskCategory(today.map(r => r.taskName).join(' ')), taskNames: [...new Set(today.map(r => r.taskName))], crew: [...crew.values()], callCrew: starts[0] || null };
    });
    out.push({
      jobId, jobName: job.JobName || '', client: job.CustomerName,
      producer: person(resources.get(job.ResponsibleId), job.ResponsibleId),
      clientServices: person(resources.get(job.JobResponsibleId), job.JobResponsibleId),
      clientContact: person(resources.get(job.ContactId), job.ContactId),
      days
    });
  }
  return out.sort((a, b) => a.client.localeCompare(b.client) || a.jobName.localeCompare(b.jobName));
}
export { addDays };

// The list looks one week ahead. Two weeks while the tool is being tested, until 28 December 2026.
export const daysAhead = today => today < '2026-12-28' ? 14 : 7;

// Studio room and assistants from Daily Schedule's own placement and rota.
export function placementFor(live, rota, date, jobId) {
  const shoots = (live?.shoots || []).filter(s => s.date === date && s.jobId === jobId);
  let room = null;
  for (const s of shoots) { const e = live.edits?.[s.id]; const loc = e && e.location !== undefined ? e.location : s.location; if (loc) { room = loc; break; } }
  const a = live?.assistants?.[date] ?? rota?.days?.[date] ?? {};
  return { room, assistants: { am: a.am || '', pm: a.pm || '' } };
}
