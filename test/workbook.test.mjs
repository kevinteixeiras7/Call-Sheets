import { test } from 'node:test';
import assert from 'node:assert/strict';
import { scheduledJobs, placementFor, clockOf, taskRole, daysAhead } from '../functions/workbook.mjs';

const date = '2026-12-18';
function fakeWorkBook() {
  const calls = [];
  const request = async (path, body) => {
    calls.push(path);
    if (path === '/schedule/weekly/visualization/data') return [
      { Employee: { Id: 1 }, Data: { a: { FromDate: date + 'T00:00:00', Details: [{ TaskId: 11, Hours: 8 }, { TaskId: 99, Hours: 2 }] } } },
      { Employee: { Id: 2 }, Data: { a: { FromDate: date + 'T00:00:00', Details: [{ TaskId: 12, Hours: 8 }] } } },
      { Employee: { Id: 3 }, Data: { a: { FromDate: date + 'T00:00:00', Details: [{ TaskId: 13, Hours: 4 }] } } }
    ];
    if (path.startsWith('/tasks?')) {
      const id = +new URLSearchParams(path.split('?')[1]).get('ResourceId');
      return { 1: [{ Id: 11, TaskName: 'Model - Photography', Start: date + 'T08:30:00' }, { Id: 99, TaskName: 'Retouching', Start: date }], 2: [{ Id: 12, TaskName: 'Model - Stylist', Start: date + 'T09:00:00' }], 3: [{ Id: 13, TaskName: 'Holiday shoot prep', Start: date }] }[id];
    }
    if (path.startsWith('/task/')) return { Id: +path.split('/')[2], JobId: path.includes('/13/') ? 900 : 15420 };
    if (path.startsWith('/jobs?')) return [{ Id: 15420, JobName: 'AW27 Knitwear', CustomerName: 'Northbank', ResponsibleId: 50, JobResponsibleId: 51, ContactId: 60 }, { Id: 900, JobName: 'Holiday', CustomerName: '· Holiday' }];
    if (path.startsWith('/resource/')) {
      const id = +path.split('/')[2];
      return { 1: { Name: 'Sam', CellPhone: '0771' }, 2: { Name: 'Priya', Email: 'p@x' }, 50: { Name: 'Lena', Title: 'Producer', CellPhone: '0772' }, 51: { Name: 'Tom', Email: 't@x' }, 60: { Name: 'Jane', Title: 'Brand Manager', Email: 'j@c', Phone1: '020' } }[id] || null;
    }
    throw Error('unexpected ' + path);
  };
  return { request, calls };
}
const roster = [{ id: 1, name: 'Sam Okafor', dept: 'Photography' }, { id: 2, name: 'Priya Lane', dept: 'Styling' }, { id: 3, name: 'Theo', dept: 'Studio' }];

test('builds a filled job from WorkBook bookings, job and contacts', async () => {
  const { request } = fakeWorkBook();
  const jobs = await scheduledJobs(request, roster, date, date);
  assert.equal(jobs.length, 1, 'internal jobs are dropped');
  const j = jobs[0];
  assert.equal(j.jobId, 15420); assert.equal(j.jobName, 'AW27 Knitwear'); assert.equal(j.client, 'Northbank');
  assert.equal(j.days.length, 1); assert.equal(j.days[0].date, date);
  assert.equal(j.days[0].callCrew, '8.30 am');
  assert.deepEqual(j.days[0].crew.map(c => [c.role, c.name, c.phone || c.email]), [['photographer', 'Sam Okafor', '0771'], ['stylist', 'Priya Lane', 'p@x']]);
  assert.equal(j.producer.name, 'Lena'); assert.equal(j.producer.phone, '0772');
  assert.equal(j.clientServices.email, 't@x');
  assert.deepEqual([j.clientContact.name, j.clientContact.title, j.clientContact.phone], ['Jane', 'Brand Manager', '020']);
});

test('room and assistants come from Daily Schedule, honouring manual moves', () => {
  const live = { shoots: [{ id: 'a', date, jobId: 15420, location: 'STUDIO 7' }], edits: { a: { location: 'STUDIO 6 - 2' } }, assistants: {} };
  assert.deepEqual(placementFor(live, { days: { [date]: { am: 'Kit', pm: 'Ella' } } }, date, 15420), { room: 'STUDIO 6 - 2', assistants: { am: 'Kit', pm: 'Ella' } });
  assert.equal(placementFor(live, null, date, 1).room, null);
});

test('helpers', () => {
  assert.equal(clockOf('2026-12-18T13:15:00', '2026-12-18'), '1.15 pm');
  assert.equal(clockOf('2026-12-18T00:00:00', '2026-12-18'), null);
  assert.equal(taskRole('Talent - Model booking'), 'talent');
  assert.equal(taskRole('Model - Hair and Makeup'), 'hmu');
});

test('the list looks two weeks ahead until 28 December 2026, then one week', () => {
  assert.equal(daysAhead('2026-12-23'), 14);
  assert.equal(daysAhead('2026-12-27'), 14);
  assert.equal(daysAhead('2026-12-28'), 7);
  assert.equal(daysAhead('2027-01-04'), 7);
});
