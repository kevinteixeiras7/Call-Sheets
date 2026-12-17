import test from 'node:test';
import assert from 'node:assert/strict';
import { parseTab, emailMap, addFreelancerEmails, freelancerEmails, normName } from '../functions/freelancers.mjs';

const artDirectors = [['Tier', 'Name', 'Priority Scale', 'Digi', 'Skill Set', 'Speciality', 'Rate', 'Clients', 'Email'], ['Core', 'Natasha Fox', '', 'TRUE', 'Stills', '', '£350', 'Arsenal', 'tasha@example.com'], ['', 'Jo Cullis', '', '', '', '', '', '', 'jo@example.com']];
const photographers = [[], ['NAME', 'SKILLSET', 'CONTACT DETAILS'], ['Worked with already'], ['Glenn Millington', 'Still Life', '07887 764 761/ glenn@example.com'], ['Linda Shakesby', 'Model', 'linda@example.com']];

test('parses both sheet layouts', () => {
  assert.deepEqual(parseTab(artDirectors), [['Natasha Fox', 'tasha@example.com'], ['Jo Cullis', 'jo@example.com']]);
  assert.deepEqual(parseTab(photographers), [['Glenn Millington', 'glenn@example.com'], ['Linda Shakesby', 'linda@example.com']]);
});

test('fills only missing crew emails, matching names loosely', () => {
  const map = emailMap([{ title: 'Art Directors', rows: artDirectors }, { title: 'Form AD Applicants', rows: [['Name', 'Email'], ['Jo Cullis', 'wrong@example.com']] }]);
  assert.equal(map.get(normName('jo  cullis')), 'jo@example.com');
  const jobs = [{ days: [{ crew: [{ name: 'Natasha Fox', email: '' }, { name: 'Jo Cullis', email: 'own@example.com' }, { name: 'Nobody Here', email: '' }] }] }];
  const crew = addFreelancerEmails(jobs, map)[0].days[0].crew;
  assert.deepEqual(crew.map(c => c.email), ['tasha@example.com', 'own@example.com', '']);
});

test('reads the sheet through the service account and survives failure', async () => {
  const calls = [];
  const fake = async (url) => {
    calls.push(url);
    if (url.includes('metadata')) return { ok: true, json: async () => ({ access_token: 't' }) };
    if (url.includes('batchGet')) return { ok: true, json: async () => ({ valueRanges: [{ values: photographers }] }) };
    return { ok: true, json: async () => ({ sheets: [{ properties: { title: 'Photographers' } }, { properties: { title: 'Hair & Make-Up DNU' } }] }) };
  };
  const map = await freelancerEmails(fake, 0);
  assert.equal(map.get('glenn millington'), 'glenn@example.com');
  assert.ok(!calls.some(u => u.includes('DNU')));
  const broken = await freelancerEmails(async () => ({ ok: false }), 0);
  assert.ok(broken instanceof Map);
});
