// Run with:  npm test
import assert from 'node:assert/strict';
import { pickEmails, makeExcluder, matchAttendance, toDateKey, extractMeetingCode, istInfo, istTime } from '../lib/check.js';

const hods = [
  { name: 'Neha Sharma', email: 'neha@x.com', meetName: 'Neha S' },
  { name: 'Aman Verma', email: 'aman@x.com', meetName: '' },
  { name: 'Boney', email: 'boney@x.com', meetName: 'Boney GCS' },
  { name: 'Ritu', email: 'ritu@x.com', meetName: '' },
  { name: 'Karan', email: 'karan@x.com', meetName: '' }
];
const participants = [
  { signedinUser: { displayName: 'Neha S' }, earliestStartTime: '2026-12-01T05:16:00Z' },
  { signedinUser: { displayName: 'aman  verma' }, earliestStartTime: '2026-12-01T05:20:00Z' },
  { anonymousUser: { displayName: 'Guest Visitor' } }
];
const r = matchAttendance(hods, participants, { 'ritu@x.com': 'Sick leave' }, new Set(['karan@x.com']));
assert.deepEqual(r.present.map(h => h.name), ['Neha Sharma', 'Aman Verma']);
assert.equal(r.present[0].joined, '10:46 AM');
assert.deepEqual(r.absentToEmail.map(h => h.name), ['Boney']);
assert.deepEqual(r.onLeave.map(h => h.name), ['Ritu']);
assert.deepEqual(r.alreadyEmailed.map(h => h.name), ['Karan']);
assert.deepEqual(r.notOnList, ['Guest Visitor']);

assert.equal(toDateKey('01/12/2026'), '2026-12-01');
assert.equal(toDateKey('1-2-2027'), '2027-02-01');
assert.equal(extractMeetingCode('https://meet.google.com/abc-defg-hij?authuser=0'), 'abc-defg-hij');
const d = istInfo(new Date('2026-12-01T20:00:00Z')); // 2 Dec 01:30 IST
assert.equal(d.key, '2026-12-02');
assert.equal(d.dayShort, 'wed');
assert.equal(istTime('2026-12-01T05:15:00Z'), '10:45 AM');
const ex = makeExcluder(undefined);
assert.ok(ex('Gurmeet Singh')); assert.ok(ex("Boney's AI Notebook")); assert.ok(ex('Read AI Notetaker')); assert.ok(!ex('Boney')); assert.ok(ex('Gurmeet Singh Arora')); assert.ok(!ex('Gurmeet Kaur'));
const r2 = matchAttendance(
  [{ name: 'Gurmeet', email: 'g@x.com', meetName: '' }],
  [{ signedinUser: { displayName: 'Gurmeet Singh' } }, { signedinUser: { displayName: "Boney's AI Notebook" } }],
  {}, new Set(), ex);
assert.deepEqual(r2.notOnList, []);
const people = [
  { name: 'Neha Chugh Arora', email: 'rm.nehachugh@gmail.com' },
  { name: 'Vikram Dhiman', email: 'gd.gcsgroup@gmail.com' },
  { name: 'Kiran Bala', email: 'kb@x.com' },
  { name: 'Rajinder Singh', email: 'mis.gcs1@gmail.com' }
];
assert.deepEqual(pickEmails('Neha Chugh', people), ['rm.nehachugh@gmail.com']);
assert.deepEqual(pickEmails('Vikram Dhiman', people), ['gd.gcsgroup@gmail.com']);
assert.deepEqual(pickEmails('Kiran', people), []);           // single word must match exactly
assert.deepEqual(pickEmails('Rajinder Singh', people, 'mis.gcs1@gmail.com'), []); // own account ignored
console.log('All tests passed ✔');
