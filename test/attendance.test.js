'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const {Attendance, parseChatAttendance, parseRoster, isNoise, cleanName} = require('../lib/attendance');
const {meetingStatus, isZoomUrl} = require('../lib/bot');

test('chat messages need a name, an ID, and the selected group in mixed classes', () => {
  for (const text of ['Elvis Kwashie 1703839183', '1703839183 Elvis Kwashie',
    'My name is Elvis Kwashie, index number 1703839183', 'Name: Elvis Kwashie\nIndex number: 1703839183']) {
    assert.deepEqual(parseChatAttendance(text, false, 'A'), {name: 'Elvis Kwashie', student_id: '1703839183', group: ''});
  }
  for (const text of ['Elvis Kwashie 1703839183 Group A', 'Elvis Kwashie A 1703839183',
    'Elvis Kwashie 1703839183 GA', 'Name: Elvis Kwashie\nIndex: 1703839183\nGroup: A']) {
    assert.equal(parseChatAttendance(text, true, 'A').group, 'A');
  }
  for (const text of ['1703839183', 'Name: Elvis Kwashie', 'Elvis Kwashie 1703839183',
    'Elvis Kwashie 1703839183 Group B', 'Elvis Kwashie 1703839183 Group A Group B',
    'Can you send 1703839183 please?', 'I sent the form to Alice 1703839183', 'Thanks 1703839183',
    'Name: Elvis Kwashie\nID: 1703839183\nID: 123456789', 'https://example.com/1703839183']) {
    assert.equal(parseChatAttendance(text, true, 'A'), null, text);
  }
});

test('chat corrections update the matching ID and cannot be overwritten by later participant scans', () => {
  const a = new Attendance(() => {});
  a.classMode = 'single';
  a.addEntry('1703839183');
  a.addParsedEntry('Elvis Kwashie', '1703839183', '', 'chat');
  a.addEntry('Different Longer Display Name 1703839183');
  assert.deepEqual(a.state.collected, [{name: 'Elvis Kwashie', student_id: '1703839183', group: ''}]);
  a.addParsedEntry('Elvis Kwashie', '1703839184', '', 'chat');
  assert.equal(a.state.collected.length, 2);
});

test('adding a matching chat group reclassifies an existing participant', () => {
  const a = new Attendance(() => {});
  a.classMode = 'mixed';
  a.addEntry('Elvis Kwashie 1703839183');
  assert.equal(a.state.ignored.length, 1);
  a.addParsedEntry('Elvis Kwashie', '1703839183', 'A', 'chat');
  assert.equal(a.state.collected.length, 1);
  assert.equal(a.state.ignored.length, 0);
});

test('noise filtering and avatar initials match participant behavior', () => {
  assert.equal(isNoise('Please enable access to your microphone and camera for the best experience'), true);
  assert.equal(isNoise('Grant permission to your microphone and your camera 123456789'), true);
  assert.equal(cleanName('EK Elvis Kwashie 1703839183 Grp A'), 'Elvis Kwashie');
});

test('rosters match IDs and report absences', () => {
  const a = new Attendance(() => {});
  a.classMode = 'single'; a.rosterMode = true;
  a.roster = [{name: 'Elvis Kwashie', student_id: '1703839183'}, {name: 'Amy Cameron', student_id: '123456789'}];
  a.addParsedEntry('Elvis K', '1703839183', '', 'chat');
  assert.equal(a.state.collected[0].name, 'Elvis Kwashie');
  assert.equal(a.state.absent[0].name, 'Amy Cameron');
});

test('roster import supports text, nested JSON, and Excel', async () => {
  assert.deepEqual(await parseRoster(Buffer.from('Elvis Kwashie 1703839183\nAmy Cameron 123456789'), 'list.txt'),
    [{name: 'Elvis Kwashie', student_id: '1703839183'}, {name: 'Amy Cameron', student_id: '123456789'}]);
  assert.deepEqual(await parseRoster(Buffer.from(JSON.stringify({students: [
    {firstName: 'Elvis', lastName: 'Kwashie', indexNumber: '1703839183'},
  ]})), 'list.json'), [{name: 'Elvis Kwashie', student_id: '1703839183'}]);
  const wb = new ExcelJS.Workbook(), sheet = wb.addWorksheet('Roster');
  sheet.addRow(['name', 'student_id']); sheet.addRow(['Elvis Kwashie', '0012345678']);
  assert.deepEqual(await parseRoster(Buffer.from(await wb.xlsx.writeBuffer()), 'list.xlsx'),
    [{name: 'Elvis Kwashie', student_id: '0012345678'}]);
});

test('meeting status distinguishes host end from chat text and network interruption', () => {
  assert.equal(meetingStatus('The meeting has been ended by the host.', '', false), 'ended');
  assert.equal(meetingStatus('Chat: the meeting has ended', '', true), 'collecting');
  assert.equal(meetingStatus('Participants', 'The host has ended this meeting', true), 'ended');
  assert.equal(meetingStatus('', 'You have been disconnected', true), 'disconnected');
  assert.equal(meetingStatus('Reconnecting...', '', false), 'reconnecting');
});

test('only Zoom HTTPS URLs are accepted', () => {
  assert.equal(isZoomUrl('https://us02web.zoom.us/j/123'), true);
  for (const url of ['http://zoom.us/j/123', 'https://zoom.us.example.com/j/123', 'not a url']) assert.equal(isZoomUrl(url), false);
});
