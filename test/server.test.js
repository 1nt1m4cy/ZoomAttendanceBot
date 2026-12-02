'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const {execFileSync} = require('node:child_process');
const ExcelJS = require('exceljs');
const {chromium} = require('playwright');
const {createApp} = require('../companion');

async function fixture(t, options = {}) {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'attendance-node-test-'));
  const instance = createApp({desktop: directory, ...options});
  const server = instance.app.listen(0, '127.0.0.1');
  await new Promise(resolve => server.once('listening', resolve));
  t.after(async () => { await new Promise(resolve => server.close(resolve)); await fs.rm(directory, {recursive: true, force: true}); });
  return {...instance, base: `http://127.0.0.1:${server.address().port}`, directory};
}

test('roster, state, stop, and validation endpoints match dashboard expectations', async t => {
  const {base, attendance, emit} = await fixture(t);
  const roster = new FormData();
  roster.append('file', new Blob(['Elvis Kwashie 1703839183\nAmy Cameron 123456789']), 'roster.txt');
  const uploaded = await (await fetch(`${base}/upload-roster`, {method: 'POST', body: roster})).json();
  assert.equal(uploaded.count, 2);
  attendance.classMode = 'single';
  attendance.addParsedEntry('Elvis Kwashie', '1703839183', '', 'chat');
  const state = await (await fetch(`${base}/state`)).json();
  assert.equal(state.collected[0].name, 'Elvis Kwashie');
  assert.equal(state.absent[0].name, 'Amy Cameron');
  emit('phase', {phase: 'collecting'});
  const stopped = await (await fetch(`${base}/stop`, {method: 'POST'})).json();
  assert.equal(stopped.phase, 'collecting');
  assert.equal(stopped.stop_requested, true);
  assert.equal((await (await fetch(`${base}/state`)).json()).stop_requested, true);
  assert.equal((await (await fetch(`${base}/start`, {method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({url: 'https://example.com', class_mode: 'single'})})).json()).ok, false);
  assert.equal((await fetch(`${base}/save`, {method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}'})).status, 400);
});

test('session start rejects simultaneous sessions and does not expose credentials', async t => {
  let release;
  const active = new Promise(resolve => { release = resolve; });
  const {base} = await fixture(t, {runBot: async () => active});
  const request = () => fetch(`${base}/start`, {method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({url: 'https://zoom.us/j/123', class_mode: 'single', email: 'user@example.com', password: 'secret-password'})});
  try {
    assert.equal((await (await request()).json()).ok, true);
    assert.equal((await (await request()).json()).ok, false);
    const state = await (await fetch(`${base}/state`)).text();
    assert.ok(!state.includes('secret-password') && !state.includes('user@example.com'));
  } finally { release(); }
});

test('Excel, CSV, and PDF exports preserve clean names and IDs', async t => {
  const {base, attendance, directory} = await fixture(t);
  Object.assign(attendance.state, {filename: 'class_attendance', meeting_date: '2026-11-29',
    collected: [{name: 'EK Elvis Kwashie', student_id: '0012345678'}, {name: '=1+2', student_id: ''}],
    absent: [{name: 'José Mensah', student_id: '0098765432'}]});
  for (const format of ['csv', 'xlsx', 'pdf']) {
    const response = await (await fetch(`${base}/save`, {method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({format})})).json();
    assert.equal(response.ok, true, response.error);
    assert.equal(response.path, path.join(directory, `class_attendance.${format}`));
    assert.equal((await fetch(`${base}/download?format=${format}`)).status, 200);
  }
  const csv = await fs.readFile(path.join(directory, 'class_attendance.csv'), 'utf8');
  assert.match(csv, /Date,29 November 2026,/);
  assert.match(csv, /Elvis Kwashie,0012345678/);
  assert.match(csv, /'=1\+2/);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(path.join(directory, 'class_attendance.xlsx'));
  const sheet = wb.getWorksheet('Attendance');
  assert.equal(sheet.getCell('A1').value, 'Attendance');
  assert.equal(sheet.getCell('A2').value, 'Date: 29 November 2026');
  assert.equal(sheet.getCell('B6').value, 'Elvis Kwashie');
  assert.equal(sheet.getCell('C6').value, '0012345678');
  assert.equal(sheet.getCell('B7').value, '=1+2');
  const pdfPath = path.join(directory, 'class_attendance.pdf');
  assert.equal((await fs.readFile(pdfPath)).subarray(0, 5).toString(), '%PDF-');
  try {
    const text = execFileSync('pdftotext', [pdfPath, '-'], {encoding: 'utf8'});
    for (const value of ['Attendance', '29 November 2026', 'Elvis Kwashie', '0012345678', 'José Mensah', 'Absent']) assert.ok(text.includes(value), value);
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
});

test('email uses the most recently exported format', async t => {
  let sent;
  const previous = {email: process.env.SMTP_EMAIL, password: process.env.SMTP_PASSWORD};
  process.env.SMTP_EMAIL = 'sender@example.com'; process.env.SMTP_PASSWORD = 'temporary';
  t.after(() => {
    for (const [key, value] of [['SMTP_EMAIL', previous.email], ['SMTP_PASSWORD', previous.password]]) {
      if (value === undefined) delete process.env[key]; else process.env[key] = value;
    }
  });
  const {base, attendance} = await fixture(t, {createTransport: () => ({sendMail: async message => { sent = message; }})});
  attendance.state.filename = 'attendance';
  const email = (extra = {}) => fetch(`${base}/email`, {method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({to: 'recipient@example.com', course: 'Data Structures', format: 'csv', ...extra})});
  assert.equal((await (await email({course: ''})).json()).ok, false, 'missing course');
  assert.equal((await (await email()).json()).ok, true);
  assert.ok(sent.attachments.some(a => a.filename.endsWith('.csv')));
  assert.deepEqual(sent.to, ['recipient@example.com']);
  assert.ok(sent.subject.includes('Data Structures'));
  sent = null;
  assert.equal((await (await email({format: 'all'})).json()).ok, true);
  assert.equal(sent.attachments.length, 3);
});

test('creator credit remains readable in both themes', async t => {
  const {base} = await fixture(t);
  const browser = await chromium.launch({headless: true, args: ['--no-sandbox']});
  try {
    const page = await browser.newPage();
    await page.goto(base);
    await page.addStyleTag({content: 'body { transition: none !important; }'});
    for (const theme of ['dark', 'light']) {
      await page.evaluate(theme => { document.documentElement.dataset.theme = theme; }, theme);
      const credits = await page.locator('.creator-credit').evaluateAll(elements => elements.map(el => {
        const text = getComputedStyle(el);
        const background = getComputedStyle(document.body).backgroundColor;
        const luminance = color => {
          const channels = color.match(/\d+/g).slice(0, 3).map(Number).map(v => {
            v /= 255;
            return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
          });
          return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2];
        };
        const a = luminance(text.color), b = luminance(background);
        return {size: parseFloat(text.fontSize), contrast: (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05)};
      }));
      assert.equal(credits.length, 2);
      for (const credit of credits) {
        assert.ok(credit.size >= 16);
        assert.ok(credit.contrast >= 4.5, `${theme}: ${credit.contrast}`);
      }
    }
  } finally { await browser.close(); }
});

test('stop shows the export loading border until collection finishes', async t => {
  const {base, attendance, emit} = await fixture(t);
  attendance.state.phase = 'collecting';
  const browser = await chromium.launch({headless: true, args: ['--no-sandbox']});
  try {
    const page = await browser.newPage();
    await page.goto(base);
    await page.waitForFunction(() => document.getElementById('status-text').textContent === 'Live');
    assert.equal(await page.locator('#btn-copy-summary').count(), 0);
    await page.locator('#btn-stop').click();
    await page.waitForFunction(() => document.getElementById('btn-save').classList.contains('is-preparing'));
    const button = page.locator('#btn-save');
    assert.equal(await button.isDisabled(), true);
    assert.equal(await button.getAttribute('aria-busy'), 'true');
    const before = await button.evaluate(el => getComputedStyle(el, '::before').transform);
    await page.waitForTimeout(200);
    assert.notEqual(await button.evaluate(el => getComputedStyle(el, '::before').transform), before);
    await page.emulateMedia({reducedMotion: 'reduce'});
    assert.equal(await button.evaluate(el => getComputedStyle(el, '::before').animationName), 'none');
    emit('phase', {phase: 'done'});
    await page.waitForFunction(() => !document.getElementById('btn-save').disabled);
    assert.equal(await button.textContent(), 'Save & Export');
  } finally { await browser.close(); }
});
