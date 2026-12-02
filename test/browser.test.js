'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const {chromium} = require('playwright');
const {Attendance} = require('../lib/attendance');
const {readChatMessages, participantScan, runBot} = require('../lib/bot');

test('chat DOM extraction reads message bodies, not sender metadata or notices', async () => {
  const browser = await chromium.launch({headless: true, args: ['--no-sandbox']});
  try {
    const page = await browser.newPage();
    await page.setContent(`<div class="meeting-name">Outside Person 111111111</div>
      <div id="wc-container-right"><div class="chat-item__chat-info">
      <div class="chat-item__sender">Sender Name 222222222</div>
      <pre>Name: Elvis Kwashie\nIndex number: 1703839183</pre></div>
      <div class="chat-item__chat-info-msg"><div class="chat-message-text-content">Thanks everyone</div></div></div>
      <div class="chat-notification">Someone Else 333333333</div>`);
    const chat = await readChatMessages(page);
    assert.deepEqual(chat.messages, ['Name: Elvis Kwashie\nIndex number: 1703839183', 'Thanks everyone']);
    assert.equal(chat.unreadable, false);
    await page.setContent('<div class="chat-item__chat-info"><span>Unknown markup</span></div>');
    assert.equal((await readChatMessages(page)).unreadable, true);
  } finally { await browser.close(); }
});

test('participant scan reads names from the list, not meeting text or controls', async () => {
  const browser = await chromium.launch({headless: true, args: ['--no-sandbox']});
  try {
    const page = await browser.newPage();
    await page.setContent(`<button aria-label="Participants" aria-expanded="true">Participants</button>
      <div>Please enable access to your <span>microphone</span> and <span>camera</span> for the best experience</div>
      <div>Outside Person 111111111</div>
      <div id="wc-container-right">
        <h2>Participants (2)</h2><div>Invite someone 222222222</div>
        <div class="ReactVirtualized__List participants-l">
          <div class="participants-item"><span class="participants-item__display-name">Ama Mensah 123456789</span>
            <button>Mute</button></div>
          <div class="participants-item"><span class="participants-item__display-name">Kofi Owusu</span></div>
        </div>
      </div>`);
    const attendance = new Attendance(() => {}); attendance.classMode = 'single';
    assert.equal(await participantScan(page, attendance), true);
    assert.deepEqual([...attendance.seen.values()].map(({name}) => name).sort(), ['Ama Mensah', 'Kofi Owusu']);
    assert.equal(attendance.state.ignored[0].reason, 'no student ID');
    await page.setContent(`<button aria-label="Participants" aria-expanded="true">Participants</button>
      <div id="wc-container-right"><h2>Participants (1)</h2>
        <div class="participants-list"><div class="ReactVirtualized__List">
          <div><span>Abena Boateng 987654321</span><button><span>Microphone</span></button></div>
          <div aria-hidden="true"><span>Hidden Name 222222222</span></div>
        </div></div></div>`);
    assert.equal(await participantScan(page, attendance), true);
    assert.equal(attendance.seen.has('987654321'), true);
    assert.equal(attendance.seen.has('222222222'), false);
    assert.equal(attendance.seen.has('microphone'), false);
    await page.setContent('<button aria-label="Participants">Participants</button><div>Fake Name 333333333</div>');
    assert.equal(await participantScan(page, attendance), false);
    assert.equal(attendance.seen.has('333333333'), false);
  } finally { await browser.close(); }
});

test('bot collects fixture participants and chat before a confirmed meeting end', {timeout: 20000}, async () => {
  const browser = await chromium.launch({headless: true, args: ['--no-sandbox']});
  const events = [];
  let attendance;
  const emit = (type, fields) => {
    events.push({type, ...fields});
    if (type === 'phase') attendance.state.phase = fields.phase;
  };
  attendance = new Attendance(emit); attendance.classMode = 'single';
  const login = `<input name="account"><input name="password"><button>Next</button><button>Sign in</button>`;
  const meeting = `<button aria-label="Participants 1" onclick="document.querySelector('#wc-container-right').innerHTML =
    '<h2>Participants (1)</h2><div class=&quot;ReactVirtualized__List participants-l&quot;><span>1703839183</span></div>'">Participants 1</button>
    <button aria-label="Chat" onclick="document.querySelector('#wc-container-right').innerHTML =
    '<div class=&quot;chat-item__chat-info&quot;><div class=&quot;chat-item__sender&quot;>Fake Sender 123456789</div><pre>Elvis Kwashie 1703839183</pre></div>';
    document.body.insertAdjacentHTML('beforeend', '<div role=&quot;dialog&quot;>The host has ended this meeting</div>')">Chat</button>
    <button aria-label="Leave">Leave</button><div id="wc-container-right"></div>`;
  const wrapped = {
    newContext: async options => {
      const context = await browser.newContext(options);
      return {newPage: async () => {
        const page = await context.newPage();
        await page.route('https://**/*', route => route.fulfill({status: 200, contentType: 'text/html',
          body: route.request().url().includes('signin') ? login : meeting}));
        page.waitForTimeout = async () => {};
        return page;
      }};
    },
    close: async () => browser.close(),
  };
  let sleeps = 0;
  await runBot(attendance, emit, 'https://zoom.us/j/123', {email: 'user@example.com', password: 'password'},
    {launch: async () => wrapped, sleep: async () => { if (++sleeps > 30) attendance.state.stop = true; }});
  assert.equal(attendance.state.phase, 'ended', JSON.stringify(events));
  assert.deepEqual(attendance.state.collected, [{name: 'Elvis Kwashie', student_id: '1703839183', group: ''}]);
  assert.equal(attendance.seen.has('123456789'), false);
});
