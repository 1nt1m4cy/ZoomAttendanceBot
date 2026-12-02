'use strict';

const {createHash} = require('node:crypto');
const {chromium} = require('playwright');
const {parseChatAttendance} = require('./attendance');

const INVALID = ['this meeting link is invalid', 'this meeting does not exist', 'meeting is not available',
  'this meeting id is not valid', 'meeting has expired', 'invalid meeting id',
  'the meeting has not started', 'check your meeting link'];
const ENDED = ['meeting has ended', 'meeting has been ended', 'meeting was ended',
  'host has ended the meeting', 'host has ended this meeting', 'host ended the meeting', 'host ended this meeting'];

function meetingStatus(body, dialogs, hasControls) {
  const messages = dialogs.toLowerCase() + (hasControls ? '' : `\n${body.toLowerCase()}`);
  if (ENDED.some(p => messages.includes(p))) return 'ended';
  if (['you have been removed from the meeting', 'you were removed from the meeting',
    'you have been disconnected', 'connection has been lost'].some(p => messages.includes(p))) return 'disconnected';
  if (!hasControls || ['reconnecting', 'reconnecting to the meeting', 'connection is unstable',
    'connecting to the meeting'].some(p => messages.includes(p))) return 'reconnecting';
  return 'collecting';
}

async function readMeetingStatus(page) {
  const snapshot = await page.evaluate(() => {
    const visible = el => !!el.getClientRects().length;
    const dialogs = Array.from(document.querySelectorAll(
      '[role="dialog"], [role="alertdialog"], [role="alert"], [aria-live="assertive"], .zm-modal',
    )).filter(visible).map(el => el.innerText).join('\n');
    const hasControls = Array.from(document.querySelectorAll('button, [role="button"]'))
      .filter(visible).some(el => /\b(participants?|unmute|mute|leave meeting|chat)\b/.test(
        [el.getAttribute('aria-label'), el.getAttribute('title'), el.innerText].filter(Boolean).join(' ').toLowerCase()));
    return {body: document.body.innerText, dialogs, hasControls, online: navigator.onLine};
  });
  const status = meetingStatus(snapshot.body, snapshot.dialogs, snapshot.hasControls);
  return status === 'collecting' && !snapshot.online ? 'reconnecting' : status;
}

async function openMeetingPanel(page, name) {
  return page.evaluate(name => {
    const button = Array.from(document.querySelectorAll('button')).find(b => {
      const label = (b.getAttribute('aria-label') || b.getAttribute('title') || b.textContent).toLowerCase();
      return label.includes(name) && !label.includes('setting');
    });
    if (!button || button.disabled) return false;
    const label = (button.getAttribute('aria-label') || '').toLowerCase();
    if (!label.includes('close') && button.getAttribute('aria-pressed') !== 'true' &&
      button.getAttribute('aria-expanded') !== 'true') button.click();
    return true;
  }, name);
}

async function readChatMessages(page) {
  return page.evaluate(() => {
    const selector = '.chat-message-text-content, .chat-message__text-content, ' +
      '.new-chat-message__text-content, .chat-item__chat-info pre, .chat-item__chat-info-msg pre';
    const messages = Array.from(document.querySelectorAll(selector))
      .filter(node => !node.querySelector(selector)).map(node => node.innerText.trim()).filter(Boolean);
    const items = document.querySelector('[class*="chat-item__chat-info"], [class*="new-chat-message__container"]');
    return {messages, unreadable: Boolean(items && !messages.length)};
  });
}

function isZoomUrl(url) {
  try {
    const parsed = new URL(url);
    return parsed.protocol === 'https:' && (parsed.hostname === 'zoom.us' || parsed.hostname.endsWith('.zoom.us'));
  } catch { return false; }
}

async function participantScan(page, attendance) {
  await openMeetingPanel(page, 'participant');
  await page.waitForTimeout(2500);
  const listSelector = await page.evaluate(() => {
    const panel = document.querySelector('#wc-container-right');
    if (!panel) return null;
    const hasPart = panel.querySelector('.participants-l, .participants-ul, [class*="participants-list" i], [class*="participants-section" i]') ||
      Array.from(panel.querySelectorAll('h1,h2,h3,span,[class*="header" i],[class*="title" i]'))
        .some(el => /^participants(?:\s*\(?\d+\)?)?$/i.test(el.textContent.trim()));
    if (!hasPart) return null;
    return [
      '#wc-container-right .ReactVirtualized__List.participants-ul',
      '#wc-container-right .ReactVirtualized__List.participants-l',
      '#wc-container-right .ReactVirtualized__List[class*="participants"]',
      '#wc-container-right [class*="participants-list" i] .ReactVirtualized__List',
      '#wc-container-right .participants-ul',
      '#wc-container-right .participants-l',
      '#wc-container-right [class*="participants-list" i]',
      '#wc-container-right .ReactVirtualized__List',
      '#wc-container-right [role="list"]',
    ].find(s => { const el = document.querySelector(s); return el && el.scrollHeight > 0; }) || null;
  });
  if (!listSelector) return false;
  const dims = await page.evaluate(selector => {
    const list = document.querySelector(selector);
    if (!list) return null;
    return {sh: list.scrollHeight, ch: Math.max(list.clientHeight, 100), selector};
  }, listSelector);
  if (!dims) return false;
  for (let pos = 0; pos <= dims.sh; pos += Math.max(Math.floor(dims.ch * 0.7), 100)) {
    await page.evaluate(({selector, pos}) => {
      const list = document.querySelector(selector); if (list) list.scrollTop = pos;
    }, {selector: dims.selector, pos});
    await page.waitForTimeout(600);
    const texts = await page.evaluate(selector => {
      const list = document.querySelector(selector); if (!list) return [];
      const result = new Set();
      for (const el of list.querySelectorAll('[class*="participants-item__display-name" i]')) {
        if (!el.closest('[aria-hidden="true"]')) {
          const t = el.textContent.trim();
          if (t.length > 2 && t.length < 200) result.add(t);
        }
      }
      if (!result.size) {
        for (const el of list.querySelectorAll('[id^="participants-list-"]')) {
          const label = el.getAttribute('aria-label') || '';
          const name = label.split(',')[0].replace(/\s*\((?:Me|Host|Co-host)\)\s*/gi, '').trim();
          if (name.length > 2 && name.length < 200) result.add(name);
        }
      }
      if (!result.size) {
        for (const el of list.querySelectorAll('span,div')) {
          if (el.closest('button,[role="button"],[aria-hidden="true"]')) continue;
          if (el.querySelector('span,div,button,[role="button"]')) continue;
          const t = el.textContent.trim();
          if (t.length > 2 && t.length < 200) result.add(t);
        }
      }
      return [...result];
    }, dims.selector);
    texts.forEach(t => t.split('\n').forEach(line => attendance.addEntry(line)));
  }
  await page.evaluate(selector => { const list = document.querySelector(selector); if (list) list.scrollTop = 0; }, dims.selector);
  return true;
}

async function participantCount(page) {
  return page.evaluate(() => {
    for (const button of document.querySelectorAll('button')) {
      const label = button.getAttribute('aria-label') || '';
      if (label.toLowerCase().includes('participant')) {
        const count = (button.textContent.match(/\d+/) || label.match(/\d+/));
        if (count) return Number(count[0]);
      }
    }
    const title = document.querySelector('.panel-shell-header__title span');
    return Number(title?.textContent.match(/\d+/)?.[0] || 0);
  });
}

async function runBot(attendance, emit, meetingUrl, credentials, options = {}) {
  let browser, wasInMeeting = false;
  const state = attendance.state;
  const phase = value => emit('phase', {phase: value});
  const log = text => emit('log', {text});
  const fail = text => { phase('error'); emit('error', {text}); };
  const pause = options.sleep || (ms => new Promise(resolve => setTimeout(resolve, ms)));
  const stopAwareWait = async ms => {
    while (ms > 0 && !state.stop) { const step = Math.min(ms, 500); await pause(step); ms -= step; }
  };
  phase('launching'); log('Preparing the session...');
  try {
    browser = await (options.launch || (opts => chromium.launch(opts)))({headless: true,
      args: ['--no-sandbox', '--disable-dev-shm-usage', '--disable-blink-features=AutomationControlled',
        '--disable-features=AutomationControlled', '--disable-infobars', '--window-size=1920,1080', '--mute-audio']});
    const context = await browser.newContext({viewport: {width: 1920, height: 1080},
      userAgent: 'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/136.0.0.0 Safari/537.36',
      locale: 'en-US', permissions: []});
    const page = await context.newPage();
    await page.addInitScript(() => {
      Object.defineProperty(navigator, 'webdriver', {get: () => false});
      delete navigator.__proto__.webdriver;
      window.chrome = {runtime: {}, loadTimes: () => {}, csi: () => {}};
      Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3, 4, 5]});
      Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
      Object.defineProperty(navigator, 'platform', {get: () => 'Linux x86_64'});
      Object.defineProperty(navigator, 'hardwareConcurrency', {get: () => 8});
      Object.defineProperty(navigator, 'deviceMemory', {get: () => 8});
      window.outerWidth = window.innerWidth;
      window.outerHeight = window.innerHeight + 85;
    });
    const dismiss = async () => {
      for (const label of ['Got it', 'OK', 'Later', 'Skip', 'Dismiss', 'Close', 'Not Now', 'I Agree', 'Accept']) {
        const button = page.locator(`button:has-text("${label}")`).first();
        if (await button.isVisible()) { await button.click({timeout: 2000}); await page.waitForTimeout(300); }
      }
    };
    phase('logging_in'); log('Checking account access...');
    await page.goto('https://app.zoom.us/signin#/login', {waitUntil: 'domcontentloaded', timeout: 30000});
    await page.waitForTimeout(4000);
    if (!isZoomUrl(page.url())) { fail('Unexpected domain. Credentials withheld.'); return; }
    await page.mouse.move(600, 400);
    const cookie = page.locator('#onetrust-accept-btn-handler');
    if (await cookie.isVisible()) await cookie.click();
    const email = page.locator('input[name="account"]');
    if (await email.isVisible()) await email.pressSequentially(credentials.email, {delay: 65});
    credentials.email = '';
    const next = page.getByRole('button', {name: 'Next', exact: true}).first();
    if (await next.isVisible()) await next.click();
    await page.waitForTimeout(5000);
    if (!isZoomUrl(page.url())) { fail('Redirected off Zoom. Password withheld.'); return; }
    const password = page.locator('input[name="password"]');
    if (await password.isVisible()) {
      await page.evaluate(value => {
        const el = document.querySelector('input[name="password"]');
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, value);
        el.dispatchEvent(new Event('input', {bubbles: true}));
        el.dispatchEvent(new Event('change', {bubbles: true}));
      }, credentials.password);
      const signin = page.getByRole('button', {name: 'Sign in', exact: true}).first();
      if (await signin.isVisible()) await signin.click();
    }
    credentials.password = '';
    await page.evaluate(() => { const p = document.querySelector('input[name="password"]'); if (p) p.value = ''; });
    await page.waitForTimeout(12000);
    await dismiss();
    if (page.url().toLowerCase().includes('passkey')) {
      await page.goto('https://app.zoom.us/wc', {waitUntil: 'domcontentloaded', timeout: 15000});
      await page.waitForTimeout(3000);
    }
    if (['myhome', 'meetings', '/wc'].some(part => page.url().includes(part))) { log('Account ready.'); phase('logged_in'); }
    else log('Could not confirm account access; continuing.');
    phase('joining'); log('Connecting to the meeting...');
    await page.goto(meetingUrl.replace('/j/', '/wc/join/'), {waitUntil: 'domcontentloaded', timeout: 30000});
    await page.waitForTimeout(6000); await dismiss();
    const name = page.locator('input#inputname, input#input-for-name, input[placeholder*="name" i]').first();
    if (await name.isVisible()) await name.fill(process.env.BOT_NAME || 'Attendance Bot');
    log('Waiting for meeting access...');
    await page.evaluate(() => document.querySelectorAll('[class*=preview]').forEach(e => { e.style.pointerEvents = 'none'; }));
    const clicked = await page.evaluate(() => {
      const button = Array.from(document.querySelectorAll('button')).find(b => ['Join', 'Join Meeting'].includes(b.textContent.trim())) ||
        document.querySelector('button.zm-btn--primary, button.preview-join-button');
      if (!button) return false;
      button.style.pointerEvents = 'auto'; button.dispatchEvent(new MouseEvent('click', {bubbles: true, cancelable: true})); return true;
    });
    if (!clicked) {
      const join = page.locator('button:has-text("Join")').first();
      if (await join.isVisible()) await join.click({force: true, timeout: 5000});
      else await page.keyboard.press('Enter');
    }
    await page.waitForTimeout(15000); await dismiss();
    let body = await page.locator('body').innerText();
    if (INVALID.some(p => body.slice(0, 2000).toLowerCase().includes(p))) { fail('Invalid meeting link. Check the URL and try again.'); return; }
    if (body.slice(0, 500).includes('Enter Meeting Info') || body.slice(0, 500).includes('Your Name')) {
      log('Trying to connect again...');
      if (await name.isVisible()) await name.fill(process.env.BOT_NAME || 'Attendance Bot');
      await page.evaluate(() => { const b = Array.from(document.querySelectorAll('button')).find(b => b.textContent.trim() === 'Join'); if (b) b.click(); });
      await page.waitForTimeout(12000); await dismiss();
    }
    await page.waitForTimeout(10000); await dismiss(); await page.waitForTimeout(3000); await dismiss();
    body = await page.locator('body').innerText();
    if (INVALID.some(p => body.slice(0, 2000).toLowerCase().includes(p))) { fail('Invalid meeting. Check URL.'); return; }
    await page.evaluate(() => {
      for (const b of document.querySelectorAll('button')) {
        const label = (b.getAttribute('aria-label') || '').toLowerCase();
        if (label === 'mute' || label.includes('mute my audio') || label.includes('leave computer audio') ||
          label.includes('leave audio') || label === 'stop video' || label.includes('stop my video')) b.click();
      }
    });
    body = (await page.locator('body').innerText()).slice(0, 600).toLowerCase();
    let inMeeting = ['participant', 'mute', 'unmute', 'chat', 'leave'].some(k => body.includes(k));
    if (inMeeting) log('Meeting connection established.');
    else if (body.includes('waiting')) {
      log('Waiting for the host to admit you.'); phase('waiting_room');
      for (let i = 0; i < 120 && !state.stop; i++) {
        await stopAwareWait(5000);
        body = (await page.locator('body').innerText()).slice(0, 300).toLowerCase();
        if (['participant', 'mute', 'leave'].some(k => body.includes(k))) { inMeeting = true; log('The host admitted you to the meeting.'); break; }
      }
    } else if (page.url().toLowerCase().includes('/wc/') && !page.url().toLowerCase().includes('join')) {
      inMeeting = true; log('Meeting URL verified.');
    }
    if (!inMeeting) {
      if (state.stop) { phase('done'); log('Attendance tracking stopped.'); }
      else fail("Couldn't get into the meeting. Host may need to start it.");
      return;
    }
    wasInMeeting = true; phase('in_meeting'); log('The meeting opened successfully.');
    state.total_in_meeting = await participantCount(page);
    if (state.total_in_meeting) log(`${state.total_in_meeting} participants detected.`);
    phase('collecting'); log('Updating attendance...');
    let missed = 0, poll = 0, finish = 'done', chatWarning = false, participantWarning = false;
    const processed = new Set();
    while (!state.stop) {
      poll++;
      let status;
      try { status = await readMeetingStatus(page); }
      catch (error) {
        if (page.isClosed()) throw error;
        log(`Could not check the meeting connection: ${error.message}`); status = 'reconnecting';
      }
      if (status === 'ended' || status === 'disconnected') {
        finish = status; log(status === 'ended' ? 'The meeting has ended.' : 'The bot was disconnected. The meeting may still be ongoing.'); break;
      }
      if (status === 'reconnecting') {
        if (++missed === 1) { phase('reconnecting'); log('Connection to the meeting was interrupted. Waiting to reconnect.'); }
        if (missed >= 3) { finish = 'disconnected'; log('Could not reconnect. The meeting may still be ongoing.'); break; }
        await stopAwareWait(15000); continue;
      }
      if (missed) { missed = 0; phase('collecting'); log('Connection restored. Attendance tracking has resumed.'); }
      if (await participantScan(page, attendance)) participantWarning = false;
      else if (!participantWarning) {
        log('Could not read the participant list. Attendance from meeting names may be incomplete.');
        participantWarning = true;
      }
      try {
        if (await openMeetingPanel(page, 'chat')) {
          await page.waitForTimeout(1500);
          const chat = await readChatMessages(page);
          if (chat.unreadable && !chatWarning) { log('Zoom chat messages could not be read. Ask students to use their meeting names too.'); chatWarning = true; }
          for (const message of chat.messages) {
            const entry = parseChatAttendance(message, attendance.isMixed(), attendance.myGroup);
            const digest = createHash('sha256').update(message).digest('hex');
            if (entry && !processed.has(digest)) {
              processed.add(digest);
              attendance.addParsedEntry(entry.name, entry.student_id, entry.group, 'chat');
            }
          }
        } else if (!chatWarning) { log('Zoom chat is not available. Attendance will use meeting names.'); chatWarning = true; }
      } catch (error) {
        if (page.isClosed()) throw error;
        if (!chatWarning) { log(`Could not read Zoom chat: ${error.message}`); chatWarning = true; }
      }
      const count = await participantCount(page);
      if (count) state.total_in_meeting = count;
      attendance.rebuild();
      if (poll % 3 === 0) log(`scan #${poll} | caught ${state.collected.length} | ignored ${state.ignored.length}`);
      await stopAwareWait(15000);
    }
    phase(finish);
    if (finish === 'done') log('Attendance tracking stopped.');
  } catch (error) {
    phase(wasInMeeting && !state.stop ? 'disconnected' : state.stop ? 'done' : 'error');
    emit('error', {text: error.message}); log(`error: ${error.message}`);
  } finally {
    credentials.email = ''; credentials.password = '';
    if (browser) await browser.close();
  }
}

module.exports = {runBot, meetingStatus, readMeetingStatus, openMeetingPanel, readChatMessages, participantScan, isZoomUrl};
