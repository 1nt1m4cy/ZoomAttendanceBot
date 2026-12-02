'use strict';

const path = require('node:path');
const ExcelJS = require('exceljs');

const NOISE_WORDS = [
  'attendance bot', '(me)', '(host)', 'zoom', 'invite', 'participants', 'mute', 'unmute',
  'chat', 'share', 'react', 'leave', 'more', 'video', 'audio', 'settings', 'options',
  'view', 'screen', 'copyright', 'privacy', 'legal', 'send report', 'acceleration',
  'learn more', 'search', 'close', 'pop out', 'waiting room', 'breakout', 'recording',
  'raise hand', 'lower hand', 'rename', 'put in waiting', 'remove', 'report', 'make host',
  'make co-host', 'allow to', 'everyone', 'to everyone', 'joined the meeting',
  'left the meeting', 'has been removed', 'is sharing', 'stopped sharing', 'you are',
  'browser settings', 'joining', 'remaining', 'in meeting', 'connecting', 'waiting',
  'end meeting', 'meeting has ended', 'this meeting has been ended', 'sign in', 'sign up',
  'join audio', 'computer audio', 'phone call', 'got it', 'i agree', 'accept', 'decline',
  'cancel', 'confirm', 'enter meeting info', 'your name', 'meeting info', 'start video',
  'stop video', 'join meeting', 'meeting id', 'passcode', 'password', 'remember my name',
  'future meeting', 'for future', 'attendee', 'reclaim host', 'continue the conversation',
  'who can see your messages', 'no one has sent', 'send a message', 'type message here',
  'meeting chat', 'in-meeting chat', 'direct message', 'to:', 'from:', 'new message',
  'you can chat with', 'everyone can see', 'only visible to', 'products', 'solutions',
  'resources', 'plans', 'pricing', 'contact sales', 'request a demo', 'support',
  'download', 'marketplace', 'developer', 'enterprise', 'small business', 'industries',
  'healthcare', 'education', 'financial', 'government', 'virtual events', 'webinars',
  'whiteboard', 'phone system', 'ai companion', 'workvivo', 'meeting link is invalid',
  'does not exist', 'this meeting is not available', 'has expired', 'try again',
  'go to zoom', 'explore zoom', 'platform', 'communication', 'collaboration',
  'schedule a meeting', 'host a meeting', 'cookie', 'terms of service', 'about us',
  'blog', 'careers', 'partners', 'investors', 'trust center', 'accessibility',
];
const NOISE_RE = new RegExp(`(?<!\\w)(?:${NOISE_WORDS.map(s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')})(?!\\w)`, 'i');
const CHAT_WORDS = new Set(('i me my you your the a an and is are was to for from with this that please thanks thank hello hi yes no sir madam present here can could will have send sent call meeting class lecturer name number index student group attendance participants chat zoom everyone').split(' '));
const GROUP_RE = /\b(?:group|grp)\s*[:#=-]?\s*([a-z])\b|\bg([a-z])\b/gi;

function extractId(text) {
  return text.match(/\d{7,13}/)?.[0] || '';
}

function extractGroup(text) {
  return (text.match(/(?:^|[\s(\-_])g(?:roup|rp|r|p)?\s*([a-z])\b/i)?.[1] ||
    text.match(/[\s_\-(,]+([a-z])\s*\)?\s*$/i)?.[1] || '').toUpperCase();
}

function stripAvatarInitials(text) {
  const m = text.match(/^\s*([A-Za-z]{1,3})\s*([A-Z][a-z].*)$/);
  if (!m) return text;
  const words = m[2].split(/\s+/);
  const expected = words.length >= 2 ? words[0][0] + words.at(-1)[0] : words[0].slice(0, 2);
  return m[1].toLowerCase() === expected.toLowerCase() ? m[2] : text;
}

function cleanName(text) {
  return stripAvatarInitials(text
    .replace(/[_(\-/|,\s]*\d{7,13}[_)\-/|,\s]*/g, ' ')
    .replace(/(?:^|[\s(\-_])g(?:roup|rp|r|p)?\s*[a-z]\b/gi, '')
    .replace(/\((?:Me|Host)\)|has (?:joined|left) the meeting/gi, '')
    .replace(/[\s_\-(,]+([a-z])\s*\)?\s*$/i, '')
    .replace(/[\d_]|[^\p{L}\p{N}\s'\-]/gu, '')
    .trim().replace(/^[-\s]+|[-\s]+$/g, '').replace(/\s+/g, ' '));
}

function normalize(name) {
  return name.replace(/[-_.]+/g, ' ').trim().toLowerCase().replace(/\s+/g, ' ');
}

function isNoise(text) {
  return NOISE_RE.test(text) ||
    /\b(?:please\s+)?(?:enable|allow|grant)\s+(?:access|permission)\s+to\s+(?:your\s+)?(?:microphone\s+and\s+(?:your\s+)?camera|camera\s+and\s+(?:your\s+)?microphone)\b/i.test(text) ||
    /^(?:From\s+.+\s+to\s+|\d{1,2}:\d{2}\s*(?:AM|PM)?)/i.test(text) ||
    /has (?:joined|left) the meeting|is waiting|https?:\/\//i.test(text) ||
    /^[A-Z]{1,3}$/.test(text.trim());
}

function parseChatAttendance(message, mixed, myGroup) {
  message = message.trim();
  if (!message || message.length > 200 || /https?:\/\/|[?!]/i.test(message)) return null;
  const ids = [...message.matchAll(/(?<!\d)\d{7,13}(?!\d)/g)];
  if (ids.length !== 1) return null;
  const sid = ids[0][0];
  const groups = [...message.matchAll(GROUP_RE)].map(m => (m[1] || m[2]).toUpperCase());
  if (new Set(groups).size > 1) return null;
  let group = groups[0] || '';
  if (!group) {
    let m = message.match(/(?<![A-Za-z])([A-Za-z])\s*\)?\s*$/);
    if (m && m.index > ids[0].index + sid.length) {
      group = m[1].toUpperCase();
      message = message.slice(0, m.index);
    } else {
      const before = message.slice(0, ids[0].index);
      m = before.match(/(?<=\s)([A-Za-z])\s*$/);
      if (m && before.slice(0, m.index).trim()) {
        group = m[1].toUpperCase();
        message = before.slice(0, m.index) + message.slice(ids[0].index);
      }
    }
  }
  const name = message.replace(GROUP_RE, ' ')
    .replace(/(?<!\d)\d{7,13}(?!\d)/g, ' ')
    .replace(/\b(?:student\s*(?:id|number|no\.?)|index\s*(?:number|no\.?)?|registration\s*(?:number|no\.?)|id)\s*[:#=-]?\s*/gi, ' ')
    .replace(/\b(?:full\s+name|student\s+name|name)\s*[:=]\s*/gi, ' ')
    .replace(/^\s*my\s+name\s+is\s+/i, '')
    .replace(/[,;:/_|()[\]{}]+/g, ' ')
    .trim().replace(/^[-\s]+|[-\s]+$/g, '').replace(/\s+/g, ' ');
  const words = name ? name.split(' ') : [];
  if (words.length < 1 || words.length > 5 || name.length > 80) return null;
  if (words.some(word => {
    const letters = word.replace(/^\.+|\.+$/g, '').replace(/[-'’]/g, '');
    return !/^\p{L}+$/u.test(letters) || CHAT_WORDS.has(letters.toLowerCase());
  })) return null;
  if (mixed && group !== myGroup) return null;
  return {name: stripAvatarInitials(name), student_id: sid, group};
}

const NAME_KEYS = ['name', 'fullname', 'studentname', 'student', 'studentfullname', 'displayname', 'participant', 'participantname', 'learner', 'learnername', 'attendee', 'username', 'candidate'];
const ID_KEYS = ['studentid', 'indexnumber', 'indexno', 'index', 'studentno', 'studentnumber', 'regno', 'registrationnumber', 'matricnumber', 'idnumber', 'sid', 'id', 'number', 'no', 'refno', 'referencenumber'];
const FIRST_KEYS = ['firstname', 'givenname', 'forename', 'first'];
const LAST_KEYS = ['lastname', 'surname', 'familyname', 'last'];
const MID_KEYS = ['middlename', 'othernames', 'othername', 'middle'];
const jkey = k => String(k).toLowerCase().replace(/[^a-z0-9]/g, '');
const scalar = v => typeof v === 'string' || typeof v === 'number' ? String(v).trim() : '';

function jsonEntry(obj) {
  const values = Object.fromEntries(Object.entries(obj).map(([k, v]) => [jkey(k), scalar(v)]));
  const firstValue = keys => keys.map(k => values[k]).find(Boolean) || '';
  const name = NAME_KEYS.map(k => values[k]).find(v => v && !/^\d+$/.test(v)) ||
    [firstValue(FIRST_KEYS), firstValue(MID_KEYS), firstValue(LAST_KEYS)].filter(Boolean).join(' ');
  return name ? {name, student_id: firstValue(ID_KEYS)} : null;
}

function walkJson(node, entries, lines) {
  if (typeof node === 'string') lines.push(node);
  else if (Array.isArray(node)) {
    if (node.length && node.every(Array.isArray)) {
      const hasHeader = node[0].map(jkey).some(k => [...NAME_KEYS, ...FIRST_KEYS, ...LAST_KEYS].includes(k));
      for (const row of node.slice(hasHeader ? 1 : 0)) {
        if (hasHeader) {
          const entry = jsonEntry(Object.fromEntries(node[0].map((h, i) => [h, row[i]])));
          if (entry) entries.push(entry);
        } else lines.push(row.map(scalar).filter(Boolean).join(' '));
      }
    } else node.forEach(item => walkJson(item, entries, lines));
  } else if (node && typeof node === 'object') {
    const entry = jsonEntry(node);
    if (entry) { entries.push(entry); return; }
    const containers = Object.values(node).filter(v => v && typeof v === 'object');
    if (!containers.length) {
      for (const [k, raw] of Object.entries(node)) {
        const v = scalar(raw);
        if (!v) continue;
        if (/^\d{5,}$/.test(k) && !/^\d+$/.test(v)) entries.push({name: v, student_id: k});
        else if (/^\d{5,}$/.test(v) && !/^\d+$/.test(k)) entries.push({name: k, student_id: v});
        else if (!/^\d+$/.test(v) && !ID_KEYS.includes(jkey(k))) lines.push(v);
      }
    } else containers.forEach(v => walkJson(v, entries, lines));
  }
}

async function parseRoster(content, filename) {
  const ext = path.extname(filename).toLowerCase();
  const entries = [], lines = [];
  if (ext === '.xlsx') {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(content);
    const sheet = wb.worksheets[0];
    if (!sheet) return [];
    const rows = [];
    sheet.eachRow({includeEmpty: false}, row => rows.push(row.values.slice(1).map(v => v == null ? '' : String(v).trim())));
    if (!rows.length) return [];
    const header = rows[0].map(v => v.toLowerCase());
    const nameCol = Math.max(0, header.findIndex(h => ['name', 'student_name', 'full_name', 'fullname'].includes(h)));
    const idCol = header.findIndex(h => ['id', 'student_id', 'index', 'index_number', 'student id', 'index number'].includes(h));
    const hasHeader = header.some(h => ['name', 'student_name', 'full_name', 'fullname', 'id', 'student_id', 'index'].includes(h));
    for (const row of rows.slice(hasHeader ? 1 : 0)) {
      if (row[nameCol] && row[nameCol].toLowerCase() !== 'none') entries.push({name: row[nameCol], student_id: idCol < 0 ? '' : (row[idCol] || '')});
    }
    return entries;
  }
  const text = content.toString('utf8').replace(/^\uFEFF/, '');
  if (ext === '.json') {
    let data;
    try { data = JSON.parse(text); }
    catch {
      data = text.split(/\r?\n/).map(s => s.trim().replace(/,$/, '')).filter(Boolean).map(s => {
        try { return JSON.parse(s); } catch { return s; }
      });
    }
    walkJson(data, entries, lines);
    const seen = new Set();
    for (let i = entries.length - 1; i >= 0; i--) {
      const key = `${normalize(entries[i].name)}\0${entries[i].student_id}`;
      if (seen.has(key)) entries.splice(i, 1); else seen.add(key);
    }
  } else lines.push(...text.split(/\r?\n/));
  for (let line of lines) {
    if (/^#{1,6}\s/.test(line.trim())) continue;
    line = line.trim().replace(/^[-*\d.]+\s*/, '').replace(/^[- *#>]+|[- *#>]+$/g, '');
    if (line.length < 3) continue;
    const sid = extractId(line);
    const name = line.replace(/[_(\-/|,\s]*\d{7,13}[_)\-/|,\s]*/g, ' ')
      .replace(/[\d_]|[^\p{L}\p{N}\s'\-]/gu, '').trim().replace(/\s+/g, ' ');
    if (name.length >= 3) entries.push({name, student_id: sid});
  }
  return entries;
}

class Attendance {
  constructor(emit) {
    this.emit = emit;
    this.seen = new Map();
    this.groups = new Set();
    this.classMode = '';
    this.myGroup = 'A';
    this.roster = [];
    this.rosterMode = false;
    this.rosterFilename = '';
    this.state = {phase: 'idle', meeting_url: '', filename: '', total_in_meeting: 0, stop: false, collected: [], ignored: [], absent: []};
  }
  isMixed() {
    if (this.classMode === 'single') return false;
    if (this.classMode === 'mixed') return true;
    return this.groups.size > 1 || (this.groups.size === 1 && !this.groups.has(this.myGroup));
  }
  addEntry(text) {
    text = text.trim();
    if (text.length < 3 || isNoise(text)) return;
    const sid = extractId(text), group = extractGroup(text);
    let name = cleanName(text);
    if (!name || name.length < 3) {
      if (!sid) return;
      name = `ID ${sid}`;
    } else if (/^[A-Z]{1,3}$/.test(name)) return;
    this.addParsedEntry(name, sid, group, 'participant');
  }
  addParsedEntry(name, sid, group, source) {
    const nk = normalize(name), key = sid || nk;
    const groupsChanged = Boolean(group && !this.groups.has(group));
    if (group) this.groups.add(group);
    let oldKey = this.seen.has(key) ? key : null;
    if (oldKey === null) {
      for (const [k, entry] of this.seen) {
        if (sid && entry.student_id && sid !== entry.student_id) continue;
        const a = new Set(normalize(entry.name).split(' ')), b = new Set(nk.split(' '));
        if (Math.min(a.size, b.size) >= 2 && ([...a].every(x => b.has(x)) || [...b].every(x => a.has(x)))) {
          oldKey = k; break;
        }
      }
    }
    if (oldKey !== null) {
      const old = this.seen.get(oldKey);
      let changed = groupsChanged;
      if (sid && !old.student_id) { old.student_id = sid; changed = true; }
      if (group && (!old.group || (source === 'chat' && old.source !== 'chat' && old.group !== group))) {
        old.group = group; changed = true;
      }
      if (source === 'chat' && (old.source !== 'chat' || old.name !== name)) {
        old.name = name; old.source = 'chat'; changed = true;
      } else if (old.source !== 'chat' && name.length > old.name.length) {
        old.name = name; changed = true;
      }
      if (sid && oldKey !== sid && !this.seen.has(sid)) { this.seen.delete(oldKey); this.seen.set(sid, old); }
      if (changed) this.rebuild();
      return;
    }
    this.seen.set(key, {name, student_id: sid || '', group: group || '', source});
    const mixed = this.isMixed(), tag = sid ? `ID:${sid}` : 'NO-ID';
    const reason = mixed ? (group && group !== this.myGroup ? `not in Group ${this.myGroup} (Grp ${group})` :
      (!group ? (sid ? 'no group tag' : 'no group tag + no student ID') : '')) : (!sid ? 'no student ID' : '');
    this.emit('name', {name, student_id: sid || '', group: group || '', status: reason ? 'ignored' : 'collected', reason});
    this.emit('log', {text: reason ? `Not included: ${name} (${tag}). Reason: ${reason}` : `Added: ${name} (${tag})${group ? ` [Grp ${group}]` : ''}`});
    this.rebuild();
  }
  rosterMatch(name, sid) {
    const zn = normalize(name), zt = new Set(zn.split(' '));
    let best = null, score = 0;
    for (const r of this.roster) {
      const rn = normalize(r.name), rt = new Set(rn.split(' '));
      if (zn === rn || (sid && r.student_id && sid === r.student_id)) return r;
      const common = [...zt].filter(v => rt.has(v)).length, smaller = Math.min(zt.size, rt.size);
      const value = common === smaller && smaller >= 2 ? common * 10 : common >= 2 ? common : 0;
      if (value > score) { best = r; score = value; }
    }
    return score >= 2 ? best : null;
  }
  rebuild() {
    const collected = [], ignored = [], matched = new Set(), mixed = this.isMixed();
    for (const entry of [...this.seen.values()].sort((a, b) => a.name.toLowerCase().localeCompare(b.name.toLowerCase()))) {
      const {source, ...v} = entry;
      if (mixed && v.group !== this.myGroup) {
        ignored.push({...v, reason: v.group ? `not in Group ${this.myGroup} (Grp ${v.group})` : (v.student_id ? 'no group tag' : 'no group tag + no student ID')});
        continue;
      }
      if (this.rosterMode && this.roster.length) {
        const match = this.rosterMatch(v.name, v.student_id);
        if (!match) { ignored.push({...v, reason: 'not on roster'}); continue; }
        const rn = normalize(match.name);
        if (!matched.has(rn)) {
          matched.add(rn);
          collected.push({name: match.name, student_id: match.student_id || v.student_id, group: v.group});
        }
      } else if (mixed || v.student_id) collected.push(v);
      else ignored.push({...v, reason: 'no student ID'});
    }
    const absent = this.rosterMode && this.roster.length ? this.roster.filter(r => !matched.has(normalize(r.name)))
      .map(r => ({name: r.name, student_id: r.student_id || '', group: '', reason: 'absent'})) : [];
    Object.assign(this.state, {collected, ignored, absent});
    this.emit('stats', {collected: collected.length, ignored: ignored.length, total: this.state.total_in_meeting,
      groups: [...this.groups].sort(), mixed, absent: absent.length});
    this.emit('rebuild', {collected, ignored, absent: absent.map(({name, student_id}) => ({name, student_id}))});
  }
}

module.exports = {Attendance, extractId, extractGroup, cleanName, normalize, isNoise, stripAvatarInitials, parseChatAttendance, parseRoster};
