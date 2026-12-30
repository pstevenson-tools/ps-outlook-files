/*! ps-outlook-files 1.0.0 | (c) 2026 Peter Stevenson | MIT License | https://app.p-stevenson.com/dev-tools/outlook-msg-opener/ */
(function (root, make) {
  if (typeof module === 'object' && module.exports) module.exports = make();
  else root.PSOutlook = make();
})(typeof self !== 'undefined' ? self : this, function () {
'use strict';
/**
 * Opens the two files only Outlook likes: winmail.dat and .msg. Everything happens in the browser.
 * The formats are public. Microsoft calls them MS-OXTNEF, MS-CFB, MS-OXMSG and MS-OXRTFEX.
 */
const PAGES = { 874: 'windows-874', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 1200: 'utf-16le', 1201: 'utf-16be', 10000: 'macintosh', 20127: 'windows-1252', 20866: 'koi8-r', 20932: 'euc-jp', 21866: 'koi8-u', 28591: 'iso-8859-1', 28592: 'iso-8859-2', 28595: 'iso-8859-5', 28597: 'iso-8859-7', 28605: 'iso-8859-15', 50220: 'iso-2022-jp', 50221: 'iso-2022-jp', 51932: 'euc-jp', 51949: 'euc-kr', 54936: 'gb18030', 65001: 'utf-8' };
const words = (bytes, page) => {
  const name = PAGES[page] || (page >= 1250 && page <= 1258 ? `windows-${page}` : 'windows-1252');
  try { return new TextDecoder(name).decode(bytes); } catch { return new TextDecoder('windows-1252').decode(bytes); }
};
/** Old messages name a country and not an alphabet, so the country has to do. */
const PLACES = { 0x01: 1256, 0x04: 936, 0x05: 1250, 0x08: 1253, 0x0d: 1255, 0x0e: 1250, 0x11: 932, 0x12: 949, 0x15: 1250, 0x19: 1251, 0x1e: 874, 0x1f: 1254, 0x22: 1251, 0x2a: 1258 };
const pageOf = (p) => { const place = p.get(0x3ff1); return p.get(0x3ffd) || (place === 0x404 || place === 0xc04 ? 950 : PLACES[place & 1023]) || p.get(0x3fde) || 1252; };
const noEnd = (s) => { const i = s.indexOf('\0'); return i < 0 ? s : s.slice(0, i); };
const asBytes = (d) => (d instanceof Uint8Array ? d : new Uint8Array(d));
const viewOf = (b) => new DataView(b.buffer, b.byteOffset, b.byteLength);
/** Windows counts time in tenths of a microsecond since 1601. */
const winTime = (lo, hi) => { const ms = (hi * 4294967296 + lo) / 10000 - 11644473600000; return ms > -5e12 && ms < 2.5e14 ? new Date(ms) : null; };
/** What Outlook writes when it has no date to give. */
const real = (d) => (d && d.getUTCFullYear() < 4000 && d.getUTCFullYear() > 1601 ? d : null);

const TYPES = { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff', txt: 'text/plain', csv: 'text/csv', html: 'text/html', htm: 'text/html', ics: 'text/calendar', vcf: 'text/vcard', eml: 'message/rfc822', zip: 'application/zip', doc: 'application/msword', xls: 'application/vnd.ms-excel', ppt: 'application/vnd.ms-powerpoint', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', rtf: 'application/rtf', mp3: 'audio/mpeg', wav: 'audio/wav', mp4: 'video/mp4', json: 'application/json', xml: 'application/xml' };
/** Names come from a stranger, so no folders, no odd characters and nothing Windows can't save. */
const safeName = (s, spare = 'attachment') => {
  let n = String(s || '').replace(/\0[\s\S]*$/, '').split(/[\\/]/).pop().replace(/[\u0000-\u001f\u007f\u200e\u200f\u202a-\u202e\u2066-\u2069<>:"|?*]/g, '').replace(/^[.\s]+|[.\s]+$/g, '').slice(0, 180);
  if (/^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i.test(n)) n = `_${n}`;
  return n || spare;
};
const typeFor = (name, said) => (said && /^[\w.+-]+\/[\w.+-]+$/.test(said) ? said.toLowerCase() : TYPES[(/\.(\w+)$/.exec(name) || [])[1]?.toLowerCase()] || 'application/octet-stream');
/** Some arrive with no ending. A few kinds are easy to spot from their first letters. */
const guess = (name, d) => { if (/\.\w{1,8}$/.test(name)) return name; const s = String.fromCharCode(...d.subarray(0, 4)); return name + (s === '%PDF' ? '.pdf' : s.slice(1) === 'PNG' ? '.png' : s.startsWith('\xff\xd8\xff') ? '.jpg' : s === 'GIF8' ? '.gif' : ''); };
/** Two attachments can share a name. A folder can't hold both, so the second becomes "name (2).pdf". */
const apart = (files) => {
  const used = new Set();
  for (const f of files) {
    const dot = /\.\w+$/.exec(f.name)?.index ?? f.name.length, was = f.name;
    for (let i = 2; used.has(f.name.toLowerCase()); i++) f.name = `${was.slice(0, dot)} (${i})${was.slice(dot)}`;
    used.add(f.name.toLowerCase());
  }
  return files;
};

/* ---------- Outlook's own way of squeezing rich text ---------- */
const START = '{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript \\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx';
function unpackRtf(data) {
  const b = asBytes(data);
  if (b.length < 16) return new Uint8Array(0);
  const v = viewOf(b), full = v.getUint32(4, true), kind = v.getUint32(8, true);
  if (kind === 0x414c454d) return b.slice(16, 16 + full);
  if (kind !== 0x75465a4c) throw new Error('The words in this message are packed in a way I don’t know.');
  const dict = new Uint8Array(4096), out = new Uint8Array(Math.min(full, 200e6));
  dict.fill(32);
  for (let i = 0; i < START.length; i++) dict[i] = START.charCodeAt(i);
  let w = START.length, n = 0, i = 16;
  const end = Math.min(b.length, v.getUint32(0, true) + 4);
  while (i < end && n < out.length) {
    const flags = b[i++];
    for (let bit = 0; bit < 8 && i < end && n < out.length; bit++) {
      if (flags & (1 << bit)) {
        if (i + 1 >= end) return out.subarray(0, n);
        const pair = (b[i] << 8) | b[i + 1], from = pair >> 4;
        i += 2;
        if (from === w) return out.subarray(0, n);
        for (let k = 0; k < (pair & 15) + 2 && n < out.length; k++) { const c = dict[(from + k) & 4095]; out[n++] = c; dict[w] = c; w = (w + 1) & 4095; }
      } else { const c = b[i++]; out[n++] = c; dict[w] = c; w = (w + 1) & 4095; }
    }
  }
  return out.subarray(0, n);
}

const SETS = { 0: 1252, 77: 10000, 128: 932, 129: 949, 134: 936, 136: 950, 161: 1253, 162: 1254, 163: 1258, 177: 1255, 178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250 };
const SAYS = { par: '\n', line: '\n', sect: '\n', page: '\n', row: '\n', cell: '\t', tab: '\t', lquote: '‘', rquote: '’', ldblquote: '“', rdblquote: '”', bullet: '•', endash: '–', emdash: '—' };
const SKIP = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object', 'header', 'footer', 'headerl', 'headerr', 'headerf', 'footerl', 'footerr', 'footerf', 'listtable', 'listoverridetable', 'generator', 'xmlnstbl', 'themedata', 'colorschememapping', 'datastore', 'latentstyles', 'rsidtbl', 'fldinst', 'pntext', 'mmathPr']);
/**
 * Reads rich text. Outlook often hides a whole web page inside it; when it did, you get that page back as `html`.
 * Otherwise you get the plain words as `text`.
 */
function readRtf(data) {
  const b = asBytes(data), s = new TextDecoder('iso-8859-1').decode(b); // one letter per byte
  const wrapped = /\\fromhtml1?(?![0-9])/.test(s.slice(0, 2000)), plain = /\\fromtext/.test(s.slice(0, 2000));
  let page = +(/\\ansicpg(\d+)/.exec(s.slice(0, 2000)) || [])[1] || 1252, out = '', held = [];
  const fonts = {};
  const base = page;
  let g = { skip: false, tag: false, hide: false, uc: 1, font: null, fonts: false, page };
  const stack = [];
  const flush = () => { if (held.length) { const t = words(new Uint8Array(held), g.page); held = []; if (!g.skip && !(wrapped && g.hide)) out += t; } };
  const say = (t) => { flush(); if (!g.skip && !(wrapped && g.hide)) out += t; };
  let eat = 0, star = false;
  for (let i = 0; i < s.length;) {
    const c = s[i];
    if (c === '{') { flush(); stack.push({ ...g }); star = false; i++; continue; }
    if (c === '}') { flush(); g = stack.pop() ?? g; star = false; i++; continue; }
    if (c === '\r' || c === '\n') { i++; continue; }
    if (c !== '\\') {
      if (eat) { eat--; i++; continue; }
      if (held.length || c.charCodeAt(0) > 127) held.push(c.charCodeAt(0)); else if (!g.skip && !(wrapped && g.hide)) out += c;
      star = false; i++; continue;
    }
    const n = s[i + 1];
    if (n === "'") {
      const code = parseInt(s.slice(i + 2, i + 4), 16);
      i += 4;
      if (eat) eat--; else if (Number.isFinite(code)) held.push(code);
      continue;
    }
    if (!/[a-z]/i.test(n ?? '')) {
      i += 2;
      if (n === '*') { star = true; continue; }
      if (eat && n !== '\r' && n !== '\n') { eat--; continue; }
      if (n === '~') say('\u00a0'); else if (n === '_') say('\u2011'); else if (n === '\r' || n === '\n') say('\n'); else if (n === '-') { /* only a hint for where a word may break */ } else say(n ?? '');
      continue;
    }
    const m = /^([a-z]+)(-?\d+)? ?/i.exec(s.slice(i + 1, i + 60)), [all, word, num] = m;
    i += 1 + all.length;
    flush();
    if (word === 'bin') { i += Math.max(0, +num || 0); continue; }
    if (star) {
      star = false;
      if (word === 'htmltag') { g.tag = true; g.skip = false; g.hide = false; continue; }
      g.skip = true;
      if (word !== 'fonttbl') continue;
    }
    if (word === 'fonttbl') { g.fonts = true; g.skip = true; continue; }
    if (word === 'f') { g.font = num; if (!g.fonts && !g.tag) g.page = fonts[num] ?? base; continue; }
    if (word === 'fcharset' && g.fonts) { fonts[g.font] = SETS[num] ?? base; continue; }
    if (word === 'cpg' && g.fonts) { fonts[g.font] = +num; continue; }
    if (word === 'uc') { g.uc = +num; continue; }
    if (word === 'u') { if (!eat) say(String.fromCharCode(((+num % 65536) + 65536) % 65536)); eat = g.uc; continue; }
    eat = 0;
    if (word === 'htmlrtf') { g.hide = num !== '0'; continue; }
    if (SKIP.has(word) && !g.tag) { g.skip = true; continue; }
    if (word === 'plain') { g.page = base; continue; }
    if (SAYS[word]) say(wrapped && SAYS[word] === '\n' ? '\r\n' : SAYS[word]);
  }
  flush();
  if (wrapped) return { html: out.trim(), text: '' };
  return { html: '', text: (plain ? out : out.replace(/[ \t]+\n/g, '\n')).trim() };
}

/* ---------- One set of rules for the labels both files use ---------- */
const str = (p, ...ids) => { for (const id of ids) { const v = p.get(id); if (typeof v === 'string' && v) return v; } return ''; };
/** Work addresses inside a company look like /O=ACME/CN=PAT. They're no use to anybody else. */
const email = (...all) => all.find((x) => x && x.includes('@') && !x.startsWith('/')) || '';
function shape(p, people, files, hints = {}) {
  const page = p.get(0x3fde) || p.get(0x3ffd) || hints.page || 1252;
  let html = p.get(0x1013) ?? '', text = str(p, 0x1000), rtf = null;
  const notes = [];
  if (html instanceof Uint8Array) html = words(html, page);
  html = noEnd(html || '');
  const packed = p.get(0x1009);
  if (packed instanceof Uint8Array && packed.length > 16) {
    try {
      rtf = unpackRtf(packed);
      if (!html) { const r = readRtf(rtf); html = r.html; text ||= r.text; }
    } catch (e) { notes.push(e.message); }
  }
  text = text.replace(/\r\n?/g, '\n').replace(/\0+$/, '').trim();
  const from = { name: str(p, 0x0042, 0x0c1a), email: email(str(p, 0x5d02), str(p, 0x5d01), str(p, 0x0065), str(p, 0x0c1f)) };
  if (!from.name && hints.from) Object.assign(from, hints.from);
  if (!from.email) { const h = /^from:[ \t]*(?:[^\n<]*<([^>\n]+@[^>\n]+)>|([^\s<>]+@[^\s<>]+))/im.exec(str(p, 0x007d)); if (h) from.email = h[1] || h[2]; }
  if (from.name === from.email || /^\/o=/i.test(from.name)) from.name = '';
  const kind = String(p.get(0x001a) || hints.kind || 'IPM.Note').toLowerCase();
  const out = {
    kind: /appointment|schedule|meeting/.test(kind) ? 'meeting' : /contact/.test(kind) ? 'contact' : /stickynote/.test(kind) ? 'note' : /\.task/.test(kind) ? 'task' : /distlist/.test(kind) ? 'list' : 'mail',
    subject: str(p, 0x0037, 0x0e1d, 0x3001) || hints.subject || '', from, to: people.filter((x) => x.kind === 'to'), cc: people.filter((x) => x.kind === 'cc'), bcc: people.filter((x) => x.kind === 'bcc'),
    date: real(p.get(0x0039)) || real(p.get(0x0e06)) || hints.date || real(p.get(0x3007)) || null,
    id: str(p, 0x1035), replyTo: str(p, 0x1042), references: str(p, 0x1039), headers: str(p, 0x007d).replace(/\r\n?/g, '\n').trim(),
    html, text, rtf, files: apart(files), draft: hints.unsent === true, notes,
  };
  const start = real(p.get('appt:820d')) || real(p.get('common:8516')) || real(p.get(0x0060)), end = real(p.get('appt:820e')) || real(p.get('common:8517')) || real(p.get(0x0061));
  if (out.kind === 'meeting' && start) out.event = { start, end, where: str(p, 'appt:8208'), allDay: p.get('appt:8215') === true };
  if (out.kind === 'contact') out.contact = {
    name: str(p, 0x3001), first: str(p, 0x3a06), last: str(p, 0x3a11), company: str(p, 0x3a16), title: str(p, 0x3a17), web: str(p, 0x3a51),
    emails: ['contact:8083', 'contact:8093', 'contact:80a3'].map((k) => str(p, k)).filter((x) => x.includes('@')),
    phones: [['work', 0x3a08], ['mobile', 0x3a1c], ['home', 0x3a09], ['fax', 0x3a24]].map(([type, id]) => ({ type, number: str(p, id) })).filter((x) => x.number),
  };
  return out;
}
/** An email inside an email becomes a file any mail app can open. */
const inner = (m) => { const eml = new TextEncoder().encode(toEml(m)); return { name: `${safeName(m.subject, 'message').slice(0, 100)}.eml`, type: 'message/rfc822', data: eml, message: m }; };

/* ---------- winmail.dat ---------- */
const SIGN = 0x223e9f78;
const SETS_BY_ID = { '00062002-0000-0000-c000-000000000046': 'appt', '00062004-0000-0000-c000-000000000046': 'contact', '00062008-0000-0000-c000-000000000046': 'common' };
const guid = (b) => { const h = [...b].map((x) => x.toString(16).padStart(2, '0')); return `${h[3]}${h[2]}${h[1]}${h[0]}-${h[5]}${h[4]}-${h[7]}${h[6]}-${h[8]}${h[9]}-${h.slice(10, 16).join('')}`; };
const fixed = (v, at, t) => {
  if (t === 2) return v.getInt16(at, true);
  if (t === 3 || t === 10) return v.getInt32(at, true);
  if (t === 11) return v.getUint16(at, true) !== 0;
  if (t === 64) return winTime(v.getUint32(at, true), v.getUint32(at + 4, true));
  if (t === 5 || t === 7) return v.getFloat64(at, true);
  if (t === 4) return v.getFloat32(at, true);
  return null;
};
const recipients = (b, page) => {
  // The same list, once per person, with a count in front
  const v = viewOf(b), people = [];
  let at = 4;
  for (let left = b.length > 4 ? v.getUint32(0, true) : 0; left > 0; left--) {
    const one = walk(b, at, page);
    at = one.at;
    people.push(person(one.p));
  }
  return people;
};
const person = (p) => {
  const addr = email(str(p, 0x39fe), str(p, 0x3003), str(p, 0x5ff6)), name = str(p, 0x5ff6, 0x3001);
  return { name: name === addr ? '' : name, email: addr, kind: { 1: 'to', 2: 'cc', 3: 'bcc' }[(p.get(0x0c15) ?? 1) & 15] ?? 'to' };
};
function readWinmail(data) {
  const b = asBytes(data), v = viewOf(b);
  if (b.length < 6 || v.getUint32(0, true) !== SIGN) throw new Error('This isn’t a winmail.dat file. They’re sometimes renamed, but the inside always starts the same way.');
  let at = 6, page = 1252, main = new Map(), people = [], cut = false;
  const hints = { page: 0 }, files = [];
  let file = null;
  const time = (d) => { if (d.length < 12) return null; const t = viewOf(d); return new Date(Date.UTC(t.getUint16(0, true), t.getUint16(2, true) - 1, t.getUint16(4, true), t.getUint16(6, true), t.getUint16(8, true), t.getUint16(10, true))); };
  while (at + 9 <= b.length) {
    const level = b[at], id = v.getUint16(at + 1, true), n = v.getUint32(at + 5, true);
    if (level !== 1 && level !== 2) break; // some mail servers add junk at the end
    at += 9;
    if (at + n > b.length) cut = true;
    const d = b.subarray(at, Math.min(b.length, at + n));
    at += n + 2;
    try {
      if (id === 0x9007 && d.length >= 4) { page = viewOf(d).getUint32(0, true); hints.page = page; } else if (id === 0x8008) hints.kind = noEnd(words(d, 1252));
      else if (id === 0x8004) hints.subject = noEnd(words(d, page));
      else if (id === 0x8005) hints.date = time(d);
      else if (id === 0x800c) hints.body = noEnd(words(d, page));
      else if (id === 0x8000 && d.length > 8) { const t = viewOf(d), nl = t.getUint16(4, true), al = t.getUint16(6, true); hints.from = { name: noEnd(words(d.subarray(8, 8 + nl), page)), email: noEnd(words(d.subarray(8 + nl, 8 + nl + al), page)).replace(/^smtp:/i, '') }; } else if (id === 0x9003) main = walk(d, 0, page).p;
      else if (id === 0x9004) people = recipients(d, page);
      else if (id === 0x9002) files.push(file = { props: new Map() });
      else if (level === 2) {
        if (!file) files.push(file = { props: new Map() });
        if (id === 0x8010) file.title = noEnd(words(d, page));
        else if (id === 0x800f) file.data = d;
        else if (id === 0x9005) file.props = walk(d, 0, page).p;
      }
    } catch { cut = true; }
  }
  if (hints.body && !main.get(0x1000)) main.set(0x1000, hints.body);
  const done = [];
  files.forEach((f, i) => {
    const p = f.props, obj = p.get(0x3701);
    let d = f.data ?? null;
    if (obj instanceof Uint8Array && (!d || d.length === 0 || p.get(0x3705) === 5)) {
      const body = obj.subarray(16); // the first 16 bytes only say what kind of thing it is
      if (body.length > 6 && viewOf(body).getUint32(0, true) === SIGN) { try { done.push(inner(readWinmail(body))); return; } catch { /* keep it as a plain file */ } }
      d = body.length ? body : obj;
    }
    if (!d) return;
    const name = guess(safeName(str(p, 0x3707, 0x3704) || f.title || str(p, 0x3001), `attachment-${i + 1}`), d);
    done.push({ name, type: typeFor(name, str(p, 0x370e)), data: d.slice(), ...(str(p, 0x3712) ? { cid: str(p, 0x3712) } : {}) });
  });
  const out = shape(main, people, done, hints);
  if (cut) out.notes.push('Part of this file is missing or damaged. I saved what I could read.');
  return out;
}
/** Reads one packed list of labels and values, and says where it ended. Every length is checked, because these files get cut short. */
function walk(b, at, page) {
  const v = viewOf(b), p = new Map();
  let i = at;
  const need = (n) => { if (n < 0 || i + n > b.length) throw new Error('cut short'); };
  const u32 = () => { need(4); i += 4; return v.getUint32(i - 4, true); };
  const pad = (n) => n + ((4 - (n % 4)) % 4);
  try {
    for (let left = u32(); left > 0; left--) {
      need(4);
      const type = v.getUint16(i, true), t = type & 0xfff;
      let id = v.getUint16(i + 2, true);
      i += 4;
      if (id >= 0x8000) {
        need(16);
        const set = SETS_BY_ID[guid(b.subarray(i, i + 16))] ?? 'other';
        i += 16;
        if (u32() === 0) id = `${set}:${u32().toString(16)}`;
        else { const n = u32(); need(n); id = `${set}:${noEnd(words(b.subarray(i, i + n), 1200))}`; i += pad(n); }
      }
      const long = t === 0x1e || t === 0x1f || t === 0x0d || t === 0x102, many = (type & 0x1000) !== 0;
      for (let k = 0, count = long || many ? u32() : 1; k < count; k++) {
        let val;
        if (long) {
          const n = u32();
          need(n);
          const d = b.subarray(i, i + n);
          val = t === 0x1e ? noEnd(words(d, page)) : t === 0x1f ? noEnd(words(d, 1200)) : d;
          i += pad(n);
        } else {
          const n = t === 0x48 ? 16 : [5, 6, 7, 0x14, 0x40].includes(t) ? 8 : 4;
          need(n);
          val = fixed(v, i, t);
          i += n;
        }
        if (k === 0) p.set(id, val);
      }
    }
  } catch (e) { if (!p.size) throw e; }
  return { p, at: i };
}

/* ---------- .msg, which is a tiny disk with folders and files in it ---------- */
const NONE = 0xffffffff;
function openDisk(b) {
  const v = viewOf(b);
  if (b.length < 512 || v.getUint32(0, true) !== 0xe011cfd0 || v.getUint32(4, true) !== 0xe11ab1a1) throw new Error('This isn’t an Outlook .msg file.');
  const big = 1 << v.getUint16(30, true), small = 1 << v.getUint16(32, true), cut = v.getUint32(56, true);
  if (big !== 512 && big !== 4096) throw new Error('This .msg file is damaged.');
  const most = Math.ceil(b.length / big) + 1, spot = (n) => (n + 1) * big;
  const list = [];
  for (let i = 0; i < 109; i++) { const x = v.getUint32(76 + i * 4, true); if (x < 0xfffffffa) list.push(x); }
  for (let next = v.getUint32(68, true), turns = 0; next < 0xfffffffa && turns < most && spot(next) + big <= b.length; turns++) {
    for (let i = 0; i < big / 4 - 1; i++) { const x = v.getUint32(spot(next) + i * 4, true); if (x < 0xfffffffa) list.push(x); }
    next = v.getUint32(spot(next) + big - 4, true);
  }
  const fat = new Uint32Array(list.length * (big / 4)).fill(NONE);
  list.forEach((x, k) => { if (spot(x) + big <= b.length) for (let i = 0; i < big / 4; i++) fat[k * (big / 4) + i] = v.getUint32(spot(x) + i * 4, true); });
  const chain = (first, table, limit) => { const out = []; for (let x = first; x < 0xfffffffa && out.length < limit; x = table[x] ?? NONE) out.push(x); return out; };
  const read = (first, length) => {
    const at = chain(first, fat, most), out = new Uint8Array(at.length * big);
    at.forEach((x, i) => { if (spot(x) < b.length) out.set(b.subarray(spot(x), Math.min(b.length, spot(x) + big)), i * big); });
    return length === undefined ? out : out.subarray(0, Math.min(length, out.length));
  };
  const dir = read(v.getUint32(48, true)), dv = viewOf(dir), items = [];
  for (let i = 0; i + 128 <= dir.length; i += 128) items.push({ name: words(dir.subarray(i, i + Math.max(0, Math.min(64, dv.getUint16(i + 64, true)) - 2)), 1200), type: dir[i + 66], left: dv.getUint32(i + 68, true), right: dv.getUint32(i + 72, true), child: dv.getUint32(i + 76, true), first: dv.getUint32(i + 116, true), size: dv.getUint32(i + 120, true) });
  if (!items.length) throw new Error('This .msg file is damaged.');
  const miniRaw = read(v.getUint32(60, true)), mv = viewOf(miniRaw), mini = new Uint32Array(miniRaw.length >> 2);
  for (let i = 0; i < mini.length; i++) mini[i] = mv.getUint32(i * 4, true);
  const pool = read(items[0].first, items[0].size);
  const file = (e) => {
    if (e.size >= cut) return read(e.first, e.size);
    const at = chain(e.first, mini, Math.ceil(e.size / small) + 1), out = new Uint8Array(at.length * small);
    at.forEach((x, i) => out.set(pool.subarray(x * small, (x + 1) * small), i * small));
    return out.subarray(0, e.size);
  };
  const inside = (e) => {
    const out = new Map(), todo = [e.child], seen = new Set();
    while (todo.length) { const i = todo.pop(); if (i >= items.length || seen.has(i)) continue; seen.add(i); const x = items[i]; out.set(x.name.toLowerCase(), x); todo.push(x.left, x.right); }
    return out;
  };
  return { root: items[0], file, inside };
}
function readFolder(disk, folder, depth, namesIn, pageIn) {
  const kids = disk.inside(folder), p = new Map(), raw = kids.get('__properties_version1.0');
  // Labels above 8000 mean something different in each file. This list says what.
  let names = namesIn;
  const map = kids.get('__nameid_version1.0');
  if (map) {
    const t = disk.inside(map), get = (n) => { const e = t.get(n); return e ? disk.file(e) : new Uint8Array(0); };
    const ids = get('__substg1.0_00020102'), rows = get('__substg1.0_00030102'), rv = viewOf(rows);
    names = new Map();
    for (let i = 0; i + 8 <= rows.length; i += 8) {
      const what = rv.getUint32(i, true), more = rv.getUint16(i + 4, true), set = more >> 1;
      if (more & 1 || set < 3) continue;
      const k = SETS_BY_ID[guid(ids.subarray((set - 3) * 16, (set - 2) * 16))];
      if (k) names.set(0x8000 + rv.getUint16(i + 6, true), `${k}:${what.toString(16)}`);
    }
  }
  const key = (id) => (id >= 0x8000 ? names?.get(id) ?? id : id);
  if (raw) {
    const d = disk.file(raw), v = viewOf(d);
    const skip = depth === 'item' ? 8 : depth === 'inner' ? 24 : 32;
    for (let i = skip; i + 16 <= d.length; i += 16) { const t = v.getUint16(i, true); if ([2, 3, 4, 5, 7, 11, 64].includes(t)) p.set(key(v.getUint16(i + 2, true)), fixed(v, i + 8, t)); }
  }
  const page = p.has(0x3ffd) || p.has(0x3ff1) || !pageIn ? pageOf(p) : pageIn;
  for (const [name, e] of kids) {
    const m = /^__substg1\.0_([0-9a-f]{4})([0-9a-f]{4})$/.exec(name);
    if (!m || e.type !== 2) continue;
    const id = key(parseInt(m[1], 16)), t = parseInt(m[2], 16);
    if (t === 0x1f) p.set(id, noEnd(words(disk.file(e), 1200))); else if (t === 0x1e) p.set(id, noEnd(words(disk.file(e), page))); else if (t === 0x102) p.set(id, disk.file(e));
  }
  return { p, kids, names, page };
}
function readMessage(disk, folder, level, namesIn) {
  const { p, kids, names, page } = readFolder(disk, folder, level ? 'inner' : 'top', namesIn), people = [], files = [], notes = [];
  const flags = p.get(0x0e07) ?? 0;
  for (const [name, e] of [...kids].sort(([a], [b]) => (a < b ? -1 : 1))) {
    if (e.type !== 1) continue;
    if (name.startsWith('__recip_version1.0')) people.push(person(readFolder(disk, e, 'item', names, page).p));
    if (!name.startsWith('__attach_version1.0')) continue;
    const a = readFolder(disk, e, 'item', names, page), how = a.p.get(0x3705), sub = a.kids.get('__substg1.0_3701000d');
    let label = str(a.p, 0x3707, 0x3704, 0x3001);
    const data = a.p.get(0x3701), ext = str(a.p, 0x3703);
    if (sub && how === 5 && level < 8) { files.push(inner(readMessage(disk, sub, level + 1, names))); continue; }
    if (label && ext && !/\.\w{1,8}$/.test(label)) label += ext;
    const clean = safeName(label, `attachment-${files.length + 1}`);
    if (!(data instanceof Uint8Array)) {
      const link = str(a.p, 0x370d, 0x3708);
      notes.push(/^https?:/i.test(link) ? `“${clean}” isn’t inside. It’s a link to a shared file: ${link}` : sub ? `“${clean}” is an object from another Office program, and it can’t be saved by itself.` : `“${clean}” is listed, but it isn’t inside the file.`);
      continue;
    }
    const cid = str(a.p, 0x3712), full = guess(clean, data);
    files.push({ name: full, type: typeFor(full, str(a.p, 0x370e)), data: data.slice(), ...(cid ? { cid } : {}), ...(a.p.get(0x7ffe) === true ? { hidden: true } : {}) });
  }
  const out = shape(p, people, files, { unsent: (flags & 8) !== 0 });
  out.notes.push(...notes);
  return out;
}
function readMsg(data) {
  const disk = openDisk(asBytes(data));
  if (![...disk.inside(disk.root).keys()].some((k) => k.startsWith('__properties') || k.startsWith('__substg'))) throw new Error('This is an older Office file, such as a Word or Excel document. It isn’t an email.');
  return readMessage(disk, disk.root, 0, null);
}

/* ---------- Back out as .eml, which nearly every mail app opens ---------- */
const b64 = (b) => { let s = ''; for (let i = 0; i < b.length; i += 8190) s += String.fromCharCode.apply(null, b.subarray(i, i + 8190)); return btoa(s); };
const lines = (s) => s.replace(/.{76}(?=.)/g, '$&\r\n');
const packText = (s) => lines(b64(new TextEncoder().encode(s.replace(/\r?\n/g, '\r\n'))));
/** Header words with accents or emoji are written in a code every mail app can read, a short piece at a time. */
const word = (s) => {
  const t = String(s ?? '').replace(/[\r\n]+/g, ' ').trim();
  if (!/[^\x20-\x7e]/.test(t)) return t;
  const parts = [];
  let part = '';
  for (const c of t) { if (new TextEncoder().encode(part + c).length > 42) { parts.push(part); part = ''; } part += c; }
  return [...parts, part].map((x) => `=?utf-8?B?${b64(new TextEncoder().encode(x))}?=`).join('\r\n ');
};
const who = (x) => { const name = String(x.name || '').replace(/["\\\r\n]/g, ''); const at = String(x.email || '').replace(/[\s<>]/g, ''); return name ? `${/[^\x20-\x7e]/.test(name) ? word(name) : `"${name}"`} <${at}>` : at; };
const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const two = (n) => String(n).padStart(2, '0');
const stamp = (d) => `${DAYS[d.getUTCDay()]}, ${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()} ${two(d.getUTCHours())}:${two(d.getUTCMinutes())}:${two(d.getUTCSeconds())} +0000`;
const label = (n) => (/[^\x20-\x7e]/.test(n) ? `filename*=utf-8''${encodeURIComponent(n).replace(/['()*]/g, (c) => `%${c.charCodeAt(0).toString(16)}`)}` : `filename="${n.replace(/["\\]/g, '')}"`);
/**
 * Writes a message as .eml text. The original headers are kept when there are any.
 * With { draft: true } Outlook opens it ready to send, not as something you received.
 */
function toEml(mail, options = {}) {
  let turn = 0;
  const seed = Array.from(new TextEncoder().encode(`${mail.subject}${mail.text}`.slice(0, 5000))).reduce((h, c) => (Math.imul(h, 31) + c) >>> 0, 7).toString(36);
  const group = (kind, parts) => { const mark = `=_ps_${seed}_${++turn}`; return `Content-Type: multipart/${kind}; boundary="${mark}"\r\n\r\n${parts.map((x) => `--${mark}\r\n${x}\r\n`).join('')}--${mark}--\r\n`; };
  const used = (f) => f.cid && mail.html && mail.html.toLowerCase().includes(`cid:${f.cid.toLowerCase()}`);
  const text = mail.text || (mail.html ? mail.html.replace(/<(style|script|title)[\s\S]*?<\/\1>|<!--[\s\S]*?-->/gi, '').replace(/<br\s*\/?>|<\/(p|div|tr|h\d|li)>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#(\d+);/g, (all, n) => (+n < 0x110000 ? String.fromCodePoint(+n) : all)).replace(/&amp;/g, '&').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*\n\s*/g, '\n\n').trim() : '');
  const plain = `Content-Type: text/plain; charset=utf-8\r\nContent-Transfer-Encoding: base64\r\n\r\n${packText(text)}\r\n`;
  // The page may still name its old alphabet. It's all utf-8 from here on.
  let body = mail.html ? group('alternative', [plain, `Content-Type: text/html; charset=utf-8\r\nContent-Transfer-Encoding: base64\r\n\r\n${packText(mail.html.replace(/(<meta[^>]+charset=["']?)[\w-]+/gi, '$1utf-8'))}\r\n`]) : plain;
  const attach = (f, how) => (f.type === 'message/rfc822'
    ? `Content-Type: message/rfc822\r\nContent-Disposition: attachment; ${label(f.name)}\r\n\r\n${new TextDecoder().decode(f.data)}`
    : `Content-Type: ${f.type}\r\nContent-Transfer-Encoding: base64\r\n${f.cid ? `Content-ID: <${f.cid.replace(/[<>\r\n]/g, '')}>\r\n` : ''}Content-Disposition: ${how}; ${label(f.name)}\r\n\r\n${lines(b64(f.data))}\r\n`);
  const files = mail.files ?? [], here = files.filter(used), rest = files.filter((f) => !used(f));
  if (here.length) body = group('related', [body, ...here.map((f) => attach(f, 'inline'))]);
  if (rest.length) body = group('mixed', [body, ...rest.map((f) => attach(f, 'attachment'))]);
  let head = '';
  const old = (mail.headers || '').replace(/\r\n?/g, '\n').split(/\n(?![ \t])/).filter((h) => /^[\w-]+:/.test(h) && !/^(mime-version|content-[\w-]+|x-unsent):/i.test(h));
  if (old.length > 2 && old.some((h) => /^from:/i.test(h))) head = `${old.join('\r\n').replace(/\r?\n/g, '\r\n')}\r\n`;
  else {
    const row = (n, v) => { if (v) head += `${n}: ${v}\r\n`; };
    row('From', mail.from && (mail.from.name || mail.from.email) ? who(mail.from) : '');
    for (const [n, l] of [['To', mail.to], ['Cc', mail.cc], ['Bcc', mail.bcc]]) row(n, (l ?? []).map(who).join(',\r\n '));
    row('Subject', word(mail.subject));
    if (mail.date) row('Date', stamp(mail.date));
    for (const [n, x] of [['Message-ID', mail.id], ['In-Reply-To', mail.replyTo], ['References', mail.references]]) row(n, String(x || '').replace(/[\r\n]+/g, ' '));
  }
  return `${options.draft ? 'X-Unsent: 1\r\n' : ''}${head}MIME-Version: 1.0\r\n${body}`;
}

return { unpackRtf, readRtf, readWinmail, readMsg, toEml };
});
