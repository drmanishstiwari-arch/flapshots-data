/**
 * FlapShots OncoTalks — community backend (Google Apps Script, runs in Dr Manish S. Tiwari's own Google account).
 *
 * Storage (all in his Google Drive):
 *   Folder "FlapShots OncoTalks"
 *     ├─ Sheet  "OncoTalks posts"   one row per post (text, poll, event, file details)
 *     ├─ Folder "events" / "onco" / "recon"   uploaded pictures and PDFs
 * The web app is deployed "Execute as: me, Who has access: Anyone".
 *
 * Endpoints
 *   GET  ?a=list&room=onco[&since=ms][&before=ms]   posts (newest 80, or changes since `since`)
 *   GET  ?a=meta                                     latest post time per room (for unread dots)
 *   POST {a:'post', ...}   new post (optional file as base64)
 *   POST {a:'del', id, uid, tok | admin}   delete (author or admin)
 *   POST {a:'vote', id, uid, opts:[i]}     vote in a poll
 *   POST {a:'summary', admin}              run today's summary now (admin)
 *
 * Time-driven jobs (installed by setup()):
 *   dailySummary  ~9 pm IST   posts "Today in Onco/Recon/Events" for each room that had posts today
 *   storageCheck  ~7 am IST   emails the owner when OncoTalks files pass STORAGE_ALERT_MB or Drive is 80% full
 *   cleanupOld    ~3 am IST   deletes posts/files older than RETENTION_DAYS — OFF until that property is set (e.g. 45)
 *
 * Script properties (Project settings → Script properties):
 *   ADMIN_KEY          required — long random text; open https://flapshots.drmanishtiwari.com/?huddleadmin=<key> once on your phone
 *   OWNER_EMAIL        where alerts go (default: the account running the script)
 *   STORAGE_ALERT_MB   default 1024
 *   RETENTION_DAYS     empty = keep everything; 45 = keep 45 days (events are kept until their end date)
 *   GEMINI_API_KEY     optional — free key from aistudio.google.com; gives a written AI summary instead of the built-in digest
 *   GEMINI_MODEL       optional, default gemini-2.5-flash
 *   ONESIGNAL_API_KEY  needed for message alerts — OneSignal > Settings > Keys & IDs > App API key (same key as the GitHub secret)
 *
 * Message alerts (like WhatsApp): every new post sends a push to all FlapShots subscribers except the sender
 * and readers who turned "Message alerts" off in OncoTalks (app tags v = visitor id, talks = on/off).
 * Each room's alert replaces the previous one in the tray; within 45 s of an alert, further posts in that room
 * are counted and folded into the next alert ("+3 more") so a busy discussion doesn't buzz phones nonstop.
 */

const ROOMS = ['events', 'onco', 'recon'];
const ROOM_NAME = { events: 'Events', onco: 'Onco', recon: 'Recon' };
const COLS = ['id', 'room', 'ts', 'upd', 'uid', 'tok', 'name', 'role', 'where', 'email', 'text', 'kind',
  'file', 'replyTo', 'poll', 'votes', 'event', 'card', 'deleted'];
const C = {}; COLS.forEach((c, i) => C[c] = i);
const MAX_TEXT = 4000, MAX_FILE = 10 * 1024 * 1024, PAGE = 80;
const IMG_TYPES = ['image/jpeg', 'image/png', 'image/webp', 'image/gif'];
const DOC_TYPES = ['application/pdf'];
const P = () => PropertiesService.getScriptProperties();

/* ---------- setup: run once from the editor ---------- */
function setup() {
  const root = rootFolder_();
  sheet_();
  ROOMS.forEach(r => subFolder_(root, r));
  if (!P().getProperty('ADMIN_KEY')) P().setProperty('ADMIN_KEY', Utilities.getUuid().replace(/-/g, ''));
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailySummary').timeBased().atHour(21).nearMinute(0).everyDays(1).inTimezone('Asia/Kolkata').create();
  ScriptApp.newTrigger('storageCheck').timeBased().atHour(7).everyDays(1).inTimezone('Asia/Kolkata').create();
  ScriptApp.newTrigger('cleanupOld').timeBased().atHour(3).everyDays(1).inTimezone('Asia/Kolkata').create();
  seedEvents();
  Logger.log('OncoTalks ready. Folder: ' + root.getUrl());
  Logger.log('Admin link: https://flapshots.drmanishtiwari.com/?huddleadmin=' + P().getProperty('ADMIN_KEY'));
}

function rootFolder_() {
  const id = P().getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('FlapShots OncoTalks');
  P().setProperty('ROOT_ID', f.getId());
  return f;
}
function subFolder_(root, name) {
  const key = 'DIR_' + name, id = P().getProperty(key);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const it = root.getFoldersByName(name), f = it.hasNext() ? it.next() : root.createFolder(name);
  P().setProperty(key, f.getId());
  return f;
}
function sheet_() {
  const id = P().getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id).getSheets()[0]; } catch (e) {} }
  const ss = SpreadsheetApp.create('OncoTalks posts');
  DriveApp.getFileById(ss.getId()).moveTo(rootFolder_());
  const sh = ss.getSheets()[0];
  sh.setName('posts'); sh.appendRow(COLS); sh.setFrozenRows(1);
  P().setProperty('SHEET_ID', ss.getId());
  return sh;
}

/* ---------- HTTP ---------- */
function doGet(e) {
  const q = e.parameter || {};
  try {
    if (q.a === 'meta') return json_(meta_());
    if (q.a === 'list') return json_(list_(q.room, +q.since || 0, +q.before || 0));
    return json_({ ok: true, name: 'FlapShots OncoTalks' });
  } catch (err) { return json_({ error: String(err.message || err) }); }
}
function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ error: 'Bad request' }); }
  try {
    if (b.a === 'post') return json_(post_(b));
    if (b.a === 'del') return json_(del_(b));
    if (b.a === 'vote') return json_(vote_(b));
    if (b.a === 'summary') { if (!isAdmin_(b.admin)) throw new Error('Not allowed'); dailySummary(true); return json_({ ok: true }); }
    if (b.a === 'whoami') return json_({ admin: isAdmin_(b.admin) });
    return json_({ error: 'Unknown action' });
  } catch (err) { return json_({ error: String(err.message || err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function isAdmin_(k) { const a = P().getProperty('ADMIN_KEY'); return !!(k && a && k === a); }
function hash_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s))).slice(0, 32); }
function clean_(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, n); }
function parse_(s) { try { return s ? JSON.parse(s) : null; } catch (e) { return null; } }

/* ---------- read ---------- */
function rows_() {
  const sh = sheet_(), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, COLS.length).getValues();
}
function pub_(r) {
  const deleted = r[C.deleted] === 1 || r[C.deleted] === true || r[C.deleted] === '1';
  const o = { id: r[C.id], room: r[C.room], ts: +r[C.ts], upd: +r[C.upd], uid: r[C.uid], name: r[C.name], role: r[C.role], where: r[C.where], kind: r[C.kind] };
  if (deleted) { o.deleted = 1; return o; }
  o.text = r[C.text]; o.email = r[C.email] || '';
  ['file', 'poll', 'event', 'card'].forEach(k => { const v = parse_(r[C[k]]); if (v) o[k] = v; });
  if (r[C.replyTo]) o.replyTo = r[C.replyTo];
  if (o.poll) { const v = parse_(r[C.votes]) || {}; o.poll.counts = o.poll.opts.map((_, i) => Object.values(v).filter(a => a.indexOf(i) > -1).length); o.poll.voters = v; }
  return o;
}
function list_(room, since, before) {
  if (ROOMS.indexOf(room) < 0) throw new Error('Unknown room');
  const cache = CacheService.getScriptCache(), key = 'L_' + room + '_' + (cache.get('V_' + room) || '0') + '_' + since + '_' + before;
  const hit = cache.get(key); if (hit) return JSON.parse(hit);
  const now = Date.now();
  let rs = rows_().filter(r => r[C.room] === room);
  if (since) rs = rs.filter(r => +r[C.upd] > since);
  else {
    if (before) rs = rs.filter(r => +r[C.ts] < before);
    rs.sort((a, b) => +a[C.ts] - +b[C.ts]);
    rs = rs.slice(-PAGE);
  }
  const out = { posts: rs.map(pub_), now: now, more: !since && rs.length === PAGE };
  try { cache.put(key, JSON.stringify(out), since ? 4 : 8); } catch (e) {}
  return out;
}
function meta_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('META'); if (hit) return JSON.parse(hit);
  const m = {}; ROOMS.forEach(r => m[r] = 0);
  rows_().forEach(r => { if (r[C.deleted] != 1 && +r[C.ts] > (m[r[C.room]] || 0)) m[r[C.room]] = +r[C.ts]; });
  const out = { latest: m, now: Date.now() };
  cache.put('META', JSON.stringify(out), 20);
  return out;
}
function bust_(room) { const c = CacheService.getScriptCache(); c.remove('META'); if (room) c.put('V_' + room, String(Date.now()), 21600); }

/* ---------- write ---------- */
function post_(b) {
  const room = b.room;
  if (ROOMS.indexOf(room) < 0) throw new Error('Unknown room');
  const uid = clean_(b.uid, 40), tok = clean_(b.tok, 80), name = clean_(b.name, 80);
  if (!uid || !tok || !name) throw new Error('Please create your FlapShots profile first');
  const admin = isAdmin_(b.admin);
  const rate = CacheService.getScriptCache(), rk = 'R_' + uid, used = +(rate.get(rk) || 0);
  if (used >= 30 && !admin) throw new Error('Too many posts in a short time. Please try again in a while.');
  const text = clean_(b.text, MAX_TEXT);
  let poll = null, event = null, file = null, card = null;
  if (b.poll && b.poll.q) {
    const opts = (b.poll.opts || []).map(o => clean_(o, 100)).filter(Boolean).slice(0, 8);
    if (opts.length < 2) throw new Error('A poll needs at least two options');
    poll = { q: clean_(b.poll.q, 200), opts: opts, multi: !!b.poll.multi };
  }
  if (b.event && b.event.title) {
    const ev = b.event, link = clean_(ev.link, 500);
    event = { title: clean_(ev.title, 140), start: clean_(ev.start, 10), end: clean_(ev.end, 10), city: clean_(ev.city, 80), venue: clean_(ev.venue, 140), org: clean_(ev.org, 140), link: /^https?:\/\//.test(link) ? link : '', cover: clean_(ev.cover, 20) };
  }
  if (b.card && b.card.id) card = { id: clean_(b.card.id, 80), head: clean_(b.card.head, 200), cat: clean_(b.card.cat, 60) };
  if (b.file && b.file.b64) file = saveFile_(room, b.file);
  if (!text && !poll && !event && !file && !card) throw new Error('Nothing to post');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const ts = Date.now(), id = 'p' + ts.toString(36) + Math.random().toString(36).slice(2, 6);
    const kind = event ? 'event' : poll ? 'poll' : file ? (file.img ? 'image' : 'doc') : 'text';
    const email = b.shareEmail ? clean_(b.email, 120) : '';
    const row = [id, room, ts, ts, uid, hash_(tok), name, clean_(b.role, 60), clean_(b.where, 120), /@/.test(email) ? email : '', text, kind,
      file ? JSON.stringify(file) : '', clean_(b.replyTo, 40), poll ? JSON.stringify(poll) : '', poll ? '{}' : '', event ? JSON.stringify(event) : '', card ? JSON.stringify(card) : '', 0];
    sheet_().appendRow(row);
    rate.put(rk, String(used + 1), 3600); bust_(room);
    const out = pub_(row);
    try { notify_(out); } catch (e) { Logger.log('notify failed: ' + e); }
    return { post: out };
  } finally { lock.releaseLock(); }
}

/* ---------- message alerts (OneSignal web push) ---------- */
function notify_(p) {
  const key = P().getProperty('ONESIGNAL_API_KEY'); if (!key || P().getProperty('MUTE')) return;
  const c = CacheService.getScriptCache(), last = +(c.get('NT_' + p.room) || 0), held = +(c.get('NH_' + p.room) || 0);
  if (Date.now() - last < 45000) { c.put('NH_' + p.room, String(held + 1), 3600); return; }
  c.put('NT_' + p.room, String(Date.now()), 3600); c.put('NH_' + p.room, '0', 3600);
  const first = String(p.name || 'A colleague');
  let body = p.text || (p.event ? '📅 ' + p.event.title + (p.event.start ? ' · ' + p.event.start : '') : '') ||
    (p.poll ? '📊 Poll: ' + p.poll.q : '') || (p.card ? '🃏 ' + p.card.head : '') || (p.file ? (p.file.img ? '📷 Photo' : '📄 ' + p.file.name) : '');
  if (p.card && p.text) body = p.text + ' · 🃏 ' + p.card.head;
  body = short_(body).slice(0, 140);
  if (held) body += ' (+' + held + ' more)';
  const head = p.kind === 'event' ? 'New event in OncoTalks' : first + ' · OncoTalks ' + ROOM_NAME[p.room];
  const filters = [{ field: 'tag', key: 'talks', relation: '!=', value: 'off' }];
  if (p.uid) filters.push({ field: 'tag', key: 'v', relation: '!=', value: String(p.uid) });
  const res = UrlFetchApp.fetch('https://api.onesignal.com/notifications?c=push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: 'Key ' + key },
    payload: JSON.stringify({ app_id: '4eea1fc3-55da-475f-a85a-13d71f85a8ef', filters: filters,
      headings: { en: head }, contents: { en: body || 'New message' },
      url: 'https://flapshots.drmanishtiwari.com/?huddle=' + p.room + '&src=talks',
      web_push_topic: 'talks-' + p.room, chrome_web_icon: 'https://flapshots.drmanishtiwari.com/icon-192.png', ttl: 86400 })
  });
  if (res.getResponseCode() >= 300) Logger.log('OneSignal: ' + res.getContentText().slice(0, 300));
}
/* checks the OneSignal key without sending anything: lists the last notification */
function checkOneSignal() {
  const key = P().getProperty('ONESIGNAL_API_KEY'); if (!key) { Logger.log('ONESIGNAL_API_KEY is not set'); return; }
  const r = UrlFetchApp.fetch('https://api.onesignal.com/notifications?app_id=4eea1fc3-55da-475f-a85a-13d71f85a8ef&limit=1', { headers: { Authorization: 'Key ' + key }, muteHttpExceptions: true });
  Logger.log(r.getResponseCode() === 200 ? 'OneSignal key OK — message alerts are on' : 'OneSignal key problem: ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
}
function saveFile_(room, f) {
  const mime = String(f.mime || '').toLowerCase();
  const isImg = IMG_TYPES.indexOf(mime) > -1, isDoc = DOC_TYPES.indexOf(mime) > -1;
  if (!isImg && !isDoc) throw new Error('Only pictures and PDF files can be posted');
  const bytes = Utilities.base64Decode(f.b64);
  if (bytes.length > MAX_FILE) throw new Error('File is larger than 10 MB');
  const name = clean_(f.name, 120) || (isImg ? 'picture.jpg' : 'document.pdf');
  const file = subFolder_(rootFolder_(), room).createFile(Utilities.newBlob(bytes, mime, name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const out = { id: file.getId(), name: name, mime: mime, size: bytes.length, img: isImg ? 1 : 0 };
  if (isImg && f.w && f.h) { out.w = +f.w; out.h = +f.h; }
  return out;
}
function findRow_(id) {
  const sh = sheet_(), n = sh.getLastRow(); if (n < 2) return null;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) return { sh: sh, n: i + 2, r: sh.getRange(i + 2, 1, 1, COLS.length).getValues()[0] };
  return null;
}
function del_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const f = findRow_(clean_(b.id, 40)); if (!f) throw new Error('Post not found');
    const own = f.r[C.uid] === b.uid && f.r[C.tok] === hash_(b.tok);
    if (!own && !isAdmin_(b.admin)) throw new Error('Only the person who posted, or the admin, can delete this');
    const file = parse_(f.r[C.file]); if (file && file.id) { try { DriveApp.getFileById(file.id).setTrashed(true); } catch (e) {} }
    const r = f.r.slice(); r[C.text] = ''; r[C.file] = ''; r[C.poll] = ''; r[C.votes] = ''; r[C.event] = ''; r[C.email] = ''; r[C.card] = ''; r[C.deleted] = 1; r[C.upd] = Date.now();
    f.sh.getRange(f.n, 1, 1, COLS.length).setValues([r]); bust_(r[C.room]);
    return { post: pub_(r) };
  } finally { lock.releaseLock(); }
}
function vote_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const f = findRow_(clean_(b.id, 40)); if (!f) throw new Error('Poll not found');
    const poll = parse_(f.r[C.poll]); if (!poll) throw new Error('Not a poll');
    const uid = clean_(b.uid, 40); if (!uid) throw new Error('Please create your FlapShots profile first');
    let opts = (b.opts || []).map(Number).filter(i => i >= 0 && i < poll.opts.length);
    if (!poll.multi) opts = opts.slice(0, 1);
    const v = parse_(f.r[C.votes]) || {};
    if (opts.length) v[uid] = opts; else delete v[uid];
    f.r[C.votes] = JSON.stringify(v); f.r[C.upd] = Date.now();
    f.sh.getRange(f.n, 1, 1, COLS.length).setValues([f.r]); bust_(f.r[C.room]);
    return { post: pub_(f.r) };
  } finally { lock.releaseLock(); }
}

/* ---------- 9 pm summary ---------- */
function dailySummary(force) {
  const tz = 'Asia/Kolkata', today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const all = rows_();
  ['onco', 'recon', 'events'].forEach(room => {
    const day = all.filter(r => r[C.room] === room && r[C.kind] !== 'summary' && r[C.deleted] != 1 &&
      Utilities.formatDate(new Date(+r[C.ts]), tz, 'yyyy-MM-dd') === today);
    if (!day.length) return;
    const done = all.some(r => r[C.room] === room && r[C.kind] === 'summary' && Utilities.formatDate(new Date(+r[C.ts]), tz, 'yyyy-MM-dd') === today);
    if (done && force !== true) return;
    const posts = day.map(pub_);
    let text = '';
    if (P().getProperty('GEMINI_API_KEY')) { try { text = aiSummary_(room, posts); } catch (e) { Logger.log('AI summary failed: ' + e); } }
    if (!text) text = digest_(room, posts, all);
    const ts = Date.now(), id = 's' + ts.toString(36) + room;
    sheet_().appendRow([id, room, ts, ts, 'flapshots', '', 'FlapShots daily summary', '', '', '', text, 'summary', '', '', '', '', '', '', 0]);
    bust_(room);
  });
}
function digest_(room, posts, all) {
  const people = {}; posts.forEach(p => people[p.name] = (people[p.name] || 0) + 1);
  const names = Object.keys(people);
  const replies = {}; posts.forEach(p => { if (p.replyTo) replies[p.replyTo] = (replies[p.replyTo] || 0) + 1; });
  const byId = {}; all.forEach(r => byId[r[C.id]] = r);
  const lines = [];
  lines.push(`Today in ${ROOM_NAME[room]}: ${posts.length} post${posts.length > 1 ? 's' : ''} from ${names.length} colleague${names.length > 1 ? 's' : ''} (${names.slice(0, 6).join(', ')}${names.length > 6 ? ' and others' : ''}).`);
  const hot = Object.keys(replies).sort((a, b) => replies[b] - replies[a]).slice(0, 3);
  hot.forEach(id => { const r = byId[id]; if (r && r[C.deleted] != 1) lines.push(`• Most discussed: "${short_(r[C.text] || (parse_(r[C.poll]) || {}).q || (parse_(r[C.card]) || {}).head || 'a shared file')}" (${r[C.name]}), ${replies[id]} repl${replies[id] > 1 ? 'ies' : 'y'}.`); });
  posts.filter(p => p.card).slice(0, 3).forEach(p => lines.push(`• Card discussed: "${short_(p.card.head)}".`));
  posts.filter(p => p.poll).forEach(p => {
    const tot = p.poll.counts.reduce((a, b) => a + b, 0);
    const top = p.poll.counts.indexOf(Math.max.apply(null, p.poll.counts));
    lines.push(`• Poll "${short_(p.poll.q)}": ${tot} vote${tot === 1 ? '' : 's'}${tot ? `, leading: ${p.poll.opts[top]}` : ''}.`);
  });
  posts.filter(p => p.event).forEach(p => lines.push(`• Event shared: ${p.event.title}${p.event.start ? ' (' + p.event.start + ')' : ''}.`));
  const files = posts.filter(p => p.file);
  if (files.length) lines.push(`• ${files.length} picture${files.length > 1 ? 's/files' : '/file'} shared.`);
  if (lines.length === 1) posts.filter(p => p.text && !p.replyTo).slice(0, 3).forEach(p => lines.push(`• ${p.name}: "${short_(p.text)}"`));
  return lines.join('\n');
}
function short_(s) { s = String(s || '').replace(/\s+/g, ' ').trim(); return s.length > 90 ? s.slice(0, 87) + '…' : s; }
function aiSummary_(room, posts) {
  const key = P().getProperty('GEMINI_API_KEY'), model = P().getProperty('GEMINI_MODEL') || 'gemini-2.5-flash';
  const log = posts.map(p => `[${p.id}] ${p.name}${p.role ? ' (' + p.role + ')' : ''}${p.replyTo ? ' replying to ' + p.replyTo : ''}: ` +
    [p.text, p.card ? 'Discussing card: ' + p.card.head : '', p.poll ? 'Poll: ' + p.poll.q + ' — ' + p.poll.opts.map((o, i) => o + ' ' + p.poll.counts[i]).join(', ') : '',
      p.event ? 'Event: ' + p.event.title + ' ' + p.event.start : '', p.file ? 'Shared file: ' + p.file.name : ''].filter(Boolean).join(' | ')).join('\n');
  const prompt = `You summarise one day of a professional discussion group of head and neck oncology and microvascular reconstruction surgeons ("${ROOM_NAME[room]}" room). ` +
    `Write 3 to 6 short bullet points in plain English: the questions raised, the main views and any agreement, practical take-aways, and open questions. ` +
    `Name contributors where useful. Do not add facts that are not in the messages, do not give new medical advice, and never include patient identifiers. Start with "Today in ${ROOM_NAME[room]}:".\n\nMessages:\n` + log.slice(0, 30000);
  const res = UrlFetchApp.fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(key)}`, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.3, maxOutputTokens: 600 } })
  });
  const j = JSON.parse(res.getContentText());
  const t = j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts.map(p => p.text).join('');
  if (!t) throw new Error(res.getContentText().slice(0, 300));
  return t.trim().slice(0, MAX_TEXT);
}

/* ---------- storage watch and 45-day rule ---------- */
function huddleBytes_() {
  let total = 0;
  ROOMS.forEach(r => { const it = subFolder_(rootFolder_(), r).getFiles(); while (it.hasNext()) total += it.next().getSize(); });
  return total;
}
function storageCheck() {
  const mb = huddleBytes_() / 1048576, limit = +(P().getProperty('STORAGE_ALERT_MB') || 1024);
  const used = DriveApp.getStorageUsed(), cap = DriveApp.getStorageLimit(), pct = cap ? used / cap * 100 : 0;
  P().setProperty('LAST_MB', mb.toFixed(1));
  const last = +(P().getProperty('ALERTED_AT') || 0);
  if ((mb < limit && pct < 80) || Date.now() - last < 7 * 864e5) return;
  const to = P().getProperty('OWNER_EMAIL') || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, 'FlapShots OncoTalks is using a lot of Drive space',
    `OncoTalks pictures and files now take ${mb.toFixed(0)} MB (alert level ${limit} MB).\n` +
    `Your Google Drive is ${pct.toFixed(0)}% full (${(used / 1073741824).toFixed(1)} of ${(cap / 1073741824).toFixed(0)} GB).\n\n` +
    `To keep only the last 45 days: Apps Script project "FlapShots OncoTalks" → Project settings → Script properties → add RETENTION_DAYS = 45.\n` +
    `Or tell Claude in your FlapShots project and it will switch it on.`);
  P().setProperty('ALERTED_AT', String(Date.now()));
}
function cleanupOld() {
  const days = +(P().getProperty('RETENTION_DAYS') || 0); if (!days) return;
  const cut = Date.now() - days * 864e5, todayIso = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_(), rs = rows_(), keep = [];
    rs.forEach(r => {
      const ev = parse_(r[C.event]);
      const old = +r[C.ts] < cut && !(ev && (ev.end || ev.start) >= todayIso);
      if (!old) { keep.push(r); return; }
      const f = parse_(r[C.file]); if (f && f.id) { try { DriveApp.getFileById(f.id).setTrashed(true); } catch (e) {} }
    });
    if (keep.length === rs.length) return;
    sh.getRange(2, 1, Math.max(rs.length, 1), COLS.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, COLS.length).setValues(keep);
    ROOMS.forEach(bust_);
  } finally { lock.releaseLock(); }
}

/* ---------- first events (researched 29 Nov 2026; dates from the organisers' sites) ---------- */
function seedEvents() {
  if (P().getProperty('SEEDED')) return;
  const base = { uid: 'flapshots', tok: Utilities.getUuid(), name: 'Dr Manish S. Tiwari', role: 'Admin', where: 'FlapShots', room: 'events', admin: P().getProperty('ADMIN_KEY') };
  const evs = [
    { text: 'Multidisciplinary symposium co-sponsored by ASTRO, ASCO and AHNS. Registration and housing are open.', event: { title: '2027 Multidisciplinary Head and Neck Cancers Symposium', start: '2027-02-25', end: '2027-02-27', city: 'Orlando, USA', venue: '', org: 'ASTRO · ASCO · AHNS', link: 'https://www.astro.org/meetings-and-education/micro-sites/2027/head-and-neck-symposium/attend/registration', cover: 'coral' } },
    { text: '12th European Congress on Head and Neck Oncology, under the European Head and Neck Society. Official mail comes only from @kukm.de addresses.', event: { title: 'ECHNO 2027', start: '2027-03-03', end: '2027-03-06', city: 'Berlin, Germany', venue: '', org: 'European Head and Neck Society', link: 'https://www.echno2027.com/registration/', cover: 'blue' } },
    { text: '4th Indian Cancer Congress (ICC 4.0), "Indian Oncology: Global Reach", jointly by ISMPO, ISO, AROI and IASO. Abstracts need registration first.', event: { title: 'Indian Cancer Congress 2027', start: '2027-09-30', end: '2027-10-03', city: 'Chennai', venue: 'Chennai Trade Centre', org: 'ISMPO · ISO · AROI · IASO', link: 'https://icc2027.in/registration.html', cover: 'sage' } },
    { text: '27th International Conference on Oral and Maxillofacial Surgery. Pre-conference 13 Oct; scientific programme 14–17 Oct.', event: { title: 'ICOMS 2027', start: '2027-10-14', end: '2027-10-17', city: 'Berlin, Germany', venue: 'JW Marriott Hotel Berlin', org: 'IAOMS', link: 'https://icoms.joynconference.com/conference/home', cover: 'lilac' } }
  ];
  P().setProperty('MUTE', '1');
  try { evs.forEach(e => post_(Object.assign({}, base, e))); } finally { P().deleteProperty('MUTE'); }
  P().setProperty('SEEDED', '1');
}
