/**
 * LTBR – rehearsal reminders (Google Apps Script, runs in the band manager's Google account)
 *
 * What it does
 *  - Performers subscribe from the site (name + email) and confirm by email (so nobody can sign up someone else).
 *  - Every hour: reads rehearsals.json / unavailable.json / the song list from the site and keeps a calendar
 *    "LTBR – חזרות" in sync: each subscriber gets their own invite for every upcoming rehearsal they play in
 *    (and are not marked unavailable for). Changed rehearsals update the invite, removed ones cancel it.
 *  - Every day at 18:00: emails a reminder for tomorrow's rehearsals.
 *  - Subscriber emails live only in a Google Sheet in this account ("LTBR – מנויים לתזכורות"), never in the public repo.
 *
 * Setup (once): see reminders/README.md
 */

const SITE = 'https://mozess87.github.io/LTBR/';   // the public site (where rehearsals.json lives)
const CAL_NAME = 'LTBR – חזרות';
const TZ = 'Asia/Jerusalem';
const HOURS = 2;                                     // rehearsal length in the calendar
const REMIND_HOUR = 18;                              // daily reminder email for tomorrow, local time
const P = PropertiesService.getScriptProperties();

/* ---------- run this once by hand from the editor ---------- */
function setup() {
  secret_(); sheet_(); calId_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sync').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('remind').timeBased().everyDays(1).atHour(REMIND_HOUR).inTimezone(TZ).create();
  sync();
  Logger.log('OK. Sheet: ' + SpreadsheetApp.openById(P.getProperty('SHEET')).getUrl());
}

/* ---------- web endpoints ---------- */
function doPost(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.a !== 'sub') return json_({ ok: false, msg: 'פעולה לא מוכרת' });
    const email = String(p.email || '').trim().toLowerCase(), name = String(p.name || '').trim();
    if (!/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(email) || email.length > 120) return json_({ ok: false, msg: 'כתובת המייל לא תקינה' });
    if (!people_(load_().songs).includes(name)) return json_({ ok: false, msg: 'בחר/י שם מהרשימה' });
    const c = CacheService.getScriptCache();
    if (c.get('m:' + email)) return json_({ ok: true, msg: 'כבר שלחנו מייל אישור – בדקו את תיבת הדואר (וגם בספאם)' });
    const n = +(c.get('count') || 0); if (n >= 30) return json_({ ok: false, msg: 'יותר מדי הרשמות כרגע – נסו שוב בעוד שעה' });
    c.put('count', String(n + 1), 3600);

    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    let already = false;
    try {
      const sh = sheet_(), s = subs_().find(x => x.email === email);
      if (s && s.status === 'confirmed') { sh.getRange(s.row, 2).setValue(name); already = true; }
      else if (s) sh.getRange(s.row, 2, 1, 3).setValues([[name, 'pending', new Date()]]);
      else sh.appendRow([email, name, 'pending', new Date(), '']);
    } finally { lock.releaseLock(); }
    if (already) { sync(); return json_({ ok: true, msg: 'כבר רשום/ה ✓ עדכנו את השם – הזימונים יתעדכנו' }); }

    c.put('m:' + email, '1', 600);
    const link = url_({ a: 'confirm', e: email, s: sig_('confirm', email) });
    MailApp.sendEmail({
      to: email, name: 'LTBR – נשף רוק', subject: 'אישור הרשמה לתזכורות חזרות 🎸',
      htmlBody: box_(`<p>היי ${esc_(name)},</p><p>מישהו (כנראה את/ה 🙂) ביקש לקבל תזכורות לחזרות של נשף הרוק לכתובת הזו.</p>
        <p><a href="${link}" style="${btnCss_()}">אישור הרשמה</a></p>
        <p style="color:#888">אחרי האישור: זימון ליומן לכל חזרה שבה את/ה נדרש/ת, ומייל תזכורת יום לפני.<br>לא ביקשת? פשוט להתעלם מהמייל.</p>`)
    });
    return json_({ ok: true, msg: 'שלחנו מייל אישור ל-' + email + ' – צריך ללחוץ על הקישור שבו (אם לא הגיע, לבדוק בספאם)' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, msg: 'משהו השתבש – נסו שוב מאוחר יותר' });
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {}, email = String(p.e || '').toLowerCase();
  if ((p.a === 'confirm' || p.a === 'unsub') && email && p.s === sig_(p.a, email)) {
    const s = subs_().find(x => x.email === email);
    if (!s) return page_('לא מצאנו את ההרשמה. אפשר להירשם שוב מהאתר.');
    if (p.a === 'confirm') {
      sheet_().getRange(s.row, 3, 1, 3).setValues([['confirmed', s.created || new Date(), new Date()]]);
      try { sync(); } catch (err) { console.error(err); }
      return page_(`נרשמת ✓<br><br>${esc_(s.name)}, הזימונים לחזרות שלך יגיעו ליומן בדקות הקרובות,<br>ויום לפני כל חזרה יגיע מייל תזכורת.`);
    }
    sheet_().getRange(s.row, 3).setValue('off');
    try { sync(); } catch (err) { console.error(err); }
    return page_('הוסרת מהתזכורות. הזימונים העתידיים בוטלו.<br>תמיד אפשר להירשם שוב מהאתר.');
  }
  return page_('קישור לא תקין.');
}

/* ---------- calendar sync (hourly trigger) ---------- */
function sync() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return;
  try {
    const d = load_(), cal = calId_(), today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    const subs = subs_().filter(s => s.status === 'confirmed');
    const want = {};                                           // key "rehearsalId|email" -> event resource
    d.rh.filter(r => r.date >= today).forEach(r => {
      const need = needed_(r, d.songs);
      subs.filter(s => need.includes(s.name) && !away_(d.un, s.name, r.date))
        .forEach(s => want[r.id + '|' + s.email] = { date: r.date, ev: event_(r, s, d.songs) });
    });
    const have = {};
    Object.entries(P.getProperties()).forEach(([k, v]) => { if (k.startsWith('ev:')) have[k.slice(3)] = JSON.parse(v); });

    // add / update
    Object.entries(want).forEach(([k, w]) => {
      const h = hash_(JSON.stringify(w.ev)), old = have[k];
      if (old && old.h === h) return;
      let id = null;
      if (old) { try { id = Calendar.Events.update(w.ev, cal, old.id, { sendUpdates: 'all' }).id; } catch (err) { id = null; } }
      if (!id) id = Calendar.Events.insert(w.ev, cal, { sendUpdates: 'all' }).id;
      P.setProperty('ev:' + k, JSON.stringify({ id, h, date: w.date }));
    });
    // cancel what's no longer wanted (rehearsal removed / moved songs / unavailable / unsubscribed); just forget past ones
    Object.entries(have).forEach(([k, o]) => {
      if (want[k]) return;
      if (o.date >= today) { try { Calendar.Events.remove(cal, o.id, { sendUpdates: 'all' }); } catch (err) { } }
      P.deleteProperty('ev:' + k);
    });
  } finally { lock.releaseLock(); }
}

function event_(r, s, songs) {
  const [y, m, dd] = r.date.split('-').map(Number), [hh, mi] = (r.time || '20:00').split(':').map(Number);
  const iso = dt => dt.toISOString().slice(0, 19);             // naive local time, paired with timeZone below
  const st = new Date(Date.UTC(y, m - 1, dd, hh, mi)), en = new Date(st.getTime() + HOURS * 3600e3);
  const songList = r.songs && r.songs.length ? r.songs.map(n => songT_(songs, n)).join(', ') : 'כל הסט';
  return {
    summary: '🎸 חזרה – נשף רוק',
    location: r.place || '',
    description: `שירים: ${songList}${r.note ? '\nהערות: ' + r.note : ''}\n\n${SITE}#p=${encodeURIComponent(s.name)}`,
    start: { dateTime: iso(st), timeZone: TZ }, end: { dateTime: iso(en), timeZone: TZ },
    attendees: [{ email: s.email, displayName: s.name }],
    guestsCanSeeOtherGuests: false, guestsCanInviteOthers: false,
    reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: 1440 }, { method: 'popup', minutes: 120 }] }
  };
}

/* ---------- day-before email (daily trigger) ---------- */
function remind() {
  const d = load_(), t = new Date(Date.now() + 864e5), tom = Utilities.formatDate(t, TZ, 'yyyy-MM-dd');
  const rs = d.rh.filter(r => r.date === tom).sort((a, b) => (a.time || '').localeCompare(b.time || ''));
  if (!rs.length) return;
  subs_().filter(s => s.status === 'confirmed').forEach(s => {
    const mine = rs.filter(r => needed_(r, d.songs).includes(s.name) && !away_(d.un, s.name, r.date));
    if (!mine.length) return;
    const body = mine.map(r => `<p>🕗 <b>מחר ב-${esc_(r.time)}</b>${r.place ? '<br>📍 ' + esc_(r.place) : ''}<br>🎵 ${esc_(r.songs && r.songs.length ? r.songs.map(n => songT_(d.songs, n)).join(', ') : 'כל הסט')}${r.note ? '<br>📝 ' + esc_(r.note) : ''}</p>`).join('');
    try {
      MailApp.sendEmail({
        to: s.email, name: 'LTBR – נשף רוק', subject: `🎸 תזכורת: חזרה מחר ב-${mine[0].time}`,
        htmlBody: box_(`<p>היי ${esc_(s.name)},</p>${body}<p><a href="${SITE}#p=${encodeURIComponent(s.name)}" style="${btnCss_()}">לסט ליסט שלי</a></p>
          <p style="color:#888;font-size:12px"><a href="${url_({ a: 'unsub', e: s.email, s: sig_('unsub', s.email) })}" style="color:#888">הסרה מהתזכורות</a></p>`)
      });
    } catch (err) { console.error(err); }
  });
}

/* ---------- data from the site ---------- */
function load_() {
  const get = f => UrlFetchApp.fetch(SITE + f + (f.includes('?') ? '&' : '?') + 't=' + Date.now(), { muteHttpExceptions: true });
  const js = f => { const r = get(f); try { return r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : []; } catch (e) { return []; } };
  const m = get('index.html').getContentText().match(/const SONGS=(\[.*?\]);\s*\n/);
  if (!m) throw new Error('song list not found on the site');
  const R = js('rehearsals.json'), U = js('unavailable.json');
  const rh = (Array.isArray(R) ? R : [])
    .filter(r => r && /^\d{4}-\d{2}-\d{2}$/.test(r.date || ''))
    .map((r, i) => ({ id: String(r.id || 'r' + i + '_' + r.date), date: r.date, time: r.time || '', place: r.place || '', note: r.note || '', songs: (r.songs || []).map(Number) }));
  const un = (Array.isArray(U) ? U : []).filter(u => u && u.name && u.from).map(u => ({ name: u.name, from: u.from, to: u.to || u.from }));
  return { rh, un, songs: JSON.parse(m[1]) };
}
const needed_ = (r, songs) => { const sg = r.songs && r.songs.length ? songs.filter(s => r.songs.includes(s.n)) : songs; return [...new Set(sg.flatMap(s => s.r.flatMap(x => x[1])))]; };
const people_ = songs => [...new Set(songs.flatMap(s => s.r.flatMap(x => x[1])))];
const away_ = (un, n, d) => un.some(u => u.name === n && u.from <= d && d <= u.to);
const songT_ = (songs, n) => (songs.find(s => s.n == n) || { t: 'שיר ' + n }).t;

/* ---------- storage ---------- */
function sheet_() {
  let id = P.getProperty('SHEET');
  if (!id) {
    const ss = SpreadsheetApp.create('LTBR – מנויים לתזכורות');
    ss.getSheets()[0].appendRow(['email', 'name', 'status', 'created', 'confirmed']);
    id = ss.getId(); P.setProperty('SHEET', id);
  }
  return SpreadsheetApp.openById(id).getSheets()[0];
}
function subs_() {
  const v = sheet_().getDataRange().getValues();
  return v.slice(1).map((r, i) => ({ row: i + 2, email: String(r[0]).trim().toLowerCase(), name: String(r[1]).trim(), status: String(r[2]).trim(), created: r[3] })).filter(s => s.email);
}
function calId_() {
  let id = P.getProperty('CAL');
  if (!id || !CalendarApp.getCalendarById(id)) { id = CalendarApp.createCalendar(CAL_NAME, { timeZone: TZ }).getId(); P.setProperty('CAL', id); }
  return id;
}
function secret_() { let s = P.getProperty('SECRET'); if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('SECRET', s); } return s; }

/* ---------- helpers ---------- */
const sig_ = (kind, email) => Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(kind + ':' + email, secret_())).slice(0, 24);
const hash_ = s => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_1, s));
const url_ = q => ScriptApp.getService().getUrl() + '?' + Object.entries(q).map(([k, v]) => k + '=' + encodeURIComponent(v)).join('&');
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const esc_ = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const btnCss_ = () => 'display:inline-block;background:#c8323a;color:#fff;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:600';
const box_ = h => `<div dir="rtl" style="font-family:Arial,sans-serif;font-size:15px;line-height:1.6;max-width:520px">${h}</div>`;
const page_ = h => HtmlService.createHtmlOutput(`<meta name="viewport" content="width=device-width,initial-scale=1">
  <div dir="rtl" style="font-family:Arial,sans-serif;font-size:18px;line-height:1.6;text-align:center;padding:40px 16px">🎸<br>${h}<br><br><a href="${SITE}">חזרה לאתר</a></div>`).setTitle('LTBR – תזכורות');
