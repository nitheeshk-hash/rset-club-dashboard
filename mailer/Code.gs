/**
 * RSET Club Mailer – private Google Apps Script web app.
 * - Coordinators (faculty + student, with emails) are kept in a private Google Sheet owned by the deploying account.
 * - Event data is read from the public dashboard's data.json.
 * - Emails are sent from the deploying account (MailApp).
 * Nothing here contains personal data; it lives only in the Sheet and script properties.
 */
const SITE = 'https://nitheeshk-hash.github.io/rset-club-dashboard/';
const DATA_URL = SITE + 'data.json';
const DEFAULT_ALLOWED = ['nitheeshk@rajagiritech.edu.in'];
const DEFAULT_SKIP = ['Media Club', 'RSET Choir', 'Arts Club'];
const TYPES = ['Clubs & Cells', 'Professional Bodies', 'Student Support Resources', 'Branch Associations'];
const RENAMED = { 'Film Club': 'Film Society' };  // old name -> current dashboard name
const rn_ = (c) => RENAMED[c] || c;
const SENDER_NAME = 'Dean Student Affairs';  // name shown as the sender in the inbox
const DEFAULT_SIGNOFF = 'Regards,\nDean – Student Affairs\nRajagiri School of Engineering & Technology (Autonomous), Kochi';
const LOGOS = {
  'Hack Club': ['hack-club'], 'Literary Forum': ['literary-forum'], 'Mathematics Club': ['mathematics-club'], 'NDLI Club': ['ndli-club'],
  'NSS': ['nss'], 'Nature Club': ['nature-club'], 'Dance Club': ['dance-club'], 'Speakers Forum': ['speakers-forum'],
  'ACM Student Chapter': ['acm'], 'BIS Students Chapter': ['bis'], 'Bureau of Indian Standards (BIS)': ['bis'], 'CSI': ['csi'],
  'IEEE IAS': ['ieee-ias'], 'IEEE SPS': ['ieee-sps'], 'IEEE RAS': ['ieee-ras'], 'IEEE WIE': ['ieee-wie'], 'IETE': ['iete'],
  'IIW': ['iiw'], 'IIW India Cochin Branch': ['iiw'], 'Apptronics': ['apptronics'], 'Articon': ['articon'], 'CyberBlitz': ['cyberblitz'],
  'Electronauts': ['electronauts'], 'Eluxtra': ['eluxtra'], 'i-Trax': ['i-trax'], 'IEDC & IIC': ['iic', 'iedc']
};

// ---------------- web app ----------------
function doGet() {
  const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!isAllowed_(me)) {
    return HtmlService.createHtmlOutput('<div style="font-family:Arial;padding:40px;max-width:520px">'
      + '<h2>Not authorised</h2><p>This page is only for the Office of Student Affairs. You are signed in as <b>'
      + escape_(me || 'unknown') + '</b>.</p><p>Ask the Dean – Student Affairs office to add your account.</p></div>').setTitle('RSET Club Mailer');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('RSET Club Mailer')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function props_() { return PropertiesService.getScriptProperties(); }
function owner_() { return (Session.getEffectiveUser().getEmail() || '').toLowerCase(); }
function allowed_() {
  const v = props_().getProperty('ALLOWED');
  const list = v ? JSON.parse(v) : DEFAULT_ALLOWED;
  return [...new Set(list.concat([owner_()]).map((s) => s.toLowerCase()).filter(Boolean))];
}
function isAllowed_(email) { return !!email && allowed_().indexOf(email.toLowerCase()) >= 0; }
function guard_() {
  const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!isAllowed_(me)) throw new Error('Not authorised');
  return me;
}

// ---------------- storage (private Google Sheet) ----------------
function sheet_() {
  let id = props_().getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('RSET Club Coordinators (Club Mailer)');
    props_().setProperty('SHEET_ID', ss.getId());
  }
  let c = ss.getSheetByName('Coordinators');
  if (!c) {
    c = ss.getSheets()[0]; c.setName('Coordinators');
    c.getRange(1, 1, 1, 5).setValues([['Club', 'Role', 'Name', 'Email', 'Updated']]).setFontWeight('bold');
    c.setFrozenRows(1);
  }
  if (!ss.getSheetByName('Clubs')) {
    const cl = ss.insertSheet('Clubs');
    cl.getRange(1, 1, 1, 6).setValues([['Name', 'Action', 'Type', 'Organiser names on Events @ RSET', 'By', 'Date']]).setFontWeight('bold');
    cl.setFrozenRows(1);
  }
  if (!ss.getSheetByName('Public names')) {
    const pn = ss.insertSheet('Public names');
    pn.getRange(1, 1, 1, 3).setValues([['Club', 'Role', 'Name']]).setFontWeight('bold');
    pn.setFrozenRows(1);
  }
  let l = ss.getSheetByName('Send log');
  if (!l) {
    l = ss.insertSheet('Send log');
    l.getRange(1, 1, 1, 8).setValues([['Time', 'Sent by', 'Club', 'Role', 'Name', 'Email', 'Subject', 'Status']]).setFontWeight('bold');
    l.setFrozenRows(1);
  }
  return ss;
}
function role_(v) { v = String(v || ''); return /club/i.test(v) ? 'Club' : /student/i.test(v) ? 'Student' : 'Faculty'; }
function readCoordinators_() {
  const sh = sheet_().getSheetByName('Coordinators');
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 4).getValues()
    .filter((r) => r[0] && r[3])
    .map((r) => ({ club: rn_(String(r[0]).trim()), role: role_(r[1]), name: String(r[2] || '').trim(), email: String(r[3]).trim().toLowerCase() }));
}

// ---------------- data ----------------
function data_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('data');
  if (hit) return JSON.parse(hit);
  const txt = UrlFetchApp.fetch(DATA_URL + '?v=' + Date.now(), { muteHttpExceptions: false }).getContentText();
  const d = JSON.parse(txt);
  const slim = { updated: d.updated, start: d.start, clubs: d.clubs, cats: d.categories || {}, events: d.events.map((e) => ({ d: e.date, t: e.title, c: e.clubs, y: e.type || '', l: e.level || '', v: e.venue || '', e: e.end || '' })) };
  try { cache.put('data', JSON.stringify(slim), 600); } catch (e) { /* too big for cache – fine */ }
  return slim;
}
let CATS_ = {};
function today_() { return Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd'); }
function fd_(s) { const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']; return s.slice(8, 10) + ' ' + m[+s.slice(5, 7) - 1] + ' ' + s.slice(0, 4); }
function ayOf_(s) { const y = +s.slice(0, 4); return s.slice(5) >= '07-01' ? y : y - 1; }

function stats_() {
  const D = data_(), T = today_(), AY = ayOf_(T); CATS_ = D.cats || {};
  const start = AY + '-07-01', oddEnd = AY + '-11-30', lyStart = (AY - 1) + '-07-01', lyCut = (+T.slice(0, 4) - 1) + T.slice(4);
  const per = {};
  D.clubs.forEach((c) => { per[c] = { n: 0, odd: 0, even: 0, ly: 0, held: [], up: [], years: {} }; });
  D.events.forEach((e) => e.c.forEach((c) => {
    const r = per[c]; if (!r) return;
    if (e.d >= start && e.d <= T) { r.n++; if (e.d <= oddEnd) r.odd++; else r.even++; r.held.push(e); }
    else if (e.d > T && ayOf_(e.d) === AY) r.up.push(e);
    if (e.d >= lyStart && e.d <= lyCut) r.ly++;
    const ay = ayOf_(e.d); r.years[ay] = (r.years[ay] || 0) + 1;
  }));
  const counts = D.clubs.map((c) => per[c].n).sort((a, b) => b - a);
  Object.keys(per).forEach((c) => {
    per[c].held.sort((a, b) => (a.d < b.d ? -1 : 1)); per[c].up.sort((a, b) => (a.d < b.d ? -1 : 1));
    per[c].top = per[c].n > 0 && per[c].n >= counts[Math.min(4, counts.length - 1)];
  });
  return { T, AY, ayLabel: AY + '-' + String(AY + 1).slice(2), start, lyCut, inEven: T > oddEnd, per, updated: D.updated, clubs: D.clubs };
}

// ---------------- email ----------------
function h_(s) { return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function escape_(s) { return h_(s); }

function build_(S, club, name, logoSrc, attach) {
  const r = S.per[club]; const n = r.n, p = r.ly, diff = n - p, AYL = S.ayLabel;
  let subject, hook, accent;
  if (n === 0) {
    subject = club + ': let’s put your first ' + AYL + ' event on the board';
    hook = 'We haven’t seen any ' + h_(club) + ' events on Events @ RSET yet this academic year. ' + (S.inEven ? 'There is still time this semester' : 'The even semester (December – June) is the perfect stage') + ' for your first one – we’d love to see ' + h_(club) + ' in action!';
    accent = '#dc2626';
  } else if (r.top) {
    subject = club + ': ' + n + ' events and counting – your ' + AYL + ' activity snapshot';
    hook = 'Congratulations! With <b>' + n + ' events</b> so far, ' + h_(club) + ' is one of the most active clubs and bodies at RSET this academic year.' + (diff > 0 ? ' That’s ' + diff + ' more than at this point last year – fantastic momentum!' : ' Keep the energy going!');
    accent = '#16a34a';
  } else if (n <= 2) {
    subject = club + ': your ' + AYL + ' snapshot – let’s make ' + (S.inEven ? 'this semester' : 'the even semester') + ' bigger';
    hook = h_(club) + ' has held <b>' + n + ' event' + (n !== 1 ? 's' : '') + '</b> so far this academic year. ' + (S.inEven ? 'This semester' : 'The even semester') + ' is a great opportunity to build on that – every workshop, talk or competition counts!';
    accent = '#d97706';
  } else {
    subject = club + ': ' + n + ' events and counting – your ' + AYL + ' activity snapshot';
    hook = h_(club) + ' has held <b>' + n + ' events</b> so far this academic year.' + (diff > 0 ? ' That’s ' + diff + ' more than at this point last year – great progress!' : diff === 0 ? ' Keep up the good work!' : ' That’s ' + (-diff) + ' fewer than at this point last year – there is still time to catch up!');
    accent = '#4f46e5';
  }
  const cmp = diff === 0 ? 'same as last year' : diff > 0 ? diff + ' more than last year' : (-diff) + ' fewer than last year';
  const cmpcol = diff > 0 ? '#16a34a' : diff < 0 ? '#dc2626' : '#64748b';
  const tile = (v, l, sub) => '<td style="padding:6px"><div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:14px 8px;text-align:center"><div style="font-size:28px;font-weight:800;color:#0f172a;line-height:1.1">' + v + '</div><div style="font-size:11px;color:#64748b;text-transform:uppercase;letter-spacing:.06em;margin-top:4px">' + l + '</div>' + (sub || '') + '</div></td>';
  let tiles = tile(n, 'Events so far') + tile(r.odd, 'Odd semester');
  if (S.inEven) tiles += tile(r.even, 'Even semester');
  tiles += tile(p, 'Last year', '<div style="font-size:11px;font-weight:700;color:' + cmpcol + ';margin-top:3px">' + cmp + '</div>');
  const row = (e, col, b) => '<tr><td style="padding:6px 8px;' + (b ? 'border-bottom:1px solid #eef2f7;' : '') + 'color:' + col + ';font-size:12px;white-space:nowrap"><b>' + fd_(e.d) + '</b></td><td style="padding:6px 8px;' + (b ? 'border-bottom:1px solid #eef2f7' : '') + '">' + h_(e.t) + '</td></tr>';
  const logos = logoSrc.map((src, i) => '<img src="' + src.src + '" alt="" width="' + src.w + '" height="' + src.h + '" style="display:block;margin:0 auto ' + (i < logoSrc.length - 1 ? 4 : 0) + 'px;width:' + src.w + 'px;height:' + src.h + 'px">').join('');
  const signoff = (props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF);
  const html = '<div style="background:#eef2f7;padding:20px 10px;font-family:Arial,Helvetica,sans-serif;color:#0f172a">'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="max-width:620px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border-collapse:separate">'
    + '<tr><td bgcolor="#1e1b4b" style="background:#1e1b4b;background-image:linear-gradient(120deg,#1e1b4b 0%,#3730a3 55%,#0891b2 100%);padding:24px 26px"><table width="100%" cellpadding="0" cellspacing="0"><tr>'
    + '<td width="112" valign="middle"><div style="background:#ffffff;border-radius:14px;padding:8px;width:92px;text-align:center">' + logos + '</div></td>'
    + '<td valign="middle" style="padding-left:16px;color:#ffffff"><div style="font-size:11px;letter-spacing:.16em;text-transform:uppercase;color:#a5b4fc;font-weight:700">Activity snapshot · ' + AYL + '</div>'
    + '<div style="font-size:24px;font-weight:800;line-height:1.2;margin-top:4px;color:#ffffff">' + h_(club) + '</div>'
    + '<div style="font-size:12px;color:#c7d2fe;margin-top:4px">1 July – ' + fd_(S.T) + ' · Events @ RSET</div></td></tr></table></td></tr>'
    + '<tr><td style="height:4px;background:' + accent + ';line-height:4px;font-size:0">&nbsp;</td></tr>'
    + '<tr><td style="padding:24px 26px 6px;font-size:14px;line-height:1.6">'
    + '<p style="margin:0 0 12px">Dear ' + h_(name || 'Coordinator') + ',</p>'
    + '<p style="margin:0 0 12px">Here is the event activity summary of <b>' + h_(club) + '</b> for the academic year <b>' + AYL + '</b>, based on the events recorded on Events @ RSET.</p>'
    + '<p style="margin:0 0 6px;padding:12px 14px;background:#f8fafc;border-left:4px solid ' + accent + ';border-radius:6px">' + hook + '</p></td></tr>'
    + '<tr><td style="padding:6px 20px"><table width="100%" cellpadding="0" cellspacing="0"><tr>' + tiles + '</tr></table></td></tr>'
    + '<tr><td style="padding:12px 26px 4px">'
    + (r.held.length ? '<div style="font-size:15px;font-weight:800;margin:6px 0 8px">Events this year <span style="color:#64748b;font-weight:600">(' + n + ')</span></div><table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;font-size:13px">' + r.held.map((e) => row(e, '#4f46e5', true)).join('') + '</table>' : '')
    + (r.up.length ? '<div style="font-size:15px;font-weight:800;margin:18px 0 6px">Coming up</div><table width="100%" cellpadding="0" cellspacing="0" style="background:#ecfeff;border-radius:10px;font-size:13px">' + r.up.map((e) => row(e, '#0891b2', false)).join('') + '</table>' : '')
    + '</td></tr>'
    + (attach ? '<tr><td style="padding:14px 26px 0;font-size:13px;color:#334155"><b>Attached:</b> the detailed ' + h_(club) + ' activity report for ' + AYL + ' (PDF).</td></tr>' : '')
    + '<tr><td style="padding:16px 26px 8px;font-size:13px;line-height:1.6;color:#334155"><p style="margin:0;padding:12px 14px;background:#fffbeb;border:1px solid #fde68a;border-radius:10px"><b>Missing an event?</b> If any event conducted by ' + h_(club) + ' is not listed above, please make sure it is entered in RSMS so that it appears on Events @ RSET and is counted.</p></td></tr>'
    + '<tr><td style="padding:12px 26px 22px;font-size:14px;line-height:1.6">' + h_(signoff).replace(/\n/g, '<br>') + '</td></tr>'
    + '<tr><td style="background:#f8fafc;padding:14px 26px;font-size:11px;color:#94a3b8;text-align:center">Rajagiri School of Engineering &amp; Technology (Autonomous), Kochi · Clubs, Associations &amp; Professional Bodies</td></tr>'
    + '</table></div>';
  const lines = ['Dear ' + (name || 'Coordinator') + ',', '', 'Here is the event activity summary of ' + club + ' for the academic year ' + AYL + ' (1 July – ' + fd_(S.T) + '), based on the events recorded on Events @ RSET.', '',
    hook.replace(/<[^>]+>/g, ''), '', 'Events so far: ' + n, 'Odd semester: ' + r.odd].concat(S.inEven ? ['Even semester: ' + r.even] : [])
    .concat(['Same time last year (to ' + fd_(S.lyCut) + '): ' + p + ' (' + cmp + ')', '']);
  if (r.held.length) lines.push('Events this year (' + n + ')', ...r.held.map((e) => fd_(e.d) + ': ' + e.t), '');
  if (r.up.length) lines.push('Coming up', ...r.up.map((e) => fd_(e.d) + ': ' + e.t), '');
  if (attach) lines.push('Attached: the detailed ' + club + ' activity report for ' + AYL + ' (PDF).', '');
  lines.push('Missing an event? If any event conducted by ' + club + ' is not listed above, please make sure it is entered in RSMS so that it appears on Events @ RSET and is counted.', '', signoff);
  return { subject, html, text: lines.join('\n') };
}

function pngSize_(bytes) {
  const b = (i) => (bytes[i] + 256) % 256;
  return [(b(16) << 24) | (b(17) << 16) | (b(18) << 8) | b(19), (b(20) << 24) | (b(21) << 16) | (b(22) << 8) | b(23)];
}
function logoBlobs_(club) {
  const files = club === '__RSET__' ? [null] : (LOGOS[club] || [null]);
  const cache = CacheService.getScriptCache();
  const maxH = files.length === 1 ? 60 : 34;
  return files.map((f, i) => {
    const url = f ? SITE + 'logos/' + f + '.png' : SITE + 'rset-logo.png';
    const key = 'logo:' + url;
    let b64 = cache.get(key), bytes;
    if (b64) bytes = Utilities.base64Decode(b64);
    else { bytes = UrlFetchApp.fetch(url).getContent(); try { cache.put(key, Utilities.base64Encode(bytes), 21600); } catch (e) { } }
    const wh = pngSize_(bytes); const k = Math.min(92 / wh[0], maxH / wh[1]);
    return { key: 'logo' + i, url, b64: Utilities.base64Encode(bytes), wh, blob: Utilities.newBlob(bytes, 'image/png', 'logo' + i + '.png'), w: Math.max(1, Math.round(wh[0] * k)), h: Math.max(1, Math.round(wh[1] * k)) };
  });
}

// ---------------- API for the page ----------------
function api_state() {
  const me = guard_();
  const S = stats_();
  const p = props_();
  return {
    me, owner: owner_(), allowed: allowed_(), sheetUrl: sheet_().getUrl(),
    coordinators: readCoordinators_(),
    skip: (p.getProperty('SKIP') ? JSON.parse(p.getProperty('SKIP')) : DEFAULT_SKIP).map(rn_),
    signoff: p.getProperty('SIGNOFF') || DEFAULT_SIGNOFF,
    attach: attach_(),
    lastRun: p.getProperty('LAST_RUN') ? JSON.parse(p.getProperty('LAST_RUN')) : null,
    quota: MailApp.getRemainingDailyQuota(),
    show: showFlags_(), auto: autoState_(),
    customClubs: readClubs_(), types: TYPES,
    period: { ay: S.ayLabel, from: fd_(S.start), to: fd_(S.T), updated: S.updated },
    clubs: S.clubs.map((c) => ({ club: c, n: S.per[c].n })),
  };
}

function api_saveCoordinators(rows) {
  const me = guard_();
  const clean = (rows || []).filter((r) => r && r.club && r.email && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(r.email))
    .map((r) => [String(r.club).trim(), role_(r.role), role_(r.role) === 'Club' ? '' : String(r.name || '').trim(), String(r.email).trim().toLowerCase(), new Date()]);
  const sh = sheet_().getSheetByName('Coordinators');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
  if (clean.length) sh.getRange(2, 1, clean.length, 5).setValues(clean);
  log_([[new Date(), me, '—', '—', '—', '—', 'Coordinator list replaced (' + clean.length + ' rows)', 'UPLOAD']]);
  writePublic_();
  return readCoordinators_();
}

/** Names only (never emails) for the public dashboard – this tab is the one published to the web. */
function showFlags_() {
  const p = props_();
  return { fac: p.getProperty('SHOW_FAC') !== '0' };
}
function readClubs_() {
  const sh = sheet_().getSheetByName('Clubs'); const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 6).getValues().filter((r) => r[0]).map((r) => ({ name: rn_(String(r[0]).trim()), action: /hide/i.test(r[1]) ? 'Hide' : 'Add', type: String(r[2] || ''), aliases: String(r[3] || ''), by: String(r[4] || ''), date: r[5] ? Utilities.formatDate(new Date(r[5]), 'Asia/Kolkata', 'dd MMM yyyy') : '' }));
}
function writePublic_() {
  const f = showFlags_();
  const rows = readCoordinators_().filter((c) => c.name && c.role === 'Faculty' && f.fac)
    .map((c) => [c.club, c.role, c.name, '', '']);
  readClubs_().forEach((c) => rows.push(c.action === 'Hide' ? [c.name, 'Hide', '', '', ''] : [c.name, 'Body', '', c.type, c.aliases]));
  const sh = sheet_().getSheetByName('Public names');
  sh.getRange(1, 1, 1, 5).setValues([['Club', 'Role', 'Name', 'Type', 'Organiser names']]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(5, sh.getLastColumn())).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 5).setValues(rows);
  return rows.length;
}

/** Add a new club/body to the dashboard (applied at the dashboard's next daily update). */
function api_addClub(name, type, aliases) {
  const me = guard_();
  name = String(name || '').replace(/\s+/g, ' ').trim();
  if (name.length < 2 || name.length > 80) throw new Error('Please enter the club name (2–80 characters).');
  if (/[<>"]/.test(name)) throw new Error('The name cannot contain < > or ".');
  if (TYPES.indexOf(type) < 0) throw new Error('Please choose the type of body.');
  const list = String(aliases || '').split(/[;,\n]/).map((a) => a.replace(/\s+/g, ' ').trim()).filter((a) => a.length >= 3 && !/[<>"]/.test(a)).slice(0, 8);
  const sh = sheet_().getSheetByName('Clubs');
  const existing = readClubs_();
  if (existing.some((c) => c.name.toLowerCase() === name.toLowerCase() && c.action === 'Add')) throw new Error(name + ' is already in the list of added clubs.');
  if (data_().clubs.some((c) => c.toLowerCase() === name.toLowerCase()) && !existing.some((c) => c.name.toLowerCase() === name.toLowerCase() && c.action === 'Hide')) throw new Error(name + ' is already on the dashboard.');
  sh.appendRow([name, 'Add', type, list.join('; '), me, new Date()]);
  writePublic_();
  return readClubs_();
}
/** Hide an existing club from the dashboard (its past events stay in the data but it is no longer listed). */
function api_hideClub(name) {
  const me = guard_();
  if (!data_().clubs.some((c) => c === name)) throw new Error('Unknown club.');
  sheet_().getSheetByName('Clubs').appendRow([name, 'Hide', '', '', me, new Date()]);
  writePublic_();
  return readClubs_();
}
/** Undo an added club or a hidden club. */
function api_removeClubEntry(name, action) {
  guard_();
  const sh = sheet_().getSheetByName('Clubs'); const n = sh.getLastRow();
  for (let r = n; r >= 2; r--) { const v = sh.getRange(r, 1, 1, 2).getValues()[0]; if (String(v[0]).trim() === name && (/hide/i.test(v[1]) ? 'Hide' : 'Add') === action) sh.deleteRow(r); }
  writePublic_();
  return readClubs_();
}
function api_setShow(fac) {
  guard_();
  props_().setProperty('SHOW_FAC', fac ? '1' : '0');
  return writePublic_();
}

function attach_() { return props_().getProperty('ATTACH') !== '0'; }
function api_saveSettings(skip, signoff, attach) {
  guard_();
  if (Array.isArray(skip)) props_().setProperty('SKIP', JSON.stringify(skip));
  if (typeof signoff === 'string' && signoff.trim()) props_().setProperty('SIGNOFF', signoff.trim().slice(0, 600));
  if (typeof attach === 'boolean') props_().setProperty('ATTACH', attach ? '1' : '0');
  return true;
}

function api_setAllowed(list) {
  const me = guard_();
  if (me !== owner_()) throw new Error('Only ' + owner_() + ' can change who has access.');
  const clean = (list || []).map((s) => String(s).trim().toLowerCase()).filter((s) => /@rajagiritech\.edu\.in$/.test(s));
  props_().setProperty('ALLOWED', JSON.stringify(clean));
  return allowed_();
}

function api_preview(club, name) {
  guard_();
  const S = stats_();
  const logos = logoBlobs_(club).map((l) => ({ src: l.url, w: l.w, h: l.h }));
  const m = build_(S, club, name || 'Coordinator', logos);
  return { subject: m.subject, html: m.html };
}

function greetName_(item) { return item.role === 'Club' ? item.club + ' Team' : (item.name || 'Coordinator'); }
function sendOne_(S, item, to, me) {
  const L = logoBlobs_(item.club), attach = attach_();
  const m = build_(S, item.club, greetName_(item), L.map((l) => ({ src: 'cid:' + l.key, w: l.w, h: l.h })), attach);
  const inline = {}; L.forEach((l) => { inline[l.key] = l.blob; });
  const opts = { to: to, subject: m.subject, body: m.text, htmlBody: m.html, inlineImages: inline, name: props_().getProperty('SENDER_NAME') || SENDER_NAME };
  if (attach) opts.attachments = [reportPdf_(S, item.club)];
  MailApp.sendEmail(opts);
  return m.subject;
}

// ---------------- PDF report (Google's HTML-to-PDF; simple table layout so it converts cleanly) ----------------
const PDF_CACHE = {};
/** The same club report PDF as the dashboard's "Club report (PDF)" – built by the dashboard's own clubpdf.js. */
function reportPdf_(S, club) {
  if (PDF_CACHE[club]) return PDF_CACHE[club];
  const name = 'RSET-' + club.replace(/[^A-Za-z0-9]+/g, '-') + '-' + S.ayLabel + '-report.pdf';
  let pdf;
  try {
    const K = pdfKit_(), D0 = data_();
    const files = [].concat(PDF_LOGOS[club] || []), logos = {};
    files.forEach((f) => { logos[f] = pngData_(SITE + 'logos/' + f + '.png'); });
    const events = D0.events.map((e) => ({ date: e.d, title: e.t, clubs: e.c, type: e.y, level: e.l, venue: e.v, end: e.e }));
    const fac = readCoordinators_().filter((c) => c.club === club && c.role === 'Faculty' && c.name).map((c) => c.name);
    const D = globalThis.RSETClubPdf.clubData({ events, club, ay: S.AY, today: S.T, dataStart: D0.start || '2023-07-01', nClubs: D0.clubs.length, category: (D0.cats || {})[club] || 'Other', coord: { faculty: fac, student: [] } });
    const doc = globalThis.RSETClubPdf.build({ jsPDF: K.jsPDF, fonts: K.fonts, D, logos, rset: pngData_(SITE + 'rset-logo.png'), clubLogos: files, darkLogos: ['ieee'] });
    const u8 = new Uint8Array(doc.output('arraybuffer'));
    pdf = Utilities.newBlob(Array.from(u8, (b) => (b > 127 ? b - 256 : b)), 'application/pdf', name);
  } catch (e) {
    console.error('Shared PDF builder failed, using simple layout: ' + (e && e.stack || e));
    pdf = Utilities.newBlob(reportHtml_(S, club), 'text/html', 'report.html').getAs('application/pdf').setName(name);
  }
  PDF_CACHE[club] = pdf;
  return pdf;
}
const PDF_LOGOS = Object.assign({}, LOGOS, { 'IEEE': ['ieee'] });
let PDFKIT_ = null;
function pdfKit_() {
  if (PDFKIT_) return PDFKIT_;
  installPolyfills_();
  const get = (u) => UrlFetchApp.fetch(u).getContentText();
  (0, eval)(get('https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js'));
  (0, eval)(get('https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js'));
  (0, eval)(get(SITE + 'clubpdf.js?v=' + Date.now()));
  const fonts = ['Inter_400Regular', 'Inter_600SemiBold', 'Inter_700Bold'].map((f) => Utilities.base64Encode(UrlFetchApp.fetch(SITE + 'fonts/' + f + '.ttf').getContent()));
  PDFKIT_ = { jsPDF: globalThis.jspdf.jsPDF, fonts };
  return PDFKIT_;
}
function pngData_(url) {
  const bytes = UrlFetchApp.fetch(url).getContent(), wh = pngSize_(bytes);
  return { data: 'data:image/png;base64,' + Utilities.base64Encode(bytes), w: wh[0], h: wh[1] };
}
/** Browser bits jsPDF expects (Apps Script has no window/atob/btoa/TextEncoder). */
function installPolyfills_() {
  const g = globalThis, A = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  if (typeof g.btoa !== 'function') g.btoa = function (s) { s = String(s); let o = '', i = 0; while (i < s.length) { const a = s.charCodeAt(i++), b = s.charCodeAt(i++), c = s.charCodeAt(i++); const n = (a << 16) | ((b || 0) << 8) | (c || 0); o += A[(n >> 18) & 63] + A[(n >> 12) & 63] + (isNaN(b) ? '=' : A[(n >> 6) & 63]) + (isNaN(c) ? '=' : A[n & 63]); } return o; };
  if (typeof g.atob !== 'function') g.atob = function (s) { s = String(s).replace(/[^A-Za-z0-9+/]/g, ''); const o = []; let i = 0; while (i < s.length) { const n = (A.indexOf(s[i++]) << 18) | (A.indexOf(s[i++]) << 12) | ((A.indexOf(s[i]) & 63) << 6) | (A.indexOf(s[i + 1]) & 63); const p1 = s[i] === undefined, p2 = s[i + 1] === undefined; i += 2; o.push(String.fromCharCode((n >> 16) & 255)); if (!p1) o.push(String.fromCharCode((n >> 8) & 255)); if (!p2) o.push(String.fromCharCode(n & 255)); } return o.join(''); };
  if (typeof g.TextEncoder !== 'function') { g.TextEncoder = function () {}; g.TextEncoder.prototype.encode = function (s) { const u = unescape(encodeURIComponent(s)), a = new Uint8Array(u.length); for (let i = 0; i < u.length; i++) a[i] = u.charCodeAt(i); return a; }; }
  if (typeof g.TextDecoder !== 'function') { g.TextDecoder = function () {}; g.TextDecoder.prototype.decode = function (a) { let s = ''; a = new Uint8Array(a); for (let i = 0; i < a.length; i++) s += String.fromCharCode(a[i]); try { return decodeURIComponent(escape(s)); } catch (e) { return s; } }; }
  if (typeof g.navigator === 'undefined') g.navigator = { userAgent: 'AppsScript' };
  if (typeof g.window === 'undefined') g.window = g;
  if (typeof g.self === 'undefined') g.self = g;
}
function api_previewPdf(club) {
  guard_();
  return Utilities.base64Encode(reportPdf_(stats_(), club).getBytes());
}
function reportHtml_(S, club) {
  const r = S.per[club], evs = r.held.concat(r.up), AYL = S.ayLabel, mut = '#64748b', line = '#e2e8f0';
  const img = (l, maxW, maxH) => { const k = Math.min(maxW / l.wh[0], maxH / l.wh[1]); return '<img src="data:image/png;base64,' + l.b64 + '" width="' + Math.round(l.wh[0] * k) + '" height="' + Math.round(l.wh[1] * k) + '">'; };
  const rset = logoBlobs_('__RSET__')[0];
  const logos = (LOGOS[club] ? logoBlobs_(club) : []).map((l, i, a) => img(l, 84, a.length > 1 ? 38 : 80)).join('<br>');
  const fac = readCoordinators_().filter((c) => c.club === club && c.role === 'Faculty' && c.name).map((c) => c.name);
  const diff = r.n - r.ly, cmp = diff === 0 ? 'same as last year' : diff > 0 ? diff + ' more than last year' : (-diff) + ' fewer than last year';
  const kpi = (v, l, sub, col) => '<td width="25%" style="border:1px solid ' + line + ';background:#f8fafc;padding:8px 10px;vertical-align:top"><div style="font-size:7.5pt;color:' + mut + ';font-weight:bold;text-transform:uppercase;letter-spacing:.5px">' + l + '</div><div style="font-size:20pt;font-weight:bold;margin-top:2px">' + v + '</div><div style="font-size:7.5pt;color:' + (col || mut) + '">' + (sub || '&nbsp;') + '</div></td>';
  const months = ['Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'];
  const mc = months.map(() => ({ h: 0, s: 0 })); evs.forEach((e) => { mc[(+e.d.slice(5, 7) + 5) % 12][e.d <= S.T ? 'h' : 's']++; });
  const mMax = Math.max(3, ...mc.map((m) => m.h + m.s));
  const bar = (n, max, col) => n ? '<table cellpadding="0" cellspacing="0" width="' + Math.max(2, Math.round(n / max * 100)) + '%"><tr><td bgcolor="' + col + '" style="background:' + col + ';height:9px;font-size:1px">&nbsp;</td></tr></table>' : '';
  const monthRows = mc.map((m, i) => '<tr><td width="34" style="font-size:8pt;color:' + mut + ';padding:2px 4px">' + months[i] + '</td><td style="padding:2px 0">' + bar(m.h + m.s, mMax, i < 5 ? '#4f46e5' : '#0ea5a4') + '</td><td width="30" style="font-size:8pt;font-weight:bold;padding:2px 4px;text-align:right">' + (m.h + m.s || '') + (m.s ? '*' : '') + '</td></tr>').join('');
  const tally = (key) => { const t = {}; evs.forEach((e) => { const k = e[key] || 'Not stated'; t[k] = (t[k] || 0) + 1; }); return Object.keys(t).map((k) => [k, t[k]]).sort((a, b) => b[1] - a[1]); };
  const small = (rows) => '<table width="100%" cellpadding="3" cellspacing="0" style="font-size:8.5pt">' + (rows.length ? rows.map(([k, v]) => '<tr><td style="border-bottom:1px solid ' + line + '">' + h_(k) + '</td><td style="border-bottom:1px solid ' + line + ';text-align:right;font-weight:bold">' + v + '</td></tr>').join('') : '<tr><td style="color:' + mut + '">No events</td></tr>') + '</table>';
  const years = Object.keys(r.years).map(Number).sort();
  const yMax = Math.max(1, ...years.map((y) => r.years[y]));
  const yearRows = years.map((y) => '<tr><td width="48" style="font-size:8pt;color:' + mut + ';padding:2px 4px">' + y + '-' + String(y + 1).slice(2) + '</td><td style="padding:2px 0">' + bar(r.years[y], yMax, y === S.AY ? '#4f46e5' : '#c7d2fe') + '</td><td width="26" style="font-size:8pt;font-weight:bold;text-align:right;padding:2px 4px">' + r.years[y] + '</td></tr>').join('');
  const sec = (t) => '<div style="font-size:11.5pt;font-weight:bold;margin:16px 0 6px;padding-left:7px;border-left:4px solid #4f46e5">' + t + '</div>';
  const evRows = evs.map((e) => '<tr' + (e.d > S.T ? ' style="color:' + mut + '"' : '') + '><td style="border-bottom:1px solid ' + line + ';white-space:nowrap;color:' + (e.d > S.T ? mut : '#4f46e5') + ';font-weight:bold">' + fd_(e.d) + (e.e && e.e !== e.d ? '<br>– ' + fd_(e.e) : '') + '</td><td style="border-bottom:1px solid ' + line + '">' + h_(e.t) + (e.d > S.T ? ' <i>(scheduled)</i>' : '') + (e.c.length > 1 ? '<div style="font-size:7.5pt;color:' + mut + '">With ' + h_(e.c.filter((x) => x !== club).join(', ')) + '</div>' : '') + '</td><td style="border-bottom:1px solid ' + line + '">' + h_(e.y) + '</td><td style="border-bottom:1px solid ' + line + '">' + h_(e.l) + '</td></tr>').join('');
  return '<html><head><meta charset="utf-8"><style>body{font-family:Arial,Helvetica,sans-serif;color:#0f172a;font-size:9.5pt;margin:0} table{border-collapse:collapse}</style></head><body>'
    + '<table width="100%"><tr><td>' + img(rset, 150, 52) + '</td><td style="text-align:right;font-size:8pt;color:' + mut + ';line-height:1.5">Club activity report · Academic year <b>' + AYL + '</b><br>' + fd_(S.start) + ' – ' + fd_(S.T) + '<br>Source: Events @ RSET</td></tr></table>'
    + '<div style="border-top:2px solid #7b1e24;margin:8px 0 14px;font-size:1px">&nbsp;</div>'
    + '<table width="100%"><tr>' + (logos ? '<td width="100" style="border:1px solid ' + line + ';text-align:center;padding:6px">' + logos + '</td>' : '') + '<td style="padding-left:' + (logos ? 14 : 0) + 'px;vertical-align:middle">'
    + '<div style="font-size:7.5pt;color:' + mut + ';letter-spacing:1px;text-transform:uppercase;font-weight:bold">' + h_(CATS_[club] || '') + '</div>'
    + '<div style="font-size:22pt;font-weight:bold;margin:2px 0">' + h_(club) + '</div><div style="color:' + mut + '">Event activity report for the academic year ' + AYL + '</div>'
    + (fac.length ? '<div style="margin-top:6px;font-size:8.5pt"><span style="color:' + mut + '">Faculty coordinators:</span> <b>' + h_(fac.join(', ')) + '</b></div>' : '') + '</td></tr></table>'
    + '<table width="100%" cellspacing="6" style="border-collapse:separate;margin-top:10px"><tr>' + kpi(r.n, 'Events held so far', r.up.length ? r.up.length + ' more scheduled' : '') + kpi(r.odd, 'Odd semester', 'Jul – Nov') + kpi(r.even, 'Even semester', 'Dec – Jun') + kpi((diff > 0 ? '+' : '') + diff, 'Compared with last year', cmp + ' (to ' + fd_(S.lyCut) + ')', diff > 0 ? '#059669' : diff < 0 ? '#dc2626' : mut) + '</tr></table>'
    + '<table width="100%"><tr><td width="50%" style="vertical-align:top;padding-right:10px">' + sec('Events by month') + '<table width="100%" cellpadding="0" cellspacing="0">' + monthRows + '</table>' + (r.up.length ? '<div style="font-size:7pt;color:' + mut + '">* includes scheduled events</div>' : '') + '</td>'
    + '<td width="50%" style="vertical-align:top;padding-left:10px">' + sec('Year by year') + '<table width="100%" cellpadding="0" cellspacing="0">' + yearRows + '</table>' + sec('Event types') + small(tally('y')) + '</td></tr></table>'
    + sec('Event level') + small(tally('l'))
    + sec('Event list (' + evs.length + ')')
    + (evs.length ? '<table width="100%" cellpadding="4" cellspacing="0" style="font-size:8.5pt"><tr style="background:#f1f5f9;color:' + mut + ';font-size:7.5pt;font-weight:bold"><td>DATE</td><td>EVENT</td><td>TYPE</td><td>LEVEL</td></tr>' + evRows + '</table>' : '<div style="color:' + mut + '">No events recorded so far this academic year.</div>')
    + '<div style="margin-top:18px;border-top:1px solid ' + line + ';padding-top:6px;font-size:7.5pt;color:' + mut + '">Rajagiri School of Engineering &amp; Technology (Autonomous), Kochi · Based on events recorded on Events @ RSET · Generated ' + fd_(S.T) + '</div>'
    + '</body></html>';
}

function api_sendTest(club, name) {
  const me = guard_();
  const S = stats_();
  const subj = sendOne_(S, { club, name: name || 'Coordinator' }, me, me);
  log_([[new Date(), me, club, 'Test', name || '', me, subj, 'TEST']]);
  return me;
}

/** items: [{club, role, name, email}] – sends a small batch; the page calls this repeatedly. */
function api_sendBatch(items, runId) {
  const me = guard_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const S = stats_();
    const cache = CacheService.getScriptCache();
    const out = [], logRows = [];
    items.forEach((it) => {
      const key = 'sent:' + runId + ':' + it.club + ':' + it.email;
      if (cache.get(key)) { out.push({ email: it.email, club: it.club, ok: true, skipped: true }); return; }
      try {
        const subj = sendOne_(S, it, it.email, me);
        cache.put(key, '1', 21600);
        out.push({ email: it.email, club: it.club, ok: true });
        logRows.push([new Date(), me, it.club, it.role, it.name, it.email, subj, 'SENT']);
      } catch (e) {
        out.push({ email: it.email, club: it.club, ok: false, error: String(e.message || e) });
        logRows.push([new Date(), me, it.club, it.role, it.name, it.email, '', 'FAILED: ' + (e.message || e)]);
      }
    });
    if (logRows.length) log_(logRows);
    props_().setProperty('LAST_RUN', JSON.stringify({ at: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'), by: me, runId }));
    return out;
  } finally { lock.releaseLock(); }
}

function log_(rows) {
  const sh = sheet_().getSheetByName('Send log');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/** Run once from the editor to grant permissions and create the private Sheet. */
function setup() {
  const ss = sheet_();
  writePublic_();
  Logger.log('Sheet: ' + ss.getUrl());
  Logger.log('Clubs in dashboard: ' + data_().clubs.length);
  Logger.log('Mail quota left today: ' + MailApp.getRemainingDailyQuota());
}


// ---------------- automatic monthly emails ----------------
function rolesSetting_() { const v = props_().getProperty('ROLES'); return v ? JSON.parse(v) : ['Faculty', 'Club']; }
function skipSetting_() { const p = props_(); return (p.getProperty('SKIP') ? JSON.parse(p.getProperty('SKIP')) : DEFAULT_SKIP).map(rn_); }
function autoState_() {
  const t = ScriptApp.getProjectTriggers().some((x) => x.getHandlerFunction() === 'monthlySend');
  const p = props_();
  return { on: t, hour: +(p.getProperty('AUTO_HOUR') || 9), roles: rolesSetting_(), last: p.getProperty('AUTO_LAST') ? JSON.parse(p.getProperty('AUTO_LAST')) : null };
}
function api_setAuto(on, hour, roles) {
  const me = guard_();
  if (me !== owner_()) throw new Error('Only ' + owner_() + ' can switch automatic emails on or off, so that they are always sent from that account.');
  hour = Math.max(6, Math.min(20, +hour || 9));
  roles = (roles || []).filter((r) => r === 'Faculty' || r === 'Club');
  if (on && !roles.length) throw new Error('Tick at least one of “Faculty coordinators” or “Club email IDs”.');
  ScriptApp.getProjectTriggers().filter((t) => ['monthlySend', 'monthlyContinue'].indexOf(t.getHandlerFunction()) >= 0).forEach((t) => ScriptApp.deleteTrigger(t));
  props_().setProperty('AUTO_HOUR', String(hour));
  if (roles.length) props_().setProperty('ROLES', JSON.stringify(roles));
  if (on) ScriptApp.newTrigger('monthlySend').timeBased().onMonthDay(1).atHour(hour).nearMinute(0).inTimezone('Asia/Kolkata').create();
  return autoState_();
}
function autoRecipients_() {
  const roles = rolesSetting_(), skip = new Set(skipSetting_()), clubs = new Set(data_().clubs);
  return readCoordinators_().filter((c) => roles.indexOf(c.role) >= 0 && !skip.has(c.club) && clubs.has(c.club))
    .sort((a, b) => (a.club + a.email < b.club + b.email ? -1 : 1));
}
/** Runs on the 1st of each month (time-driven trigger). */
function monthlySend() {
  const T = today_();
  if (T.slice(5, 7) === '07') { props_().setProperty('AUTO_LAST', JSON.stringify({ at: fd_(T), sent: 0, failed: 0, note: 'Skipped – new academic year starts in July' })); return; }
  CacheService.getScriptCache().remove('data');
  props_().setProperty('AUTO_RUN', JSON.stringify({ day: T, done: 0, sent: 0, failed: [] }));
  monthlyContinue();
}
/** Sends in chunks so a long list never hits Google's 6-minute limit; schedules itself to carry on. */
function monthlyContinue() {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'monthlyContinue').forEach((t) => ScriptApp.deleteTrigger(t));
  const run = JSON.parse(props_().getProperty('AUTO_RUN') || 'null'); if (!run) return;
  const list = autoRecipients_(), S = stats_(), t0 = Date.now(), logRows = [];
  while (run.done < list.length && Date.now() - t0 < 4.5 * 60 * 1000) {
    const it = list[run.done++];
    try { const subj = sendOne_(S, it, it.email, 'automatic'); run.sent++; logRows.push([new Date(), 'Automatic (monthly)', it.club, it.role, it.name, it.email, subj, 'SENT']); }
    catch (e) { run.failed.push(it.club + ' → ' + it.email + ': ' + (e.message || e)); logRows.push([new Date(), 'Automatic (monthly)', it.club, it.role, it.name, it.email, '', 'FAILED: ' + (e.message || e)]); }
  }
  if (logRows.length) log_(logRows);
  if (run.done < list.length) {
    props_().setProperty('AUTO_RUN', JSON.stringify(run));
    ScriptApp.newTrigger('monthlyContinue').timeBased().after(60 * 1000).create();
    return;
  }
  props_().deleteProperty('AUTO_RUN');
  const summary = { at: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'), sent: run.sent, failed: run.failed.length };
  props_().setProperty('AUTO_LAST', JSON.stringify(summary));
  props_().setProperty('LAST_RUN', JSON.stringify({ at: summary.at, by: 'Automatic (monthly)', runId: 'auto-' + run.day }));
  const body = 'The monthly club status emails were sent automatically.\n\nSent: ' + run.sent + '\nFailed: ' + run.failed.length
    + (run.failed.length ? '\n\n' + run.failed.join('\n') : '') + '\n\nFull log: ' + sheet_().getUrl() + '\n\nTo stop these, open the Club Mailer and untick “Send automatically every month”.';
  MailApp.sendEmail({ to: allowed_().join(','), subject: 'Club status emails sent – ' + run.sent + ' emails (' + fd_(run.day) + ')', body: body, name: props_().getProperty('SENDER_NAME') || SENDER_NAME });
}
