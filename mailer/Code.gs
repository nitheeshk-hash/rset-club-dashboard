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
function doGet(e) {
  const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!isAllowed_(me)) {
    return HtmlService.createHtmlOutput('<div style="font-family:Arial;padding:40px;max-width:520px">'
      + '<h2>Not authorised</h2><p>This page is only for the Office of Student Affairs. You are signed in as <b>'
      + escape_(me || 'unknown') + '</b>.</p><p>Ask the Dean – Student Affairs office to add your account.</p></div>').setTitle('RSET Admin’s Corner');
  }
  if (e && e.parameter && e.parameter.page === 'guide') {
    return HtmlService.createHtmlOutputFromFile('Guide').setTitle('Admin Guide – RSET Admin’s Corner')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('RSET Admin’s Corner')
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
  if (!ss.getSheetByName('Logos')) {
    const lg = ss.insertSheet('Logos');
    lg.getRange(1, 1, 1, 3).setValues([['Club', 'Logo (PNG, base64)', 'Updated']]).setFontWeight('bold');
    lg.setFrozenRows(1);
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
  const slim = { updated: d.updated, start: d.start, clubs: d.clubs, cats: d.categories || {}, events: d.events.map((e) => ({ i: e.id, d: e.date, t: e.title, c: e.clubs, y: e.type || '', l: e.level || '', v: e.venue || '', e: e.end || '', ld: e.lead || [], sg: e.sdgs || [], sc: e.sdgc || null })) };
  try { cache.put('data', JSON.stringify(slim), 600); } catch (e) { /* too big for cache – fine */ }
  return slim;
}
let CATS_ = {};
function targets_() { const p = props_(); return { events: +(p.getProperty('TARGET_EVENTS') || 15), weekend: +(p.getProperty('TARGET_WEEKEND') || 4) }; }
function isWeekend_(e) {
  const s = Date.UTC(+e.d.slice(0, 4), +e.d.slice(5, 7) - 1, +e.d.slice(8, 10));
  const t = e.e && e.e > e.d ? Math.min(Date.UTC(+e.e.slice(0, 4), +e.e.slice(5, 7) - 1, +e.e.slice(8, 10)), s + 13 * 864e5) : s;
  for (let x = s; x <= t; x += 864e5) { const w = new Date(x).getUTCDay(); if (w === 0 || w === 6) return true; }
  return false;
}
function targetStatus_(n, target, a, b, today) {
  if (n >= target) return 'met'; if (today < a) return 'upcoming'; if (today > b) return 'missed';
  const u = (d) => Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10));
  return n >= Math.floor(target * (u(today) - u(a) + 864e5) / (u(b) - u(a) + 864e5)) ? 'ontrack' : 'behind';
}
const ST_TXT_ = { met: 'Target met', ontrack: 'On track', behind: 'Behind target', missed: 'Target not met', upcoming: 'Not started' };
const ST_COL_ = { met: '#059669', ontrack: '#0e7490', behind: '#b45309', missed: '#dc2626', upcoming: '#64748b' };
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
  // event entries to correct (this academic year, held so far) – same checks as the dashboard's "Event entries to check"
  Object.keys(per).forEach((c) => { per[c].fix = []; });
  const norm = (t) => String(t || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const yr = D.events.filter((e) => e.d >= start && e.d <= T).slice().sort((a, b) => (a.d < b.d ? -1 : a.d > b.d ? 1 : 0));
  const issues = new Map(); const add = (e, txt) => { if (!issues.has(e)) issues.set(e, []); if (issues.get(e).indexOf(txt) < 0) issues.get(e).push(txt); };
  yr.forEach((e, i) => {
    const ty = String(e.y || '').trim(), title = String(e.t || '').trim();
    if (!ty || /^not stated$/i.test(ty)) add(e, 'Event type is not filled in');
    else if (/^others?$/i.test(ty)) add(e, 'Event type is "Others" – please choose a more specific type if one fits');
    if (title.length < 3) add(e, 'Event title is missing');
    const sdg = sdgIssue_(e); if (sdg) add(e, sdg);
    if (e.e && e.e < e.d) add(e, 'End date is before the start date');
    else if (e.e) { const days = Math.round((Date.parse(e.e) - Date.parse(e.d)) / 864e5) + 1; if (days > 30) add(e, 'Runs for ' + days + ' days – please check the dates'); }
    const n = norm(title); if (n.length < 4) return;
    for (let j = i + 1; j < yr.length; j++) {
      const f = yr[j]; if ((Date.parse(f.d) - Date.parse(e.d)) / 864e5 > 3) break;
      if (norm(f.t) === n && f.c.some((c) => e.c.indexOf(c) >= 0)) { add(e, 'Possible duplicate – the same title is also entered for ' + fd_(f.d)); add(f, 'Possible duplicate – the same title is also entered for ' + fd_(e.d)); }
    }
  });
  issues.forEach((list, e) => e.c.forEach((c) => { if (per[c]) per[c].fix.push({ e, list }); }));
  // current semester target progress (held events only)
  const tg = targets_(), semA = T > oddEnd ? AY + '-12-01' : start, semB = T > oddEnd ? (AY + 1) + '-06-30' : oddEnd;
  const semRanges = [['odd', start, oddEnd], ['even', AY + '-12-01', (AY + 1) + '-06-30']];
  Object.keys(per).forEach((c) => {
    per[c].sems = semRanges.map(([k, a, b]) => {
      const held = per[c].held.filter((e) => e.d >= a && e.d <= b), wk = held.filter(isWeekend_).length;
      return { k, n: held.length, wk, st: targetStatus_(held.length, tg.events, a, b, T), wst: targetStatus_(wk, tg.weekend, a, b, T) };
    });
    per[c].sem = per[c].sems[T > oddEnd ? 1 : 0];
  });
  return { T, AY, ayLabel: AY + '-' + String(AY + 1).slice(2), start, lyCut, inEven: T > oddEnd, per, updated: D.updated, clubs: D.clubs, tg, semName: T > oddEnd ? 'Even semester (Dec – Jun)' : 'Odd semester (Jul – Nov)' };
}

// ---------------- email ----------------
function h_(s) { return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function escape_(s) { return h_(s); }

// ---- email building blocks ----
function hookOf_(S, club) {
  const r = S.per[club]; const n = r.n, p = r.ly, diff = n - p, AYL = S.ayLabel;
  let subject, hook, accent;
  if (n === 0) {
    subject = club + ': let’s put your first ' + AYL + ' event on the board';
    hook = 'We haven’t seen any ' + h_(club) + ' events on Events @ RSET yet this academic year. ' + (S.inEven ? 'There is still time this semester' : 'The even semester (December – June) is the perfect stage') + ' for your first one – we’d love to see ' + h_(club) + ' in action!';
    accent = '#dc2626';
  } else if (r.top) {
    subject = club + ': ' + n + ' events and counting – your ' + AYL + ' activity snapshot';
    hook = 'Congratulations! With <b>' + n + ' events</b> so far, ' + h_(club) + ' is one of the most active clubs and organisations at RSET this academic year.' + (diff > 0 ? ' That’s ' + diff + ' more than at this point last year – fantastic momentum!' : ' Keep the energy going!');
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
  return { subject, hook, accent, cmp, cmpcol: diff > 0 ? '#16a34a' : diff < 0 ? '#dc2626' : '#64748b' };
}
/** The per-organisation part of an email: highlight, number tiles, targets and event list (HTML rows + text lines). */
function clubRows_(S, club) {
  const r = S.per[club], H0 = hookOf_(S, club), n = r.n, p = r.ly;
  const tile = (v, l, sub) => '<td style="padding:6px"><div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:14px 8px;text-align:center"><div style="font-size:28px;font-weight:800;color:#0f172a;line-height:1.1">' + v + '</div><div style="font-size:11px;color:#64748b;text-transform:uppercase;letter-spacing:.06em;margin-top:4px">' + l + '</div>' + (sub || '') + '</div></td>';
  let tiles = tile(n, 'Events so far') + tile(r.odd, 'Odd semester');
  if (S.inEven) tiles += tile(r.even, 'Even semester');
  tiles += tile(p, 'Last year', '<div style="font-size:11px;font-weight:700;color:' + H0.cmpcol + ';margin-top:3px">' + H0.cmp + '</div>');
  const row = (e) => '<tr><td style="padding:6px 8px;border-bottom:1px solid #eef2f7;color:#4f46e5;font-size:12px;white-space:nowrap"><b>' + fd_(e.d) + '</b></td><td style="padding:6px 8px;border-bottom:1px solid #eef2f7">' + h_(e.t) + '</td></tr>';
  const html = '<tr><td style="padding:6px 26px 0"><p style="margin:0 0 6px;padding:12px 14px;background:#f8fafc;border-left:4px solid ' + H0.accent + ';border-radius:6px;font-size:14px;line-height:1.6">' + H0.hook + '</p></td></tr>'
    + '<tr><td style="padding:6px 20px"><table width="100%" cellpadding="0" cellspacing="0"><tr>' + tiles + '</tr></table></td></tr>'
    + targetBlock_(S, r)
    + '<tr><td style="padding:12px 26px 4px">'
    + (r.held.length ? '<div style="font-size:15px;font-weight:800;margin:6px 0 8px">Events this year <span style="color:#64748b;font-weight:600">(' + n + ')</span></div><table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;font-size:13px">' + r.held.map(row).join('') + '</table>' : '')
    + '</td></tr>'
    + fixBlock_(r);
  const text = [H0.hook.replace(/<[^>]+>/g, ''), '', 'Events so far: ' + n, 'Odd semester: ' + r.odd].concat(S.inEven ? ['Even semester: ' + r.even] : [])
    .concat(['Same time last year (to ' + fd_(S.lyCut) + '): ' + p + ' (' + H0.cmp + ')', ''])
    .concat(r.sems.map((sm) => (sm.k === 'odd' ? 'Odd semester (Jul – Nov)' : 'Even semester (Dec – Jun)') + ': events ' + sm.n + ' / ' + S.tg.events + ', weekend events ' + sm.wk + ' / ' + S.tg.weekend + ' (' + ST_TXT_[sm.st] + ')')).concat([''])
    .concat(r.held.length ? ['Events this year (' + n + ')'].concat(r.held.map((e) => fd_(e.d) + ': ' + e.t)).concat(['']) : [])
    .concat(r.fix.length ? ['Event entries to correct (' + r.fix.length + ') – please update these in RSMS so they are counted correctly:'].concat(r.fix.map((x) => fd_(x.e.d) + ': ' + x.e.t + ' – ' + x.list.join('; '))).concat(['']) : []);
  return { html, text, H: H0 };
}
// SDG alignment check (made by sdg_check.py in the dashboard repo; see the dashboard's SDGs tab)
const SDG_NAMES_ = ['', 'No Poverty', 'Zero Hunger', 'Good Health and Well-being', 'Quality Education', 'Gender Equality', 'Clean Water and Sanitation', 'Affordable and Clean Energy', 'Decent Work and Economic Growth', 'Industry, Innovation and Infrastructure', 'Reduced Inequalities', 'Sustainable Cities and Communities', 'Responsible Consumption and Production', 'Climate Action', 'Life Below Water', 'Life on Land', 'Peace, Justice and Strong Institutions', 'Partnerships for the Goals'];
function sdgIssue_(e) {
  const c = e.sc; if (!c) return '';
  const list = (a) => (a || []).map((n) => 'SDG ' + n + ' ' + (SDG_NAMES_[n] || '')).join(', ');
  if (c.status === 'mismatch') return 'SDG mapping: ' + list(c.bad) + ((c.bad || []).length > 1 ? ' do' : ' does') + ' not seem to match the event description – please check the SDGs mapped' + ((c.suggest || []).length ? ' (a closer match may be ' + list(c.suggest) + ')' : '') + ', or add a clearer description and objective';
  if (c.status === 'none') return 'No SDG is mapped – please map the SDG(s) this event supports' + ((c.suggest || []).length ? ' (for example ' + list(c.suggest) + ')' : '');
  return '';
}
/** "Event entries to correct" box – shown only when an organisation has entries to fix. */
function fixBlock_(r) {
  if (!r.fix || !r.fix.length) return '';
  const row = (x) => '<tr><td style="padding:6px 8px;border-bottom:1px solid #fde68a;font-size:12px;white-space:nowrap;vertical-align:top"><b>' + fd_(x.e.d) + '</b></td><td style="padding:6px 8px;border-bottom:1px solid #fde68a;font-size:13px">' + h_(x.e.t || '(no title)') + '<div style="font-size:12px;color:#92400e;margin-top:2px">' + x.list.map(h_).join('<br>') + '</div></td></tr>';
  return '<tr><td style="padding:12px 26px 4px"><div style="background:#fffbeb;border:1px solid #fde68a;border-radius:10px;padding:12px 14px">'
    + '<div style="font-size:15px;font-weight:800;margin:0 0 4px">Event entries to correct <span style="color:#92400e;font-weight:600">(' + r.fix.length + ')</span></div>'
    + '<div style="font-size:12.5px;color:#334155;margin-bottom:8px">Please update these in RSMS so that they are counted correctly.' + (r.fix.some((x) => x.list.some((t) => /SDG/.test(t))) ? ' SDG notes come from an automatic check of the event description against the 17 goals; if the mapping is right, a fuller description and objective will clear the note.' : '') + '</div>'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">' + r.fix.map(row).join('') + '</table></div></td></tr>';
}
const logoImgs_ = (logoSrc) => logoSrc.map((src, i) => '<img src="' + src.src + '" alt="" width="' + src.w + '" height="' + src.h + '" style="display:block;margin:0 auto ' + (i < logoSrc.length - 1 ? 4 : 0) + 'px;width:' + src.w + 'px;height:' + src.h + 'px">').join('');
/** Standard email frame: gradient header (optional logo box), accent bar, body rows, sign-off and footer. */
function frame_(o) {
  const signoff = o.signoff || (props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF);
  return '<div style="background:#eef2f7;padding:20px 10px;font-family:Arial,Helvetica,sans-serif;color:#0f172a">'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="max-width:620px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border-collapse:separate">'
    + '<tr><td bgcolor="#1e1b4b" style="background:#1e1b4b;background-image:linear-gradient(120deg,#1e1b4b 0%,#3730a3 55%,#0891b2 100%);padding:24px 26px"><table width="100%" cellpadding="0" cellspacing="0"><tr>'
    + (o.logos ? '<td width="112" valign="middle"><div style="background:#ffffff;border-radius:14px;padding:8px;width:92px;text-align:center">' + o.logos + '</div></td>' : '')
    + '<td valign="middle" style="padding-left:' + (o.logos ? 16 : 0) + 'px;color:#ffffff"><div style="font-size:11px;letter-spacing:.16em;text-transform:uppercase;color:#a5b4fc;font-weight:700">' + o.eyebrow + '</div>'
    + '<div style="font-size:24px;font-weight:800;line-height:1.2;margin-top:4px;color:#ffffff">' + o.title + '</div>'
    + '<div style="font-size:12px;color:#c7d2fe;margin-top:4px">' + o.sub + '</div></td></tr></table></td></tr>'
    + '<tr><td style="height:4px;background:' + (o.accent || '#4f46e5') + ';line-height:4px;font-size:0">&nbsp;</td></tr>'
    + o.rows
    + '<tr><td style="padding:12px 26px 22px;font-size:14px;line-height:1.6">' + h_(signoff).replace(/\n/g, '<br>') + '</td></tr>'
    + '<tr><td style="background:#f8fafc;padding:14px 26px;font-size:11px;color:#94a3b8;text-align:center">Rajagiri School of Engineering &amp; Technology (Autonomous), Kochi · Clubs, Associations &amp; Professional Bodies</td></tr>'
    + '</table></div>';
}
const para_ = (html) => '<tr><td style="padding:18px 26px 4px;font-size:14px;line-height:1.6">' + html + '</td></tr>';
const missing_ = (what) => '<tr><td style="padding:16px 26px 8px;font-size:13px;line-height:1.6;color:#334155"><p style="margin:0;padding:12px 14px;background:#fffbeb;border:1px solid #fde68a;border-radius:10px"><b>Missing an event?</b> If any event conducted by ' + what + ' is not listed above, please make sure it is entered in RSMS so that it appears on Events @ RSET and is counted.</p></td></tr>';

function build_(S, club, name, logoSrc, attach) {
  const AYL = S.ayLabel, c = clubRows_(S, club), signoff = (props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF);
  const html = frame_({ logos: logoImgs_(logoSrc), eyebrow: 'Activity snapshot · ' + AYL, title: h_(club), sub: '1 July – ' + fd_(S.T) + ' · Events @ RSET', accent: c.H.accent,
    rows: para_('<p style="margin:0 0 12px">Dear ' + h_(name || 'Coordinator') + ',</p><p style="margin:0">Here is the event activity summary of <b>' + h_(club) + '</b> for the academic year <b>' + AYL + '</b>, based on the events recorded on Events @ RSET.</p>')
      + c.html
      + (attach ? '<tr><td style="padding:14px 26px 0;font-size:13px;color:#334155"><b>Attached:</b> the detailed ' + h_(club) + ' activity report for ' + AYL + ' (PDF).</td></tr>' : '')
      + missing_(h_(club)) });
  const lines = ['Dear ' + (name || 'Coordinator') + ',', '', 'Here is the event activity summary of ' + club + ' for the academic year ' + AYL + ' (1 July – ' + fd_(S.T) + '), based on the events recorded on Events @ RSET.', ''].concat(c.text);
  if (attach) lines.push('Attached: the detailed ' + club + ' activity report for ' + AYL + ' (PDF).', '');
  lines.push('Missing an event? If any event conducted by ' + club + ' is not listed above, please make sure it is entered in RSMS so that it appears on Events @ RSET and is counted.', '', signoff);
  return { subject: c.H.subject, html, text: lines.join('\n') };
}
/** One email for a faculty coordinator covering all the organisations they coordinate. logosByClub: {club: [{src,w,h}]} */
function buildCombined_(S, clubs, name, logosByClub, attach) {
  const AYL = S.ayLabel, list = clubs.length === 2 ? clubs.join(' and ') : clubs.slice(0, -1).join(', ') + ' and ' + clubs[clubs.length - 1];
  let rows = para_('<p style="margin:0 0 12px">Dear ' + h_(name || 'Coordinator') + ',</p><p style="margin:0">Here is the event activity summary of the ' + clubs.length + ' organisations you coordinate – <b>' + h_(list) + '</b> – for the academic year <b>' + AYL + '</b>, based on the events recorded on Events @ RSET.</p>');
  const text = ['Dear ' + (name || 'Coordinator') + ',', '', 'Here is the event activity summary of the ' + clubs.length + ' organisations you coordinate (' + list + ') for ' + AYL + ', based on the events recorded on Events @ RSET.', ''];
  clubs.forEach((club) => {
    const c = clubRows_(S, club), lg = (logosByClub[club] || []).map((l) => '<img src="' + l.src + '" alt="" width="' + Math.round(l.w * 0.6) + '" height="' + Math.round(l.h * 0.6) + '" style="vertical-align:middle;margin-right:8px">').join('');
    rows += '<tr><td style="padding:22px 26px 4px"><div style="border-top:2px solid #e2e8f0;padding-top:16px;font-size:19px;font-weight:800">' + lg + h_(club) + '</div></td></tr>' + c.html;
    text.push('=== ' + club + ' ===', ...c.text);
  });
  if (attach) { rows += '<tr><td style="padding:14px 26px 0;font-size:13px;color:#334155"><b>Attached:</b> the detailed activity report of each organisation for ' + AYL + ' (PDF).</td></tr>'; text.push('Attached: the detailed activity report of each organisation (PDF).', ''); }
  rows += missing_('these organisations');
  const total = clubs.reduce((t, c) => t + S.per[c].n, 0);
  return { subject: 'Your organisations’ ' + AYL + ' activity snapshot: ' + list + ' (' + total + ' events)', html: frame_({ eyebrow: 'Activity snapshot · ' + AYL, title: 'Your ' + clubs.length + ' organisations', sub: '1 July – ' + fd_(S.T) + ' · Events @ RSET', rows }), text: text.concat(['Missing an event? Please make sure it is entered in RSMS so that it appears on Events @ RSET and is counted.', '', props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF]).join('\n') };
}
function targetBlock_(S, r) {
  const t = S.tg;
  const bar = (n, target, st) => '<table width="100%" cellpadding="0" cellspacing="0" style="background:#e2e8f0;border-radius:99px"><tr><td style="height:8px;font-size:1px;line-height:8px;border-radius:99px;background:' + ST_COL_[st] + ';width:' + Math.max(1, Math.min(100, Math.round(n / target * 100))) + '%">&nbsp;</td><td style="font-size:1px">&nbsp;</td></tr></table>';
  const row = (sm) => {
    const name = sm.k === 'odd' ? 'Odd semester' : 'Even semester', when = sm.k === 'odd' ? 'Jul – Nov' : 'Dec – Jun';
    return '<tr><td colspan="3" style="padding:10px 0 2px;font-size:13px;font-weight:800;border-top:' + (sm.k === 'odd' ? '0' : '1px solid #eef2f7') + '">' + name + ' <span style="font-weight:400;color:#64748b">(' + when + ')</span><span style="float:right;font-size:12px;font-weight:700;color:' + ST_COL_[sm.st] + '">' + ST_TXT_[sm.st] + '</span></td></tr>'
      + '<tr><td style="padding:3px 0;font-size:12px;color:#475569;width:120px">Events</td><td style="padding:3px 8px">' + bar(sm.n, t.events, sm.st) + '</td><td style="padding:3px 0;font-size:13px;font-weight:700;white-space:nowrap;text-align:right;width:56px">' + sm.n + ' / ' + t.events + '</td></tr>'
      + '<tr><td style="padding:3px 0 6px;font-size:12px;color:#475569">Weekend events</td><td style="padding:3px 8px 6px">' + bar(sm.wk, t.weekend, sm.wst) + '</td><td style="padding:3px 0 6px;font-size:13px;font-weight:700;white-space:nowrap;text-align:right">' + sm.wk + ' / ' + t.weekend + '</td></tr>';
  };
  const cur = r.sem, need = cur.n >= t.events ? 'Events target reached this semester' : (t.events - cur.n) + ' more event' + (t.events - cur.n === 1 ? '' : 's') + ' needed this semester';
  const needW = cur.wk >= t.weekend ? 'weekend target reached' : (t.weekend - cur.wk) + ' more weekend event' + (t.weekend - cur.wk === 1 ? '' : 's') + ' needed';
  return '<tr><td style="padding:10px 26px 0"><div style="border:1px solid #e2e8f0;border-radius:12px;padding:12px 14px">'
    + '<div style="font-size:14px;font-weight:800">Semester targets ' + S.ayLabel + '</div>'
    + '<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:2px">' + r.sems.map(row).join('') + '</table>'
    + '<div style="font-size:12px;color:#64748b;margin-top:4px">Target: ' + t.events + ' events per semester, including ' + t.weekend + ' on Saturdays or Sundays. ' + need + ' · ' + needW + '.</div>'
    + '</div></td></tr>';
}
function pngSize_(bytes) {
  const b = (i) => (bytes[i] + 256) % 256;
  return [(b(16) << 24) | (b(17) << 16) | (b(18) << 8) | b(19), (b(20) << 24) | (b(21) << 16) | (b(22) << 8) | b(23)];
}
/** Logos uploaded in Admin's Corner: {club: base64 PNG}. */
let CUSTOM_LOGOS_ = null;
function customLogos_() {
  if (CUSTOM_LOGOS_) return CUSTOM_LOGOS_;
  const sh = sheet_().getSheetByName('Logos'), n = sh.getLastRow(), out = {};
  if (n >= 2) sh.getRange(2, 1, n - 1, 2).getValues().forEach((r) => { if (r[0] && r[1]) out[rn_(String(r[0]).trim())] = String(r[1]).trim(); });
  return (CUSTOM_LOGOS_ = out);
}
const slug_ = (c) => 'custom-' + c.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
function setLogo_(club, b64) {
  const sh = sheet_().getSheetByName('Logos'), n = sh.getLastRow();
  for (let r = n; r >= 2; r--) if (rn_(String(sh.getRange(r, 1).getValue()).trim()) === club) sh.deleteRow(r);
  if (b64) {
    b64 = String(b64).replace(/^data:image\/png;base64,/, '').trim();
    if (b64.length > 48000) throw new Error('The logo is too large – please use a smaller image.');
    const bytes = Utilities.base64Decode(b64);
    if (!((bytes[0] & 255) === 137 && bytes[1] === 80 && bytes[2] === 78 && bytes[3] === 71)) throw new Error('The logo must be a PNG image.');
    sh.appendRow([club, b64, new Date()]);
  }
  CUSTOM_LOGOS_ = null;
}
function api_setLogo(club, b64) {
  guard_();
  const known = data_().clubs.concat(readClubs_().filter((c) => c.action === 'Add').map((c) => c.name));
  if (known.indexOf(club) < 0) throw new Error('Unknown club.');
  setLogo_(club, b64 || '');
  writePublic_();
  return Object.keys(customLogos_());
}
function logoBlobs_(club) {
  const custom = club !== '__RSET__' && customLogos_()[club];
  if (custom) {
    const bytes = Utilities.base64Decode(custom), wh = pngSize_(bytes), k = Math.min(92 / wh[0], 60 / wh[1]);
    return [{ key: 'logo0', url: '', b64: custom, wh, blob: Utilities.newBlob(bytes, 'image/png', 'logo0.png'), w: Math.max(1, Math.round(wh[0] * k)), h: Math.max(1, Math.round(wh[1] * k)) }];
  }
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
    me, owner: owner_(), url: ScriptApp.getService().getUrl(), allowed: allowed_(), sheetUrl: sheet_().getUrl(),
    coordinators: readCoordinators_(),
    skip: (p.getProperty('SKIP') ? JSON.parse(p.getProperty('SKIP')) : DEFAULT_SKIP).map(rn_),
    signoff: p.getProperty('SIGNOFF') || DEFAULT_SIGNOFF,
    attach: attach_(),
    lastRun: p.getProperty('LAST_RUN') ? JSON.parse(p.getProperty('LAST_RUN')) : null,
    quota: MailApp.getRemainingDailyQuota(),
    clash: clashState_(),
    show: showFlags_(), auto: autoState_(), targets: targets_(), mgmt: mgmt_(), combine: combine_(), rem: remState_(), appreciate: appreciate_(),
    customClubs: readClubs_(), types: TYPES, logos: Object.keys(customLogos_()), dates: dates_(),
    period: { ay: S.ayLabel, from: fd_(S.start), to: fd_(S.T), updated: S.updated },
    clubs: S.clubs.map((c) => ({ club: c, n: S.per[c].n })), cats: CATS_,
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
  const tg = targets_(); rows.push(['target_events', 'Setting', String(tg.events), '', ''], ['target_weekend', 'Setting', String(tg.weekend), '', '']);
  dates_().forEach((d) => rows.push([d.title, 'Date', d.kind, d.from, d.to]));
  rows.forEach((r) => r.push(''));
  const cus = customLogos_(); Object.keys(cus).forEach((c) => rows.push([c, 'Logo', '', '', '', cus[c]]));
  const sh = sheet_().getSheetByName('Public names');
  sh.getRange(1, 1, 1, 6).setValues([['Club', 'Role', 'Name', 'Type', 'Organiser names', 'Logo']]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(6, sh.getLastColumn())).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);
  return rows.length;
}

/** Add a new club/body to the dashboard (applied at the dashboard's next daily update). */
const MAIL_OK_ = (e) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e);
/** Clean a club's contacts: faculty [{name,email}] + club email. Throws on a bad email. */
function cleanContacts_(faculty, clubEmail) {
  const fac = (faculty || []).map((f) => ({ name: String((f && f.name) || '').replace(/\s+/g, ' ').trim().slice(0, 80), email: String((f && f.email) || '').trim().toLowerCase() }))
    .filter((f) => f.name || f.email).slice(0, 6);
  fac.forEach((f) => { if (!MAIL_OK_(f.email)) throw new Error('Please enter a valid email ID for ' + (f.name || 'each faculty coordinator') + '.'); if (!f.name) throw new Error('Please enter the name of the coordinator with email ' + f.email + '.'); });
  const ce = String(clubEmail || '').trim().toLowerCase();
  if (ce && !MAIL_OK_(ce)) throw new Error('Please enter a valid club email ID.');
  return { fac, ce };
}
/** Replace one club's rows in the Coordinators tab (other clubs are untouched). */
function writeContacts_(club, c) {
  const sh = sheet_().getSheetByName('Coordinators'); const n = sh.getLastRow();
  const keep = n > 1 ? sh.getRange(2, 1, n - 1, 5).getValues().filter((r) => String(r[0]).trim() && rn_(String(r[0]).trim()) !== club) : [];
  c.fac.forEach((f) => keep.push([club, 'Faculty', f.name, f.email, new Date()]));
  if (c.ce) keep.push([club, 'Club', '', c.ce, new Date()]);
  if (n > 1) sh.getRange(2, 1, n - 1, 5).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, 5).setValues(keep);
}
/** Set the faculty coordinators and club email ID of one club. */
function api_setClubContacts(club, faculty, clubEmail) {
  const me = guard_();
  club = String(club || '').trim(); if (!club) throw new Error('Choose a club.');
  const c = cleanContacts_(faculty, clubEmail);
  writeContacts_(club, c);
  log_([[new Date(), me, club, '—', '—', '—', 'Contacts updated (' + c.fac.length + ' faculty' + (c.ce ? ' + club email' : '') + ')', 'EDIT']]);
  writePublic_();
  return readCoordinators_();
}
function api_addClub(name, type, aliases, logo, faculty, clubEmail) {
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
  const contacts = cleanContacts_(faculty, clubEmail);
  if (logo) setLogo_(name, logo);
  sh.appendRow([name, 'Add', type, list.join('; '), me, new Date()]);
  if (contacts.fac.length || contacts.ce) writeContacts_(name, contacts);
  writePublic_();
  return { clubs: readClubs_(), coordinators: readCoordinators_() };
}
/** Hide an existing club from the dashboard (its past events stay in the data but it is no longer listed). */
function api_hideClub(name) {
  const me = guard_();
  if (!data_().clubs.some((c) => c === name)) throw new Error('Unknown club.');
  if (!readClubs_().some((c) => c.name === name && c.action === 'Hide')) sheet_().getSheetByName('Clubs').appendRow([name, 'Hide', '', '', me, new Date()]);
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
function api_saveSettings(skip, signoff, attach, combine) {
  guard_();
  if (Array.isArray(skip)) props_().setProperty('SKIP', JSON.stringify(skip));
  if (typeof signoff === 'string' && signoff.trim()) props_().setProperty('SIGNOFF', signoff.trim().slice(0, 600));
  if (typeof attach === 'boolean') props_().setProperty('ATTACH', attach ? '1' : '0');
  if (typeof combine === 'boolean') props_().setProperty('COMBINE', combine ? '1' : '0');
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
  const clubs = (item.clubs && item.clubs.length ? item.clubs : [item.club]).filter((c) => S.per[c]), attach = attach_();
  if (!clubs.length) throw new Error('Unknown organisation');
  const opts = { to: to, name: props_().getProperty('SENDER_NAME') || SENDER_NAME }, inline = {};
  let m;
  if (clubs.length === 1) {
    const L = logoBlobs_(clubs[0]);
    m = build_(S, clubs[0], greetName_(Object.assign({}, item, { club: clubs[0] })), L.map((l) => ({ src: 'cid:' + l.key, w: l.w, h: l.h })), attach);
    L.forEach((l) => { inline[l.key] = l.blob; });
  } else {
    const byClub = {};
    clubs.forEach((c, ci) => { byClub[c] = (LOGOS[c] || customLogos_()[c]) ? logoBlobs_(c).map((l, i) => { const key = 'l' + ci + '_' + i; inline[key] = l.blob; return { src: 'cid:' + key, w: l.w, h: l.h }; }) : []; });
    m = buildCombined_(S, clubs, item.name, byClub, attach);
  }
  Object.assign(opts, { subject: m.subject, body: m.text, htmlBody: m.html, inlineImages: inline });
  if (attach) opts.attachments = clubs.map((c) => reportPdf_(S, c));
  MailApp.sendEmail(opts);
  return m.subject;
}
/** One faculty email per coordinator (all their organisations) when "combine" is on. */
function combine_() { return props_().getProperty('COMBINE') !== '0'; }
function groupItems_(items, combine) {
  if (!combine) return items.map((it) => Object.assign({}, it, { clubs: [it.club] }));
  const out = [], fac = {};
  items.forEach((it) => {
    if (it.role !== 'Faculty') { out.push(Object.assign({}, it, { clubs: [it.club] })); return; }
    const k = it.email.toLowerCase();
    if (!fac[k]) { fac[k] = Object.assign({}, it, { clubs: [] }); out.push(fac[k]); }
    if (fac[k].clubs.indexOf(it.club) < 0) fac[k].clubs.push(it.club);
  });
  return out;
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
    const cl = customLogos_()[club];
    const files = cl ? [slug_(club)] : [].concat(PDF_LOGOS[club] || []), logos = {};
    if (cl) { const b = Utilities.base64Decode(cl), wh = pngSize_(b); logos[files[0]] = { data: 'data:image/png;base64,' + cl, w: wh[0], h: wh[1] }; }
    else files.forEach((f) => { logos[f] = pngData_(SITE + 'logos/' + f + '.png'); });
    const events = D0.events.map((e) => ({ date: e.d, title: e.t, clubs: e.c, type: e.y, level: e.l, venue: e.v, end: e.e, lead: e.ld }));
    const fac = readCoordinators_().filter((c) => c.club === club && c.role === 'Faculty' && c.name).map((c) => c.name);
    const D = globalThis.RSETClubPdf.clubData({ events, club, ay: S.AY, today: S.T, dataStart: D0.start || '2023-07-01', nClubs: D0.clubs.length, category: (D0.cats || {})[club] || 'Other', coord: { faculty: fac, student: [] }, targets: targets_() });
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
  const r = S.per[club], evs = r.held, AYL = S.ayLabel, mut = '#64748b', line = '#e2e8f0';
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
      const key = 'sent:' + runId + ':' + (it.clubs || [it.club]).join('+') + ':' + it.email;
      if (cache.get(key)) { out.push({ email: it.email, club: (it.clubs || [it.club]).join(', '), ok: true, skipped: true }); return; }
      try {
        const subj = sendOne_(S, it, it.email, me);
        cache.put(key, '1', 21600);
        out.push({ email: it.email, club: (it.clubs || [it.club]).join(', '), ok: true });
        logRows.push([new Date(), me, (it.clubs || [it.club]).join(', '), it.role, it.name, it.email, subj, 'SENT']);
      } catch (e) {
        out.push({ email: it.email, club: (it.clubs || [it.club]).join(', '), ok: false, error: String(e.message || e) });
        logRows.push([new Date(), me, (it.clubs || [it.club]).join(', '), it.role, it.name, it.email, '', 'FAILED: ' + (e.message || e)]);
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
  const items = readCoordinators_().filter((c) => roles.indexOf(c.role) >= 0 && !skip.has(c.club) && clubs.has(c.club))
    .sort((a, b) => (a.club + a.email < b.club + b.email ? -1 : 1));
  return groupItems_(items, combine_());
}
/** Runs on the 1st of each month (time-driven trigger). */
function monthlySend() {
  const T = today_();
  let ap = 0; try { ap = sendAppreciations_(T); } catch (e) { console.error(e); }
  if (T.slice(5, 7) === '07') { props_().setProperty('AUTO_LAST', JSON.stringify({ at: fd_(T), sent: 0, failed: 0, note: 'Skipped – new academic year starts in July' + (ap ? ' (' + ap + ' appreciation emails sent)' : '') })); return; }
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
    try { const subj = sendOne_(S, it, it.email, 'automatic'); run.sent++; logRows.push([new Date(), 'Automatic (monthly)', it.clubs.join(', '), it.role, it.name, it.email, subj, 'SENT']); }
    catch (e) { run.failed.push(it.clubs.join(', ') + ' → ' + it.email + ': ' + (e.message || e)); logRows.push([new Date(), 'Automatic (monthly)', it.clubs.join(', '), it.role, it.name, it.email, '', 'FAILED: ' + (e.message || e)]); }
  }
  if (logRows.length) log_(logRows);
  if (run.done < list.length) {
    props_().setProperty('AUTO_RUN', JSON.stringify(run));
    ScriptApp.newTrigger('monthlyContinue').timeBased().after(60 * 1000).create();
    return;
  }
  props_().deleteProperty('AUTO_RUN');
  let mg = 0; try { mg = sendManagement_(mgmt_()); } catch (e) { run.failed.push('Management summary: ' + (e.message || e)); }
  const summary = { at: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'), sent: run.sent, failed: run.failed.length };
  props_().setProperty('AUTO_LAST', JSON.stringify(summary));
  props_().setProperty('LAST_RUN', JSON.stringify({ at: summary.at, by: 'Automatic (monthly)', runId: 'auto-' + run.day }));
  const body = 'The monthly club status emails were sent automatically.\n\nSent: ' + run.sent + (mg ? '\nManagement summary sent to ' + mg + ' recipient(s).' : '') + '\nFailed: ' + run.failed.length
    + (run.failed.length ? '\n\n' + run.failed.join('\n') : '') + '\n\nFull log: ' + sheet_().getUrl() + '\n\nTo stop these, open Admin’s Corner and untick “Send automatically every month”.';
  MailApp.sendEmail({ to: allowed_().join(','), subject: 'Club status emails sent – ' + run.sent + ' emails (' + fd_(run.day) + ')', body: body, name: props_().getProperty('SENDER_NAME') || SENDER_NAME });
}


// ---------------- targets + management summary ----------------
function api_saveTargets(events, weekend) {
  guard_();
  events = Math.round(+events); weekend = Math.round(+weekend);
  if (!(events >= 1 && events <= 200) || !(weekend >= 0 && weekend <= 100)) throw new Error('Enter sensible numbers for the targets.');
  props_().setProperty('TARGET_EVENTS', String(events)); props_().setProperty('TARGET_WEEKEND', String(weekend));
  writePublic_();
  return targets_();
}
// ---------------- exam and holiday dates (shown on the dashboard calendar) ----------------
function dates_() { const v = props_().getProperty('DATES'); return v ? JSON.parse(v) : []; }
function api_saveDates(list) {
  guard_();
  const iso = /^\d{4}-\d\d-\d\d$/;
  const clean = (list || []).map((d) => ({ title: String(d.title || '').replace(/\s+/g, ' ').trim().slice(0, 80), kind: ['exam', 'holiday', 'break'].includes(d.kind) ? d.kind : 'other', from: String(d.from || ''), to: String(d.to || d.from || '') }))
    .filter((d) => d.title && iso.test(d.from)).map((d) => ({ ...d, to: iso.test(d.to) && d.to >= d.from ? d.to : d.from }))
    .sort((a, b) => a.from.localeCompare(b.from)).slice(0, 200);
  props_().setProperty('DATES', JSON.stringify(clean));
  writePublic_();
  return clean;
}
function mgmt_() { const v = props_().getProperty('MGMT'); return v ? JSON.parse(v) : []; }
function api_saveMgmt(list) {
  guard_();
  const clean = [...new Set((list || []).map((x) => String(x).trim().toLowerCase()).filter((x) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)))].slice(0, 20);
  props_().setProperty('MGMT', JSON.stringify(clean));
  return clean;
}
function api_sendMgmtTest() { const me = guard_(); sendManagement_([me]); return me; }
/** Consolidated PDF (same builder as the dashboard's "Download report") + a short summary email. */
function sendManagement_(to) {
  if (!to || !to.length) return 0;
  const S = stats_(), K = pdfKit_(), D0 = data_();
  const events = D0.events.map((e) => ({ date: e.d, title: e.t, clubs: e.c, type: e.y, level: e.l, venue: e.v, end: e.e, lead: e.ld }));
  const coord = {}; readCoordinators_().filter((c) => c.role === 'Faculty' && c.name).forEach((c) => { (coord[c.club] = coord[c.club] || { faculty: [], student: [] }).faculty.push(c.name); });
  const files = [...new Set(Object.keys(PDF_LOGOS).flatMap((c) => PDF_LOGOS[c]))];
  const resp = UrlFetchApp.fetchAll(files.map((f) => SITE + 'logos/' + f + '.png').concat([SITE + 'rset-logo.png']));
  const logos = {}; files.forEach((f, i) => { const b = resp[i].getContent(), wh = pngSize_(b); logos[f] = { data: 'data:image/png;base64,' + Utilities.base64Encode(b), w: wh[0], h: wh[1] }; });
  const rb = resp[files.length].getContent(), rwh = pngSize_(rb), rset = { data: 'data:image/png;base64,' + Utilities.base64Encode(rb), w: rwh[0], h: rwh[1] };
  const logoMap = Object.assign({}, PDF_LOGOS), cus = customLogos_();
  Object.keys(cus).forEach((c) => { const b = Utilities.base64Decode(cus[c]), wh = pngSize_(b); logos[slug_(c)] = { data: 'data:image/png;base64,' + cus[c], w: wh[0], h: wh[1] }; logoMap[c] = [slug_(c)]; });
  const D = globalThis.RSETClubPdf.allData({ events, clubs: D0.clubs, cats: D0.cats || {}, ay: S.AY, sem: 'all', thr: 2, today: S.T, dataStart: D0.start || '2023-07-01', updated: D0.updated, targets: targets_() });
  const doc = globalThis.RSETClubPdf.buildAll({ jsPDF: K.jsPDF, fonts: K.fonts, D, logos, logoMap, rset, darkLogos: ['ieee'], coord });
  const u8 = new Uint8Array(doc.output('arraybuffer'));
  const pdf = Utilities.newBlob(Array.from(u8, (b) => (b > 127 ? b - 256 : b)), 'application/pdf', 'RSET-consolidated-event-report-' + S.ayLabel + '.pdf');
  // summary numbers for the current semester
  const vals = Object.keys(S.per).map((c) => S.per[c]), cnt = (k) => vals.filter((v) => v.sem.st === k).length;
  const top = Object.keys(S.per).sort((a, b) => S.per[b].n - S.per[a].n).slice(0, 5);
  const totalHeld = new Set(); D0.events.forEach((e) => { if (e.d >= S.start && e.d <= S.T) totalHeld.add(e.d + '|' + e.t); });
  const cell = (v, l, col) => '<td style="padding:6px"><div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:12px 6px;text-align:center"><div style="font-size:24px;font-weight:800;color:' + (col || '#0f172a') + '">' + v + '</div><div style="font-size:11px;color:#64748b;text-transform:uppercase;letter-spacing:.05em">' + l + '</div></div></td>';
  const html = '<div style="background:#eef2f7;padding:20px 10px;font-family:Arial,Helvetica,sans-serif;color:#0f172a"><table width="100%" cellpadding="0" cellspacing="0" style="max-width:620px;margin:0 auto;background:#fff;border-radius:16px;overflow:hidden">'
    + '<tr><td bgcolor="#1e1b4b" style="background:#1e1b4b;background-image:linear-gradient(120deg,#1e1b4b 0%,#3730a3 55%,#0891b2 100%);padding:22px 26px;color:#fff"><div style="font-size:11px;letter-spacing:.16em;text-transform:uppercase;color:#a5b4fc;font-weight:700">Monthly summary · ' + S.ayLabel + '</div><div style="font-size:24px;font-weight:800;margin-top:4px">Clubs, Associations &amp; Professional Bodies</div><div style="font-size:12px;color:#c7d2fe;margin-top:4px">1 July – ' + fd_(S.T) + ' · Events @ RSET</div></td></tr>'
    + '<tr><td style="padding:20px 26px 4px;font-size:14px;line-height:1.6">Here is this month’s summary of club activity. The full consolidated report is attached as a PDF.</td></tr>'
    + '<tr><td style="padding:6px 20px"><table width="100%" cellpadding="0" cellspacing="0"><tr>' + cell(totalHeld.size, 'Events so far') + cell(vals.filter((v) => v.n).length + '/' + vals.length, 'Active organisations') + '</tr><tr>'
    + cell(cnt('met'), 'Met semester target', '#059669') + cell(cnt('ontrack'), 'On track', '#0e7490') + '</tr><tr>' + cell(cnt('behind') + cnt('missed'), 'Behind target', '#b45309') + cell(vals.filter((v) => v.sem.wk >= S.tg.weekend).length, 'Weekend target met', '#059669') + '</tr></table></td></tr>'
    + '<tr><td style="padding:12px 26px"><div style="font-size:15px;font-weight:800;margin-bottom:6px">Most active this year</div><table width="100%" cellpadding="0" cellspacing="0" style="font-size:13px">' + top.map((c, i) => '<tr><td style="padding:6px 0;border-bottom:1px solid #eef2f7;color:#64748b;width:22px">' + (i + 1) + '</td><td style="padding:6px 0;border-bottom:1px solid #eef2f7">' + h_(c) + '</td><td style="padding:6px 0;border-bottom:1px solid #eef2f7;text-align:right;font-weight:700">' + S.per[c].n + '</td></tr>').join('') + '</table>'
    + '<div style="font-size:12px;color:#64748b;margin-top:10px">Semester target: ' + S.tg.events + ' events per organisation, including ' + S.tg.weekend + ' on weekends (' + S.semName + ').</div>'
    + (S.inEven ? (() => { const oddEnd = S.AY + '-11-30', res = vals.map((v) => { const h = v.held.filter((e) => e.d <= oddEnd); return { n: h.length, wk: h.filter(isWeekend_).length }; });
        return '<div style="margin-top:10px;padding:10px 12px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;font-size:13px"><b>Odd semester result (Jul – Nov):</b> ' + res.filter((x) => x.n >= S.tg.events).length + ' of ' + res.length + ' organisations met the events target, ' + res.filter((x) => x.wk >= S.tg.weekend).length + ' met the weekend target.</div>'; })() : '')
    + '</td></tr>'
    + '<tr><td style="padding:12px 26px 22px;font-size:14px;line-height:1.6">' + h_(props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF).replace(/\n/g, '<br>') + '</td></tr></table></div>';
  MailApp.sendEmail({ to: to.join(','), subject: 'Club activity summary – ' + fd_(S.T) + ' (' + S.ayLabel + ')', body: 'Monthly club activity summary. The consolidated report is attached as a PDF.', htmlBody: html, attachments: [pdf], name: props_().getProperty('SENDER_NAME') || SENDER_NAME });
  log_([[new Date(), 'Management summary', '—', 'Management', '', to.join(', '), 'Club activity summary', 'SENT']]);
  return to.length;
}


// ---------------- target reminders (15th of chosen months) + appreciation (semester end) ----------------
function appreciate_() { return props_().getProperty('APPRECIATE') !== '0'; }
function remState_() {
  const p = props_();
  return { on: ScriptApp.getProjectTriggers().some((t) => t.getHandlerFunction() === 'reminderRun'), months: p.getProperty('REM_MONTHS') ? JSON.parse(p.getProperty('REM_MONTHS')) : [10, 3], last: p.getProperty('REM_LAST') || '' };
}
function api_setReminders(on, months, appreciate) {
  const me = guard_();
  if (typeof appreciate === 'boolean') props_().setProperty('APPRECIATE', appreciate ? '1' : '0');
  months = (months || []).map(Number).filter((m) => m >= 1 && m <= 12 && m !== 7 && m !== 12);
  props_().setProperty('REM_MONTHS', JSON.stringify(months));
  const want = !!on && months.length > 0, has = remState_().on;
  if (want !== has) {
    if (me !== owner_()) throw new Error('Only ' + owner_() + ' can switch reminders on or off, so that they are sent from that account.');
    ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'reminderRun').forEach((t) => ScriptApp.deleteTrigger(t));
    if (want) ScriptApp.newTrigger('reminderRun').timeBased().onMonthDay(15).atHour(+(props_().getProperty('AUTO_HOUR') || 9)).nearMinute(0).inTimezone('Asia/Kolkata').create();
  }
  return remState_();
}
/** Group the chosen recipients of the given organisations by email address. */
function recipientsFor_(clubs) {
  const roles = rolesSetting_(), set = new Set(clubs), by = {};
  readCoordinators_().filter((c) => set.has(c.club) && roles.indexOf(c.role) >= 0).forEach((c) => {
    const k = c.email.toLowerCase(); if (!by[k]) by[k] = { email: c.email, role: c.role, name: c.name, clubs: [] };
    if (by[k].clubs.indexOf(c.club) < 0) by[k].clubs.push(c.club);
  });
  return Object.keys(by).map((k) => by[k]);
}
function greetList_(r) { return r.role === 'Club' ? (r.clubs.length === 1 ? r.clubs[0] + ' Team' : 'Team') : (r.name || 'Coordinator'); }
function sendReminder_(S, r, to) {
  const t = S.tg, sem = S.semName, end = S.inEven ? fd_((S.AY + 1) + '-06-30') : fd_(S.AY + '-11-30');
  const rowsHtml = r.clubs.map((c) => { const sm = S.per[c].sem; const ne = Math.max(0, t.events - sm.n), nw = Math.max(0, t.weekend - sm.wk);
    return '<tr><td style="padding:10px 12px;border-bottom:1px solid #eef2f7"><b>' + h_(c) + '</b><div style="font-size:12px;color:#64748b">' + sm.n + ' of ' + t.events + ' events · ' + sm.wk + ' of ' + t.weekend + ' weekend events</div></td><td style="padding:10px 12px;border-bottom:1px solid #eef2f7;text-align:right;font-size:13px;color:#b45309;font-weight:700;white-space:nowrap">' + (ne ? ne + ' more event' + (ne === 1 ? '' : 's') : 'Events done') + (nw ? '<br>' + nw + ' more on weekends' : '') + '</td></tr>'; }).join('');
  const html = frame_({ eyebrow: 'Target reminder · ' + sem, title: r.clubs.length === 1 ? h_(r.clubs[0]) : 'Your organisations', sub: 'Semester ends ' + end + ' · Events @ RSET', accent: '#d97706',
    rows: para_('<p style="margin:0 0 12px">Dear ' + h_(greetList_(r)) + ',</p><p style="margin:0">A friendly reminder: the semester target is <b>' + t.events + ' events</b>, including <b>' + t.weekend + ' on Saturdays or Sundays</b>. Here is where things stand on ' + fd_(S.T) + ' – there is still time to reach it before ' + end + '.</p>')
      + '<tr><td style="padding:10px 26px"><table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #e2e8f0;border-radius:12px;border-collapse:separate;font-size:14px">' + rowsHtml + '</table></td></tr>'
      + missing_(r.clubs.length === 1 ? h_(r.clubs[0]) : 'your organisations') });
  const text = ['Dear ' + greetList_(r) + ',', '', 'Reminder: the semester target is ' + t.events + ' events, including ' + t.weekend + ' on weekends. Status on ' + fd_(S.T) + ' (semester ends ' + end + '):', '']
    .concat(r.clubs.map((c) => { const sm = S.per[c].sem; return c + ': ' + sm.n + '/' + t.events + ' events, ' + sm.wk + '/' + t.weekend + ' weekend events'; }));
  MailApp.sendEmail({ to: to, subject: 'Target reminder – ' + (r.clubs.length === 1 ? r.clubs[0] : r.clubs.length + ' organisations') + ': ' + sem, body: text.join('\n'), htmlBody: html, name: props_().getProperty('SENDER_NAME') || SENDER_NAME });
}
/** Runs on the 15th (time-driven trigger); sends only in the chosen months, to organisations behind target. */
function reminderRun() {
  const T = today_(), st = remState_();
  if (st.months.indexOf(+T.slice(5, 7)) < 0) return;
  const S = stats_(), skip = new Set(skipSetting_());
  const behind = Object.keys(S.per).filter((c) => !skip.has(c) && (S.per[c].sem.st === 'behind' || S.per[c].sem.wst === 'behind'));
  let n = 0; const rows = [];
  recipientsFor_(behind).forEach((r) => { try { sendReminder_(S, r, r.email); n++; rows.push([new Date(), 'Automatic (reminder)', r.clubs.join(', '), r.role, r.name, r.email, 'Target reminder', 'SENT']); } catch (e) { rows.push([new Date(), 'Automatic (reminder)', r.clubs.join(', '), r.role, r.name, r.email, '', 'FAILED: ' + (e.message || e)]); } });
  if (rows.length) log_(rows);
  props_().setProperty('REM_LAST', fd_(T) + ' – ' + n + ' reminders to ' + behind.length + ' organisations');
}
function api_sendReminderTest(club) { const me = guard_(); sendReminder_(stats_(), { role: 'Faculty', name: 'Coordinator', clubs: [club] }, me); return me; }

/** Organisations that met both targets in a semester that has just ended (run on 1 Dec and 1 Jul). */
function semesterWinners_(T) {
  const m = +T.slice(5, 7), y = +T.slice(0, 4);
  let a, b, label;
  if (m === 12) { a = y + '-07-01'; b = y + '-11-30'; label = 'Odd semester ' + y + '-' + String(y + 1).slice(2); }
  else if (m === 7) { a = (y - 1) + '-12-01'; b = y + '-06-30'; label = 'Even semester ' + (y - 1) + '-' + String(y).slice(2); }
  else return null;
  const D = data_(), tg = targets_(), per = {};
  D.events.forEach((e) => { if (e.d < a || e.d > b) return; const w = isWeekend_(e); e.c.forEach((c) => { const p = per[c] = per[c] || { n: 0, wk: 0 }; p.n++; if (w) p.wk++; }); });
  return { label, winners: Object.keys(per).filter((c) => per[c].n >= tg.events && per[c].wk >= tg.weekend).map((c) => ({ club: c, n: per[c].n, wk: per[c].wk })) };
}
function sendAppreciation_(r, res, to) {
  const tg = targets_(), mine = res.winners.filter((w) => r.clubs.indexOf(w.club) >= 0);
  const list = mine.map((w) => '<tr><td style="padding:10px 12px;border-bottom:1px solid #eef2f7"><b>' + h_(w.club) + '</b></td><td style="padding:10px 12px;border-bottom:1px solid #eef2f7;text-align:right;font-size:13px"><b style="color:#059669">' + w.n + '</b> events · <b style="color:#059669">' + w.wk + '</b> on weekends</td></tr>').join('');
  const html = frame_({ eyebrow: 'Target achieved · ' + res.label, title: mine.length === 1 ? h_(mine[0].club) : 'Your organisations', sub: 'Congratulations from the Office of Student Affairs', accent: '#059669',
    rows: para_('<p style="margin:0 0 12px">Dear ' + h_(greetList_(r)) + ',</p><p style="margin:0">Congratulations! ' + (mine.length === 1 ? h_(mine[0].club) + ' has' : 'Your organisations have') + ' achieved the semester target for the <b>' + res.label + '</b> – at least <b>' + tg.events + ' events</b>, including <b>' + tg.weekend + ' on weekends</b>. Thank you to the coordinators and students who made it happen.</p>')
      + '<tr><td style="padding:10px 26px 4px"><table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #bbf7d0;background:#f0fdf4;border-radius:12px;border-collapse:separate;font-size:14px">' + list + '</table></td></tr>'
      + para_('Your organisation now carries a <b>Target achieved</b> badge on the RSET Event Analytics dashboard. Keep up the great work in the coming semester!') });
  MailApp.sendEmail({ to: to, subject: 'Congratulations – target achieved: ' + mine.map((w) => w.club).join(', ') + ' (' + res.label + ')', body: 'Congratulations! ' + mine.map((w) => w.club + ': ' + w.n + ' events, ' + w.wk + ' on weekends').join('; ') + '. Target achieved for the ' + res.label + '.', htmlBody: html, name: props_().getProperty('SENDER_NAME') || SENDER_NAME });
}
function sendAppreciations_(T) {
  if (!appreciate_()) return 0;
  const res = semesterWinners_(T); if (!res || !res.winners.length) return 0;
  let n = 0; const rows = [];
  recipientsFor_(res.winners.map((w) => w.club)).forEach((r) => { try { sendAppreciation_(r, res, r.email); n++; rows.push([new Date(), 'Automatic (appreciation)', r.clubs.join(', '), r.role, r.name, r.email, 'Target achieved', 'SENT']); } catch (e) { rows.push([new Date(), 'Automatic (appreciation)', r.clubs.join(', '), r.role, r.name, r.email, '', 'FAILED: ' + (e.message || e)]); } });
  if (rows.length) log_(rows);
  return n;
}
function api_sendAppreciationTest(club) {
  const me = guard_(), S = stats_(), sm = S.per[club].sems[0];
  sendAppreciation_({ role: 'Faculty', name: 'Coordinator', clubs: [club] }, { label: 'Odd semester ' + S.ayLabel + ' (test)', winners: [{ club, n: sm.n, wk: sm.wk }] }, me);
  return me;
}


// ---------------- venue clash emails ----------------
// Twice a day (after the dashboard's 5:47 AM and 12:47 PM refresh) look at the next CLASH_DAYS days. When two or more
// organisations list events at the same venue on the same day, email the faculty coordinators and club email IDs of all of
// them once (copy to the Admin's Corner admins). Online venues never clash. A clash is emailed again only if it changes.
const CLASH_DAYS = 30, CLASH_HOURS = [7, 13];
function clashVenue_(v) { const n = String(v || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); return !n || /\b(online|zoom|google meet|gmeet|meet|teams|webinar|virtual|youtube|live stream)\b/.test(n) ? '' : n; }
function addDay_(d, n) { return Utilities.formatDate(new Date(Date.parse(d + 'T00:00:00Z') + n * 864e5), 'UTC', 'yyyy-MM-dd'); }
/** [{ key, venue, days: [..], evs: [{ i, d, e, t, c, v }] }] for the next CLASH_DAYS days. */
function clashes_() {
  const T = today_(), last = addDay_(T, CLASH_DAYS - 1), byDay = {};
  data_().events.forEach((e) => {
    const end = e.e && e.e > e.d ? (e.e < addDay_(e.d, 13) ? e.e : addDay_(e.d, 13)) : e.d;
    for (let d = e.d; d <= end; d = addDay_(d, 1)) { if (d < T || d > last) continue; (byDay[d] = byDay[d] || []).push(e); }
  });
  const found = {};
  Object.keys(byDay).sort().forEach((d) => {
    const g = {};
    byDay[d].forEach((e) => { const v = clashVenue_(e.v); if (v) (g[v] = g[v] || []).push(e); });
    Object.keys(g).forEach((v) => {
      const evs = g[v].filter((e, k, a) => a.findIndex((x) => (x.i || x.t + x.d) === (e.i || e.t + e.d)) === k);
      if (evs.length < 2) return;
      const clubs = {}; evs.forEach((e) => e.c.forEach((c) => { clubs[c] = 1; }));
      if (Object.keys(clubs).length < 2) return;  // one organisation's own events – not a clash between organisations
      const key = v + '|' + evs.map((e) => e.i || e.t).sort().join(',');
      (found[key] = found[key] || { key: key, venue: evs[0].v, days: [], evs: evs }).days.push(d);
    });
  });
  return Object.keys(found).map((k) => found[k]);
}
function clashState_() {
  const p = props_();
  return { on: ScriptApp.getProjectTriggers().some((t) => t.getHandlerFunction() === 'clashRun'), last: p.getProperty('CLASH_LAST') || '', upcoming: clashes_().length };
}
function api_setClashEmails(on) {
  const me = guard_(), has = clashState_().on;
  if (!!on !== has) {
    if (me !== owner_()) throw new Error('Only ' + owner_() + ' can switch clash emails on or off, so that they are sent from that account.');
    ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'clashRun').forEach((t) => ScriptApp.deleteTrigger(t));
    if (on) CLASH_HOURS.forEach((h) => ScriptApp.newTrigger('clashRun').timeBased().everyDays(1).atHour(h).nearMinute(15).inTimezone('Asia/Kolkata').create());
  }
  return clashState_();
}
/** Faculty coordinators + club email IDs of the given organisations (always both, whatever the monthly-email roles are). */
function clashRecipients_(clubs) {
  const set = {}; clubs.forEach((c) => { set[rn_(c)] = 1; });
  const out = [];
  readCoordinators_().filter((c) => set[c.club] && (c.role === 'Faculty' || c.role === 'Club')).forEach((c) => { if (out.indexOf(c.email) < 0) out.push(c.email); });
  return out;
}
function sendClash_(c, to, cc, test) {
  const clubs = []; c.evs.forEach((e) => e.c.forEach((x) => { if (clubs.indexOf(x) < 0) clubs.push(x); }));
  const when = fd_(c.days[0]) + (c.days.length > 1 ? ' (and ' + (c.days.length - 1) + ' more day' + (c.days.length > 2 ? 's' : '') + ')' : '');
  const dates = (e) => fd_(e.d) + (e.e && e.e > e.d ? ' – ' + fd_(e.e) : '');
  const rowsHtml = c.evs.map((e) => '<tr><td style="padding:10px 12px;border-bottom:1px solid #eef2f7;vertical-align:top"><b>' + h_(e.c.join(', ')) + '</b></td><td style="padding:10px 12px;border-bottom:1px solid #eef2f7">' + h_(e.t) + '<div style="font-size:12px;color:#64748b">' + h_(dates(e)) + '</div></td></tr>').join('');
  const listTxt = c.evs.map((e) => '- ' + e.c.join(', ') + ': ' + e.t + ' (' + dates(e) + ')');
  const html = frame_({ eyebrow: 'Venue clash', title: h_(c.venue), sub: when + ' · Events @ RSET', accent: '#dc2626',
    rows: (test ? para_('<p style="margin:0;padding:10px 12px;background:#eef2ff;border-radius:10px;font-size:13px">Test copy – the real email goes to: ' + h_(to.join(', ') || 'no coordinators on record') + '</p>') : '')
      + para_('<p style="margin:0 0 12px">Dear Coordinators,</p><p style="margin:0">The following events of ' + h_(clubs.join(' and ')) + ' are listed at the <b>same venue, ' + h_(c.venue) + '</b>, on <b>' + h_(when) + '</b>.</p>')
      + '<tr><td style="padding:10px 26px"><table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #e2e8f0;border-radius:12px;border-collapse:separate;font-size:14px">' + rowsHtml + '</table></td></tr>'
      + para_('<p style="margin:0 0 10px">Please get in touch with each other (everyone concerned is copied on this email) and either agree on separate timings, or change the venue or date in RSMS so that Events @ RSET shows the correct details.</p><p style="margin:0;color:#64748b;font-size:13px">If you have already resolved this venue clash, please ignore this email.</p>') });
  const text = ['Dear Coordinators,', '', 'These events are listed at the same venue, ' + c.venue + ', on ' + when + ':', ''].concat(listTxt, ['', 'Please get in touch with each other and either agree on separate timings, or change the venue or date in RSMS so that Events @ RSET shows the correct details.', '', 'If you have already resolved this venue clash, please ignore this email.', '', props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF]);
  const opts = { to: test ? test : to.join(','), subject: (test ? '[Test] ' : '') + 'Venue clash – ' + c.venue + ', ' + fd_(c.days[0]) + ': ' + clubs.join(' and '), body: text.join('\n'), htmlBody: html, name: props_().getProperty('SENDER_NAME') || SENDER_NAME };
  if (!test && cc.length) opts.cc = cc.join(',');
  MailApp.sendEmail(opts);
  return clubs;
}
function clashRun() {
  const p = props_(), T = today_();
  CacheService.getScriptCache().remove('data');
  const sent = JSON.parse(p.getProperty('CLASH_SENT') || '{}');
  Object.keys(sent).forEach((k) => { if (sent[k].until < T) delete sent[k]; });
  const admins = allowed_(), rows = []; let n = 0;
  clashes_().forEach((c) => {
    if (sent[c.key]) return;
    const clubs = []; c.evs.forEach((e) => e.c.forEach((x) => { if (clubs.indexOf(x) < 0) clubs.push(x); }));
    const to = clashRecipients_(clubs);
    const cc = admins.filter((a) => to.indexOf(a) < 0);
    if (!to.length) { rows.push([new Date(), 'Automatic (clash)', clubs.join(', '), '', '', '', 'Venue clash – ' + c.venue + ', ' + fd_(c.days[0]), 'NOT SENT: no coordinators on record']); if (cc.length) { try { sendClash_(c, [], [], cc.join(',')); } catch (e) { } } sent[c.key] = { until: c.days[c.days.length - 1] }; return; }
    try { sendClash_(c, to, cc, ''); n++; sent[c.key] = { until: c.days[c.days.length - 1] };
      rows.push([new Date(), 'Automatic (clash)', clubs.join(', '), '', '', to.join(', '), 'Venue clash – ' + c.venue + ', ' + fd_(c.days[0]), 'SENT']); }
    catch (e) { rows.push([new Date(), 'Automatic (clash)', clubs.join(', '), '', '', to.join(', '), 'Venue clash – ' + c.venue, 'FAILED: ' + (e.message || e)]); }
  });
  p.setProperty('CLASH_SENT', JSON.stringify(sent));
  if (rows.length) log_(rows);
  if (n) p.setProperty('CLASH_LAST', Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, h:mm a') + ' – ' + n + ' clash email' + (n === 1 ? '' : 's'));
}
/** Test: the first upcoming clash, sent only to me (shows who would get it). */
function api_sendClashTest() {
  const me = guard_(), list = clashes_();
  if (!list.length) throw new Error('No venue clashes in the next ' + CLASH_DAYS + ' days – nothing to test with.');
  const c = list[0], clubs = []; c.evs.forEach((e) => e.c.forEach((x) => { if (clubs.indexOf(x) < 0) clubs.push(x); }));
  sendClash_(c, clashRecipients_(clubs), [], me);
  return me;
}

// ---------------- write your own email (section 3) ----------------
const CUSTOM_MAX_TO = 50;              // Google's limit of addresses on one email
const CUSTOM_MAX_BYTES = 7 * 1024 * 1024; // all attached files together
/** Plain text from the page -> safe HTML paragraphs (links become clickable). */
function textToHtml_(s) {
  return String(s || '').replace(/\r/g, '').split(/\n{2,}/).map((p) => p.trim()).filter(Boolean)
    .map((p) => '<p style="margin:0 0 12px">' + h_(p).replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" style="color:#4338ca">$1</a>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/\n/g, '<br>') + '</p>').join('');
}
function listJoin_(a) { return a.length <= 1 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1]; }
/** Fill {name} and {club} for one recipient. r: {name, clubs, role} or null (group email). */
function fillIn_(s, r) {
  const clubs = (r && r.clubs) || [];
  return String(s || '').replace(/\{name\}/gi, r ? (r.name || (r.role === 'Club' && clubs.length ? listJoin_(clubs) + ' Team' : 'Sir/Madam')) : 'All')
    .replace(/\{club\}/gi, clubs.length ? listJoin_(clubs) : 'your organisation');
}
/** m: {subject, body, greet, design, signoff, mode}; r: one recipient (each mode) or null (group). */
function customMail_(m, r) {
  const subject = fillIn_(m.subject, r).trim(), body = fillIn_(m.body, r);
  const greet = m.greet ? 'Dear ' + fillIn_('{name}', r) + ',' : '';
  const signoff = String(m.signoff || props_().getProperty('SIGNOFF') || DEFAULT_SIGNOFF);
  const inner = (greet ? '<p style="margin:0 0 12px">' + h_(greet) + '</p>' : '') + textToHtml_(body);
  let html;
  if (m.design) {
    html = frame_({ eyebrow: 'Office of Student Affairs', title: h_(subject), sub: 'Rajagiri School of Engineering &amp; Technology (Autonomous), Kochi', rows: para_(inner), signoff });
  } else {
    html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.6;color:#0f172a;max-width:640px">' + inner + '<p style="margin:12px 0 0">' + h_(signoff).replace(/\n/g, '<br>') + '</p></div>';
  }
  const text = [greet, greet ? '' : null, body.trim(), '', signoff].filter((x) => x != null).join('\n');
  return { subject, html, text };
}
function customCheck_(m) {
  if (!m || !String(m.subject || '').trim()) throw new Error('Please write a subject.');
  if (!String(m.body || '').trim()) throw new Error('Please write the message.');
}
function customFiles_(files) {
  let size = 0;
  return (files || []).map((f) => { const bytes = Utilities.base64Decode(f.b64); size += bytes.length; if (size > CUSTOM_MAX_BYTES) throw new Error('Attached files are too large together (limit 7 MB).'); return Utilities.newBlob(bytes, f.type || 'application/octet-stream', f.name || 'file'); });
}
function cleanList_(a) { return [...new Set((a || []).map((e) => String(e || '').trim().toLowerCase()).filter(MAIL_OK_))]; }
/** Preview for the page: one recipient (or the group email). */
function api_previewCustom(m, r) {
  guard_(); customCheck_(m);
  const x = customMail_(m, m.mode === 'group' ? null : r);
  return { subject: x.subject, html: x.html };
}
/** Test copy to me only. */
function api_sendCustomTest(m, r, files) {
  const me = guard_(); customCheck_(m);
  const x = customMail_(m, m.mode === 'group' ? null : r);
  const opts = { to: me, subject: '[Test] ' + x.subject, body: x.text, htmlBody: x.html, name: props_().getProperty('SENDER_NAME') || SENDER_NAME, attachments: customFiles_(files) };
  if (m.reports && m.mode !== 'group' && r && r.clubs) { const S = stats_(); opts.attachments = opts.attachments.concat(r.clubs.filter((c) => S.per[c]).map((c) => reportPdf_(S, c))); }
  MailApp.sendEmail(opts);
  log_([[new Date(), me, ((r && r.clubs) || []).join(', '), 'Test', '', me, x.subject, 'TEST (own email)']]);
  return me;
}
/** Send. Group mode: one email, everyone in To (max 50). Each mode: items is a small batch – the page calls repeatedly. */
function api_sendCustom(m, items, files, runId) {
  const me = guard_(); customCheck_(m);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const blobs = customFiles_(files), cache = CacheService.getScriptCache(), cc = cleanList_(m.cc), out = [], logRows = [];
    const sender = props_().getProperty('SENDER_NAME') || SENDER_NAME;
    if (m.mode === 'group') {
      const to = cleanList_(items.map((i) => i.email));
      if (!to.length) throw new Error('Choose at least one email ID.');
      if (to.length + cc.length > CUSTOM_MAX_TO) throw new Error('One email can go to at most ' + CUSTOM_MAX_TO + ' addresses. Choose "A separate email to each person" instead.');
      const key = 'csent:' + runId + ':group';
      if (!cache.get(key)) {
        const x = customMail_(m, null);
        const opts = { to: to.join(','), subject: x.subject, body: x.text, htmlBody: x.html, name: sender, attachments: blobs };
        if (cc.length) opts.cc = cc.join(',');
        MailApp.sendEmail(opts); cache.put(key, '1', 21600);
        logRows.push([new Date(), me, '—', 'Own email (one to all)', '', to.concat(cc).join(', '), x.subject, 'SENT']);
      }
      to.forEach((e) => out.push({ email: e, ok: true }));
    } else {
      const S = m.reports ? stats_() : null;
      items.forEach((r) => {
        const email = String(r.email || '').trim().toLowerCase();
        if (!MAIL_OK_(email)) { out.push({ email, ok: false, error: 'Not a valid email ID' }); return; }
        const key = 'csent:' + runId + ':' + email;
        if (cache.get(key)) { out.push({ email, ok: true, skipped: true }); return; }
        try {
          const x = customMail_(m, r);
          const opts = { to: email, subject: x.subject, body: x.text, htmlBody: x.html, name: sender, attachments: blobs.slice() };
          if (cc.length) opts.cc = cc.join(',');
          if (S && r.clubs) opts.attachments = opts.attachments.concat(r.clubs.filter((c) => S.per[c]).map((c) => reportPdf_(S, c)));
          MailApp.sendEmail(opts); cache.put(key, '1', 21600);
          out.push({ email, ok: true });
          logRows.push([new Date(), me, (r.clubs || []).join(', '), 'Own email', r.name || '', email, x.subject, 'SENT']);
        } catch (e) {
          out.push({ email, ok: false, error: String(e.message || e) });
          logRows.push([new Date(), me, (r.clubs || []).join(', '), 'Own email', r.name || '', email, '', 'FAILED: ' + (e.message || e)]);
        }
      });
    }
    if (logRows.length) log_(logRows);
    return out;
  } finally { lock.releaseLock(); }
}
