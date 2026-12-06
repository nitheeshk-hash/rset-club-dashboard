/* RSET club report PDF – shared by the dashboard (browser) and the Club Mailer (Google Apps Script),
   so the PDF a club receives by email is exactly the one the dashboard downloads.
   Needs jsPDF 2.5.1 + jspdf-autotable 3.8.2 loaded first. No DOM access in here. */
(function (root) {
  'use strict';
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const AY_MONTHS = ['Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'];
  const ayOf = (d) => { const y = +d.slice(0, 4), m = +d.slice(5, 7); return m >= 7 ? y : y - 1; };
  const semOf = (d) => { const m = +d.slice(5, 7); return m >= 7 && m <= 11 ? 'odd' : 'even'; };
  const ayLabel = (y) => `${y}-${String(y + 1).slice(2)}`;
  const fmtDate = (d) => `${d.slice(8, 10)} ${MONTHS[+d.slice(5, 7) - 1]} ${d.slice(0, 4)}`;
  const fmtN = (n) => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  const DEFAULT_TARGETS = { events: 15, weekend: 4 };
  /** Impact points by event level: bigger events count for more. */
  const LEVEL_POINTS = { 'Department': 1, 'College': 1, 'Inter-College': 2, 'University': 2, 'State': 3, 'National': 4, 'Inter-National': 5, 'International': 5 };
  const impactOf = (e) => LEVEL_POINTS[(e.level || '').trim()] || 1;
  const dayMs = 86400000;
  // Broad categories for the event types used on the RSET website (a type not listed here goes to "Other").
  const TYPE_GROUPS = [
    ['Talks & Lectures', ['Talk', 'Lectures', 'Seminars', 'Conferences']],
    ['Workshops & Training', ['Workshops', 'Training Programme', 'Faculty Development Programme']],
    ['Competitions & Projects', ['Hackathon', 'Project']],
    ['Academic', ['Curricular', 'Co Curricular', 'Orientation', 'Examination']],
    ['Entrepreneurship & Career', ['Entrepreneurship and Skill Development', 'Placement', 'MOU']],
    ['Club & Cultural Activities', ['Club Activity', 'Extra Curricular']],
    ['Social Service', ['Social Work']],
    ['Awards & Recognition', ['Awards/Scholarships']],
    ['Other', ['Others', 'Not stated']],
  ];
  const GROUP_OF = {}; TYPE_GROUPS.forEach(([g, ts]) => ts.forEach((t) => { GROUP_OF[t.toLowerCase()] = g; }));
  const typeOf = (e) => (e.type || '').trim() || 'Not stated';
  const typeGroup = (t) => GROUP_OF[String(t || 'Not stated').trim().toLowerCase()] || 'Other';
  /** Event-type filter value: '' (all), 'g:<category>' or an exact event type. */
  const typeMatch = (e, f) => !f || (f.slice(0, 2) === 'g:' ? typeGroup(typeOf(e)) === f.slice(2) : typeOf(e) === f);
  const typeLabel = (f) => (!f ? 'All event types' : f.slice(0, 2) === 'g:' ? f.slice(2) + ' (category)' : f);
  const toUTC = (d) => Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10));
  /** True when any day of the event (start to end, up to 14 days) is a Saturday or Sunday. */
  const isWeekend = (e) => { const s = toUTC(e.date), t = e.end && e.end > e.date ? Math.min(toUTC(e.end), s + 13 * dayMs) : s; for (let x = s; x <= t; x += dayMs) { const w = new Date(x).getUTCDay(); if (w === 0 || w === 6) return true; } return false; };
  const semRange = (ay, sem) => (sem === 'odd' ? [`${ay}-07-01`, `${ay}-11-30`] : [`${ay}-12-01`, `${ay + 1}-06-30`]);
  /** met / ontrack / behind / missed / upcoming, comparing with a straight-line share of the target for the time elapsed. */
  function targetStatus(n, target, a, b, today) {
    if (n >= target) return 'met';
    if (today < a) return 'upcoming';
    if (today > b) return 'missed';
    const frac = (toUTC(today) - toUTC(a) + dayMs) / (toUTC(b) - toUTC(a) + dayMs);
    return n >= Math.floor(target * frac) ? 'ontrack' : 'behind';
  }
  const STATUS_TEXT = { met: 'Target met', ontrack: 'On track', behind: 'Behind', missed: 'Not met', upcoming: 'Not started' };
  const STATUS_COLOR = { met: '#059669', ontrack: '#0e7490', behind: '#b45309', missed: '#dc2626', upcoming: '#64748b' };
  /** Target progress of one club for one semester (held events only; scheduled ones listed separately). */
  function semProgress(events, club, ay, sem, today, targets) {
    const [a, b] = semRange(ay, sem);
    const mine = events.filter((e) => e.clubs.includes(club) && e.date >= a && e.date <= b);
    const held = mine.filter((e) => e.date <= today), sched = mine.length - held.length;
    const n = held.length, wk = held.filter(isWeekend).length;
    return { sem, a, b, n, sched, wk, wkSched: mine.filter((e) => e.date > today && isWeekend(e)).length,
      st: targetStatus(n, targets.events, a, b, today), wst: targetStatus(wk, targets.weekend, a, b, today) };
  }
  const initials = (n) => { const w = n.replace(/\(.*?\)/g, '').split(/[\s&\-]+/).filter((x) => /[A-Za-z0-9]/.test(x)); if (w.length === 1 || /^[A-Z0-9-]{2,5}$/.test(w[0])) return w[0].replace(/[^A-Za-z0-9]/g, '').slice(0, 3).toUpperCase(); return (w[0][0] + w[1][0]).toUpperCase(); };

  /** Works out every number in the club report. events: [{date, end, title, type, level, venue, clubs}] */
  function clubData(o) {
    const { club, ay, today, dataStart } = o;
    // reports cover events held up to today only (scheduled ones are left out so every report and email agrees)
    const events = o.events.filter((e) => e.date <= today).map((e) => (e.ay != null ? e : Object.assign({}, e, { ay: ayOf(e.date), sem: semOf(e.date) })));
    const curAY = ayOf(today);
    const lastAY = Math.max(curAY, ...events.map((e) => e.ay));
    const AYS = []; for (let y = ayOf(dataStart); y <= lastAY; y++) AYS.push(y);
    const a = `${ay}-07-01`, b = `${ay + 1}-06-30`;
    const ongoing = today >= a && today <= b;
    const all = events.filter((e) => e.clubs.includes(club));
    const evs = all.filter((e) => e.ay === ay).sort((x, y) => x.date.localeCompare(y.date));
    const held = evs.filter((e) => e.date <= today), sched = evs.filter((e) => e.date > today);
    const odd = evs.filter((e) => e.sem === 'odd').length, even = evs.length - odd;
    const cut = ongoing ? (+today.slice(0, 4) - 1) + today.slice(4) : null;
    const hasPrev = AYS.includes(ay - 1) && `${ay - 1}-07-01` >= dataStart;
    const prevN = hasPrev ? all.filter((e) => e.ay === ay - 1 && (!cut || e.date <= cut)).length : null;
    const diff = prevN == null ? null : (ongoing ? held.length : evs.length) - prevN;
    const yearAll = events.filter((e) => e.ay === ay && (!ongoing || e.date <= today));
    const avg = o.nClubs ? yearAll.reduce((t, e) => t + e.clubs.length, 0) / o.nClubs : 0;
    const mc = AY_MONTHS.map(() => ({ h: 0, s: 0 })); evs.forEach((e) => { mc[(+e.date.slice(5, 7) + 5) % 12][e.date <= today ? 'h' : 's']++; });
    const tally = (key) => { const m = new Map(); evs.forEach((e) => { const k = e[key] || 'Not stated'; m.set(k, (m.get(k) || 0) + 1); }); return [...m.entries()].sort((x, y) => y[1] - x[1]); };
    const cmpTxt = diff == null ? 'no earlier year on record' : (diff === 0 ? 'same as ' : `${Math.abs(diff)} ${diff > 0 ? 'more' : 'fewer'} than `) + ayLabel(ay - 1) + (cut ? ' at the same point' : '');
    return { kind: 'club', club, ay, a, b, ongoing, evs, held, sched, odd, even, cut, prevN, diff, cmpTxt, avg, mc, months: AY_MONTHS,
      hist: AYS.map((y) => ({ y, n: all.filter((e) => e.ay === y).length })), firstAY: AYS[0], label: ayLabel(ay), co: o.coord || null,
      types: tally('type'), levels: tally('level'), today, nClubs: o.nClubs, category: o.category || 'Other',
      impact: evs.reduce((t, e) => t + impactOf(e), 0),
      targets: Object.assign({}, DEFAULT_TARGETS, o.targets || {}),
      sems: ['odd', 'even'].map((sem) => semProgress(events, club, ay, sem, today, Object.assign({}, DEFAULT_TARGETS, o.targets || {}))) };
  }

  /** Shared page kit: fonts, colours, header, sections, KPI boxes, tables, logos, footer. */
  function kit(o, today) {
    const doc = new o.jsPDF({ unit: 'mm', format: 'a4', compress: true });
    [['Inter-Regular.ttf', 'Inter', 'normal', 0], ['Inter-Bold.ttf', 'Inter', 'bold', 2], ['Inter-SemiBold.ttf', 'InterSB', 'normal', 1]].forEach(([f, n, st, i]) => { doc.addFileToVFS(f, o.fonts[i]); doc.addFont(f, n, st); });
    const PW = 210, PH = 297, M = 14, CW = PW - 2 * M, BOTTOM = PH - 16;
    const C = { ink: '#0f172a', mut: '#64748b', line: '#e2e8f0', soft: '#f8fafc', acc: '#4f46e5', odd: '#4f46e5', even: '#0ea5a4', up: '#059669', dn: '#dc2626', maroon: '#7b1e24' };
    const font = (w, size, color) => { if (w === 'b') doc.setFont('Inter', 'bold'); else if (w === 's') doc.setFont('InterSB', 'normal'); else doc.setFont('Inter', 'normal'); doc.setFontSize(size); doc.setTextColor(color || C.ink); };
    const fit = (im, w, h) => { const k = Math.min(w / im.w, h / im.h); return [im.w * k, im.h * k]; };
    const dark = new Set(o.darkLogos || []);
    function drawLogo(club, x, y, size) {
      const fs = [].concat((o.logoMap && o.logoMap[club]) || o.clubLogos || []).filter((f) => o.logos && o.logos[f]);
      if (!fs.length) {
        doc.setFillColor('#e0e7ff'); doc.roundedRect(x, y, size, size, size * 0.18, size * 0.18, 'F');
        font('b', Math.max(4.5, size * 1.25), '#3730a3'); doc.text(initials(club), x + size / 2, y + size / 2 + size * 0.17, { align: 'center' }); return;
      }
      const each = (size - (fs.length - 1) * 0.6) / fs.length;
      fs.forEach((f, i) => {
        const im = o.logos[f], [w, h] = fit(im, size, each), yy = y + i * (each + 0.6) + (each - h) / 2, xx = x + (size - w) / 2;
        if (dark.has(f)) { doc.setFillColor('#0b2a4a'); doc.roundedRect(xx - 0.6, yy - 0.6, w + 1.2, h + 1.2, 0.8, 0.8, 'F'); }
        doc.addImage(im.data, 'PNG', xx, yy, w, h, f, 'FAST');
      });
    }
    const P = { y: 0 };
    const space = (need) => { if (P.y + need > BOTTOM) { doc.addPage(); P.y = 18; } };
    function section(t, need) { space((need || 0) + 10); doc.setFillColor(C.acc); doc.rect(M, P.y - 3.6, 1.1, 4.6, 'F'); font('b', 11, C.ink); doc.text(t, M + 3.4, P.y); P.y += 5; }
    function kpis(items, h) {
      const n = items.length, gap = 3, w = (CW - gap * (n - 1)) / n; space(h + 2); const y = P.y;
      items.forEach(([lab, val, sub, subColor], i) => {
        const x = M + i * (w + gap);
        doc.setFillColor(C.soft); doc.setDrawColor(C.line); doc.roundedRect(x, y, w, h, 2, 2, 'FD');
        font('s', 6.4, C.mut); doc.text(doc.splitTextToSize(lab.toUpperCase(), w - 6)[0], x + 3, y + 5.2, { charSpace: 0.15 });
        let vs = 17; font('b', vs, C.ink); while (doc.getTextWidth(String(val)) > w - 6 && vs > 9) { vs -= 1; font('b', vs, C.ink); }
        doc.text(String(val), x + 3, y + 13.2);
        if (sub) { font('n', 6.8, subColor || C.mut); doc.text(doc.splitTextToSize(sub, w - 6).slice(0, 2), x + 3, y + 17.6); }
      });
      P.y = y + h + 4;
    }
    const tableBase = (extra) => Object.assign({
      theme: 'plain', margin: { left: M, right: M, top: 16, bottom: 18 },
      styles: { font: 'Inter', fontSize: 8, textColor: C.ink, cellPadding: { top: 1.7, bottom: 1.7, left: 2, right: 2 }, overflow: 'linebreak', valign: 'middle' },
      headStyles: { font: 'InterSB', fontSize: 6.8, textColor: C.mut, fillColor: '#f1f5f9' },
      didDrawCell: (h) => { if (h.section === 'body') { doc.setDrawColor(C.line); doc.setLineWidth(0.15); doc.line(h.cell.x, h.cell.y + h.cell.height, h.cell.x + h.cell.width, h.cell.y + h.cell.height); } },
    }, extra);
    function header(meta) {
      if (o.rset) { const [w, h] = fit(o.rset, 40, 15); doc.addImage(o.rset.data, 'PNG', M, 11, w, h, 'rset', 'FAST'); }
      font('n', 7.6, C.mut); meta.forEach((t, i) => doc.text(t, PW - M, 14 + i * 3.8, { align: 'right' }));
      doc.setDrawColor(C.maroon); doc.setLineWidth(0.7); doc.line(M, 29, PW - M, 29); doc.setLineWidth(0.2);
      P.y = 36;
    }
    function footer() {
      const n = doc.getNumberOfPages();
      for (let i = 1; i <= n; i++) {
        doc.setPage(i); doc.setDrawColor(C.line); doc.setLineWidth(0.2); doc.line(M, PH - 12, PW - M, PH - 12);
        font('n', 6.8, C.mut); doc.text('Rajagiri School of Engineering & Technology (Autonomous), Kochi · Based on events recorded on Events @ RSET', M, PH - 8);
        doc.text('Page ' + i + ' of ' + n, PW - M, PH - 8, { align: 'right' });
      }
    }
    /** A labelled progress bar: "Events 8 / 15" with a coloured fill. */
    function progress(x, y, w, label, n, target, st) {
      font('n', 7, C.mut); doc.text(label, x, y);
      font('b', 7.4, C.ink); doc.text(`${n} / ${target}`, x + w, y, { align: 'right' });
      doc.setFillColor('#e2e8f0'); doc.roundedRect(x, y + 1.4, w, 2.2, 1.1, 1.1, 'F');
      const fw = Math.max(0, Math.min(1, n / target)) * w; if (fw > 0.5) { doc.setFillColor(STATUS_COLOR[st] || C.acc); doc.roundedRect(x, y + 1.4, fw, 2.2, 1.1, 1.1, 'F'); }
    }
    return { doc, PW, PH, M, CW, BOTTOM, C, font, fit, drawLogo, P, space, section, kpis, tableBase, header, footer, progress };
  }

  /** Club report. o: { jsPDF, fonts: [regularB64, semiboldB64, boldB64], D (from clubData), logos: {file: {data, w, h}}, rset, clubLogos: [file], darkLogos: [file] } */
  function build(o) {
    const D = o.D, today = D.today;
    const K = kit(o, today), { doc, PW, M, CW, C, font, drawLogo, P, space, section, kpis, tableBase, progress } = K;
    let y;

    K.header(['Club activity report · Academic year ' + D.label, fmtDate(D.a) + ' – ' + fmtDate(D.b) + (D.ongoing ? ' (in progress, figures up to ' + fmtDate(today) + ')' : ''), 'Generated ' + fmtDate(today) + ' · Source: Events @ RSET']);
    y = P.y;
    // club block
    doc.setDrawColor(C.line); doc.setFillColor('#ffffff'); doc.roundedRect(M, y, 26, 26, 3, 3, 'FD'); drawLogo(D.club, M + 2.5, y + 2.5, 21);
    const tx = M + 31, tw = CW - 31;
    font('s', 7, C.mut); doc.text(D.category.toUpperCase(), tx, y + 4.5, { charSpace: 0.5 });
    let ns = 20; font('b', ns); while (doc.getTextWidth(D.club) > tw && ns > 13) { ns -= 1; font('b', ns); }
    doc.text(D.club, tx, y + 12.5);
    font('n', 8.6, C.mut); doc.text('Event activity report for the academic year ' + D.label, tx, y + 18);
    let cy = y + 23.5;
    if (D.co) [['Faculty coordinators', D.co.faculty || []], ['Student coordinators', D.co.student || []]].forEach(([k, v]) => { if (!v.length) return; font('n', 7.6, C.mut); doc.text(k, tx, cy); font('s', 7.8, C.ink); const lines = doc.splitTextToSize(v.join(', '), tw - 34); doc.text(lines, tx + 33, cy); cy += 3.8 * lines.length; });
    P.y = Math.max(y + 31, cy + 3);
    kpis([
      [D.ongoing ? 'Events held so far' : 'Events in the year', D.ongoing ? D.held.length : D.evs.length, D.ongoing && D.sched.length ? D.sched.length + ' more scheduled' : ''],
      ['Odd semester', D.odd, 'Jul – Nov'], ['Even semester', D.even, 'Dec – Jun'],
      ['Compared with last year', D.diff == null ? '–' : (D.diff > 0 ? '+' : '') + D.diff, D.cmpTxt, D.diff > 0 ? C.up : D.diff < 0 ? C.dn : C.mut],
    ], 23);
    y = P.y;
    font('n', 7.4, C.mut); doc.text(`Impact score ${D.impact} points (events weighted by level: College / Department 1, Inter-College 2, State 3, National 4, International 5). Average across all ${D.nClubs} organisations in ${D.label}${D.ongoing ? ' so far' : ''}: ${D.avg.toFixed(1)} events each.`, M, y); P.y = y + 8;
    // semester targets
    section(`Semester targets (${D.targets.events} events and ${D.targets.weekend} weekend events per semester)`, 24);
    y = P.y + 1;
    D.sems.forEach((sp, i) => {
      const x = M + i * (CW / 2 + 2), w = CW / 2 - 4;
      doc.setFillColor(C.soft); doc.setDrawColor(C.line); doc.roundedRect(x, y, w, 21, 2, 2, 'FD');
      font('b', 8.2); doc.text(sp.sem === 'odd' ? 'Odd semester (Jul – Nov)' : 'Even semester (Dec – Jun)', x + 3, y + 5);
      font('s', 7, STATUS_COLOR[sp.st]); doc.text(STATUS_TEXT[sp.st] + (sp.sched ? ` · ${sp.sched} scheduled` : ''), x + w - 3, y + 5, { align: 'right' });
      progress(x + 3, y + 10, w / 2 - 6, 'Events', sp.n, D.targets.events, sp.st);
      progress(x + w / 2 + 2, y + 10, w / 2 - 5, 'Weekend events', sp.wk, D.targets.weekend, sp.wst);
      font('n', 6.4, C.mut); doc.text(sp.n >= D.targets.events ? 'Events target reached.' : `${D.targets.events - sp.n} more event${D.targets.events - sp.n === 1 ? '' : 's'} needed`, x + 3, y + 18.3);
      doc.text(sp.wk >= D.targets.weekend ? 'Weekend target reached.' : `${D.targets.weekend - sp.wk} more weekend event${D.targets.weekend - sp.wk === 1 ? '' : 's'} needed`, x + w / 2 + 2, y + 18.3);
    });
    P.y = y + 28;
    // month chart
    section('Events by month', 46);
    y = P.y;
    const ch = 36, base = y + ch - 6, mMax = Math.max(3, ...D.mc.map((m) => m.h + m.s)), bw = CW / 12;
    doc.setDrawColor(C.line); doc.line(M, base, PW - M, base);
    D.mc.forEach((m, i) => {
      const x = M + i * bw + bw * 0.22, w = bw * 0.56, hh = (m.h / mMax) * (ch - 12), hs = (m.s / mMax) * (ch - 12);
      if (hh) { doc.setFillColor(i < 5 ? C.odd : C.even); doc.roundedRect(x, base - hh, w, hh, 0.8, 0.8, 'F'); }
      if (hs) { doc.setDrawColor('#94a3b8'); doc.setLineDashPattern([0.8, 0.6], 0); doc.rect(x, base - hh - hs, w, hs); doc.setLineDashPattern([], 0); }
      if (m.h + m.s) { font('s', 7, C.ink); doc.text(String(m.h + m.s), x + w / 2, base - hh - hs - 1.3, { align: 'center' }); }
      font('n', 6.8, C.mut); doc.text(D.months[i], x + w / 2, base + 3.6, { align: 'center' });
    });
    y = base + 8;
    let lx = M;
    [[C.odd, 'Odd semester'], [C.even, 'Even semester']].forEach(([c, t]) => { doc.setFillColor(c); doc.roundedRect(lx, y - 2.3, 2.6, 2.6, 0.5, 0.5, 'F'); font('n', 7, C.mut); doc.text(t, lx + 3.6, y); lx += 4.5 + doc.getTextWidth(t) + 5; });
    if (D.sched.length) { doc.setDrawColor('#94a3b8'); doc.setLineDashPattern([0.6, 0.5], 0); doc.rect(lx, y - 2.3, 2.6, 2.6); doc.setLineDashPattern([], 0); font('n', 7, C.mut); doc.text('Scheduled', lx + 3.6, y); }
    y += 9; P.y = y;
    // three columns
    space(40); y = P.y;
    const colW = (CW - 10) / 3, top = y;
    [['Event types', D.types, 0], ['Event level', D.levels, 1]].forEach(([t, rows, i]) => {
      const x = M + i * (colW + 5); doc.setFillColor(C.acc); doc.rect(x, top - 3.6, 1.1, 4.6, 'F'); font('b', 10.5); doc.text(t, x + 3.4, top);
      doc.autoTable(tableBase({ startY: top + 3, margin: { left: x, right: PW - x - colW, top: 16, bottom: 18 }, tableWidth: colW, showHead: 'never', body: rows.length ? rows.map(([k, v]) => [k, String(v)]) : [['No events', '']], columnStyles: { 1: { halign: 'right', font: 'Inter', fontStyle: 'bold', cellWidth: 12 } } }));
    });
    const t1 = doc.lastAutoTable.finalY;
    const hx = M + 2 * (colW + 5); doc.setFillColor(C.acc); doc.rect(hx, top - 3.6, 1.1, 4.6, 'F'); font('b', 10.5); doc.text('Year by year', hx + 3.4, top);
    const hMax = Math.max(1, ...D.hist.map((h) => h.n));
    D.hist.forEach((h, i) => { const yy = top + 7 + i * 5.6; font('n', 7.4, C.mut); doc.text(ayLabel(h.y), hx, yy); const w = Math.max(1, (h.n / hMax) * (colW - 30)); doc.setFillColor(h.y === D.ay ? C.acc : '#c7d2fe'); doc.roundedRect(hx + 15, yy - 2.6, w, 3, 0.8, 0.8, 'F'); font('b', 7.6); doc.text(String(h.n), hx + 17 + w, yy); });
    font('n', 6.6, C.mut); doc.text('Records available from ' + ayLabel(D.firstAY) + '.', hx, top + 9 + D.hist.length * 5.6);
    P.y = Math.max(t1 || top, top + 12 + D.hist.length * 5.6) + 10;
    // event list
    section('Event list (' + D.evs.length + ')', 20);
    y = P.y;
    if (!D.evs.length) { font('n', 8.5, C.mut); doc.text('No events recorded for this academic year.', M, y); }
    else {
      const hasVenue = D.evs.some((e) => e.venue);
      doc.autoTable(tableBase({
        startY: y, head: [['Date', 'Event', 'Type', 'Level'].concat(hasVenue ? ['Venue'] : [])],
        body: D.evs.map((e) => [fmtDate(e.date) + (e.end && e.end !== e.date ? '\n– ' + fmtDate(e.end) : ''), e.title + (e.date > today ? ' (scheduled)' : '') + (e.clubs.length > 1 ? '\nWith ' + e.clubs.filter((x) => x !== D.club).join(', ') : ''), e.type || '', e.level || ''].concat(hasVenue ? [e.venue || ''] : [])),
        columnStyles: { 0: { cellWidth: 24, textColor: C.acc, font: 'InterSB' }, 2: { cellWidth: 30 }, 3: { cellWidth: 22 }, 4: { cellWidth: 36 } },
        didParseCell: (h) => { if (h.section === 'body' && D.evs[h.row.index].date > today) h.cell.styles.textColor = h.column.index === 0 ? '#94a3b8' : C.mut; },
      }));
    }
    K.footer();
    doc.setProperties({ title: `RSET-${D.club.replace(/[^A-Za-z0-9]+/g, '-')}-${D.label}-report`, subject: D.club + ' – ' + D.label, creator: 'RSET Event Analytics' });
    return doc;
  }


  const CAT_ORDER = ['Clubs & Cells', 'Professional Bodies', 'Student Support Resources', 'Branch Associations', 'Other'];

  /** Every number in the consolidated report (same rules as the dashboard).
      o: { events, clubs, cats, ay ('all' or year), sem ('all'|'odd'|'even'), cat, etype, cmp, thr, today, dataStart, updated, targets } */
  function allData(o) {
    const today = o.today, cats = o.cats || {}, sem = o.sem || 'all', thr = o.thr == null ? 2 : o.thr, cat = o.cat || '', etype = o.etype || '';
    const targets = Object.assign({}, DEFAULT_TARGETS, o.targets || {});
    const base = o.events.filter((e) => e.date <= today).map((e) => (e.ay != null ? e : Object.assign({}, e, { ay: ayOf(e.date), sem: semOf(e.date) })));
    const CLUBS = cat ? o.clubs.filter((c) => (cats[c] || 'Other') === cat) : o.clubs.slice();
    const set = new Set(CLUBS);
    const EVENTS = base.filter((e) => typeMatch(e, etype)).filter((e) => e.clubs.some((c) => set.has(c)))
      .map((e) => (cat ? Object.assign({}, e, { clubs: e.clubs.filter((c) => set.has(c)) }) : e));
    const curAY = ayOf(today), AYS = []; for (let y = ayOf(o.dataStart); y <= Math.max(curAY, ...base.map((e) => e.ay)); y++) AYS.push(y);
    const ay = o.ay === 'all' ? 'all' : (o.ay == null ? curAY : +o.ay);
    const rangeOf = (y, s2) => (y === 'all' ? [`${AYS[0]}-07-01`, `${AYS[AYS.length - 1] + 1}-06-30`] : s2 === 'odd' ? semRange(y, 'odd') : s2 === 'even' ? semRange(y, 'even') : [`${y}-07-01`, `${y + 1}-06-30`]);
    const inP = (e, y, s2) => (y === 'all' || e.ay === y) && (s2 === 'all' || e.sem === s2);
    function stats(y, s2, cut) {
      const evs = EVENTS.filter((e) => inP(e, y, s2) && (!cut || e.date <= cut));
      const per = new Map(CLUBS.map((c) => [c, { club: c, n: 0, odd: 0, even: 0 }]));
      evs.forEach((e) => e.clubs.forEach((c) => { const r = per.get(c); if (r) { r.n++; r[e.sem]++; } }));
      const rows = [...per.values()];
      const top = rows.slice().sort((a2, b2) => b2.n - a2.n || a2.club.localeCompare(b2.club))[0];
      return { evs, rows, per, events: evs.length, active: rows.filter((r) => r.n).length, avg: rows.length ? rows.reduce((t, r) => t + r.n, 0) / rows.length : 0, top };
    }
    const [a, b] = rangeOf(ay, sem);
    const ongoing = today >= a && today <= b;
    const cut = ongoing ? (+today.slice(0, 4) - 1) + today.slice(4) : null;
    const can = o.cmp !== false && ay !== 'all' && AYS.includes(ay - 1) && rangeOf(ay - 1, sem)[0] >= o.dataStart;
    const cur = stats(ay, sem), prev = can ? stats(ay - 1, sem, cut) : null;
    const rows = cur.rows.slice().sort((x, y2) => y2.n - x.n || x.club.localeCompare(y2.club));
    const low = rows.filter((r) => r.n <= thr);
    const catList = [...new Set(CLUBS.map((c) => cats[c] || 'Other'))].sort((x, y2) => CAT_ORDER.indexOf(x) - CAT_ORDER.indexOf(y2));
    const catRows = catList.map((k) => { const cs = rows.filter((r) => (cats[r.club] || 'Other') === k); const ev = cur.evs.filter((e) => e.clubs.some((c) => (cats[c] || 'Other') === k)).length; return { k, bodies: cs.length, active: cs.filter((r) => r.n).length, ev, share: cur.events ? Math.round(ev / cur.events * 100) : 0 }; });
    const odd = cur.evs.filter((e) => e.sem === 'odd').length, even = cur.evs.length - odd;
    const period = (ay === 'all' ? `${ayLabel(AYS[0])} to ${ayLabel(AYS[AYS.length - 1])}` : ayLabel(ay)) + (sem === 'odd' ? ' · odd semester' : sem === 'even' ? ' · even semester' : '');
    const d = prev ? cur.events - prev.events : null;
    const ledeText = 'In ' + period + (cat ? ` (${cat.toLowerCase()})` : '') + (etype ? `, counting only "${typeLabel(etype)}" events,` : '') + ` clubs ran ${fmtN(cur.events)} events. `
      + (cur.top && cur.top.n ? `${cur.top.club} leads with ${cur.top.n}. ` : '')
      + (prev ? `That is ${d === 0 ? 'level with' : Math.abs(d) + ' ' + (d > 0 ? 'more' : 'fewer') + ' than'} ${ayLabel(ay - 1)}${cut ? ' at the same point' : ''}. ` : '')
      + `${low.length} of ${CLUBS.length} organisations need attention.`;
    const cmpNote = prev ? (cut ? `Compared with ${ayLabel(ay - 1)} up to the same date (${fmtDate(cut)}).` : `Compared with ${ayLabel(ay - 1)}.`) : '';
    const lastOf = {}; EVENTS.forEach((e) => { if (e.date <= today) e.clubs.forEach((c) => { if (!lastOf[c] || e.date > lastOf[c]) lastOf[c] = e.date; }); });
    // targets for the period (a semester, or a full year = both semesters)
    let tgt = null;
    if (ay !== 'all') {
      const mult = sem === 'all' ? 2 : 1, tE = targets.events * mult, tW = targets.weekend * mult;
      const held = cur.evs.filter((e) => e.date <= today);
      const per = {}; CLUBS.forEach((c) => { per[c] = { n: 0, wk: 0 }; });
      held.forEach((e) => { const w = isWeekend(e); e.clubs.forEach((c) => { if (per[c]) { per[c].n++; if (w) per[c].wk++; } }); });
      Object.keys(per).forEach((c) => { per[c].st = targetStatus(per[c].n, tE, a, b, today); per[c].wst = targetStatus(per[c].wk, tW, a, b, today); });
      const count = (k) => Object.values(per).filter((p) => p.st === k).length;
      tgt = { events: tE, weekend: tW, per, met: count('met'), ontrack: count('ontrack'), behind: count('behind') + count('missed'), wkMet: Object.values(per).filter((p) => p.wk >= tW).length, perSem: targets };
    }
    // chart data (events held in the period)
    const pe = cur.evs;
    const dayOf = (d) => new Date(toUTC(d)).getUTCDay();
    const spanDays = (e) => { const out = [], s0 = toUTC(e.date), t = e.end && e.end > e.date ? Math.min(toUTC(e.end), s0 + 13 * dayMs) : s0; for (let x = s0; x <= t; x += dayMs) out.push(new Date(x).getUTCDay()); return out; };
    const dow = [0, 0, 0, 0, 0, 0, 0]; pe.forEach((e) => { dow[dayOf(e.date)]++; });
    const months = []; if (ay !== 'all') { AY_MONTHS.forEach((m, i) => { const mm = ((i + 6) % 12) + 1, yy = mm >= 7 ? ay : ay + 1; const sm = mm >= 7 && mm <= 11 ? 'odd' : 'even'; if (sem === 'all' || sem === sm) months.push({ label: m, sem: sm, n: pe.filter((e) => +e.date.slice(5, 7) === mm && +e.date.slice(0, 4) === yy).length }); }); }
    const typeMap = {}; pe.forEach((e) => { const k = e.type || 'Not stated'; typeMap[k] = (typeMap[k] || 0) + 1; });
    const types = Object.keys(typeMap).map((k) => [k, typeMap[k]]).sort((x, y2) => y2[1] - x[1]);
    const grpMap = {}; pe.forEach((e) => { const k = typeGroup(typeOf(e)); grpMap[k] = (grpMap[k] || 0) + 1; });
    const groups = Object.keys(grpMap).map((k) => [k, grpMap[k]]).sort((x, y2) => y2[1] - x[1]);
    const la = {}; CLUBS.forEach((c) => { la[c] = { club: c, lead: 0, assoc: 0, sat: 0, sun: 0, wk: 0 }; });
    let wkTotal = 0, satT = 0, sunT = 0;
    pe.forEach((e) => {
      const days = spanDays(e), hasSat = days.includes(6), hasSun = days.includes(0);
      if (hasSat || hasSun) { wkTotal++; if (hasSat) satT++; if (hasSun) sunT++; }
      e.clubs.forEach((c) => { const r = la[c]; if (!r) return; r.imp = (r.imp || 0) + impactOf(e); r.byLvl = r.byLvl || {}; const lv = impactOf(e); r.byLvl[lv] = (r.byLvl[lv] || 0) + lv; if ((e.lead || []).includes(c)) r.lead++; else r.assoc++; if (hasSat || hasSun) { r.wk++; if (hasSat) r.sat++; if (hasSun) r.sun++; } });
    });
    const laRows = Object.values(la).filter((r) => r.lead + r.assoc).sort((x, y2) => (y2.lead + y2.assoc) - (x.lead + x.assoc) || x.club.localeCompare(y2.club));
    const wkRows = Object.values(la).filter((r) => r.wk).sort((x, y2) => y2.wk - x.wk || x.club.localeCompare(y2.club));
    const impRows = Object.values(la).filter((r) => r.imp).sort((x, y2) => y2.imp - x.imp || x.club.localeCompare(y2.club));
    const charts = { impRows, dow, months, types, groups, laRows, wkRows, wk: { total: wkTotal, sat: satT, sun: sunT, bodies: wkRows.length }, fri: dow[5] };
    return { kind: 'all', charts, ay, sem, a, b, ongoing, cut, cur, prev, rows, low, catRows, odd, even, evs: cur.evs.slice().sort((x, y2) => x.date.localeCompare(y2.date)),
      ledeText, cmpNote, period, filters: [cat ? 'Organisation type: ' + cat : 'All organisation types', etype ? 'Event type: ' + typeLabel(etype) : 'All event types'].join(' · '),
      pv: (c) => (prev ? (prev.per.get(c) || { n: 0 }).n : null), thr, nClubs: CLUBS.length, cats, lastOf, today, dataStart: o.dataStart, updated: o.updated || '—', tgt };
  }

  /** Consolidated report. o: { jsPDF, fonts, D (from allData), logos: {file: img}, logoMap: {club: [file]}, rset, darkLogos, coord: {club: {faculty, student}} } */
  function buildAll(o) {
    const D = o.D, today = D.today;
    const K = kit(o, today), { doc, PW, M, CW, C, font, drawLogo, P, space, section, kpis, tableBase } = K;
    const coord = o.coord || {};
    const logoCol = (idx, sub) => ({
      didParseCell: (h) => { if (h.section === 'body' && h.column.index === idx) { h.cell.styles.cellPadding = { top: 1.7, bottom: 1.7, left: 8.5, right: 2 }; if (sub && sub(h.row.raw)) h.cell.text = [h.cell.text.join(' '), ' ']; } },
      didDrawCell: (h) => {
        if (h.section === 'body') { doc.setDrawColor(C.line); doc.setLineWidth(0.15); doc.line(h.cell.x, h.cell.y + h.cell.height, h.cell.x + h.cell.width, h.cell.y + h.cell.height); }
        if (h.section === 'body' && h.column.index === idx) {
          drawLogo(h.row.raw.__club, h.cell.x + 2, h.cell.y + (h.cell.height - 5) / 2, 5);
          const t = sub && sub(h.row.raw);
          if (t) { font('n', 6.2, C.mut); const max = h.cell.width - 10.5; let line = t; if (doc.getTextWidth(line) > max) { while (line.length > 1 && doc.getTextWidth(line + '…') > max) line = line.slice(0, -1); line = line.replace(/[\s,·]+$/, '') + '…'; } doc.text(line, h.cell.x + 8.5, h.cell.y + h.cell.height - 2.2); }
        }
      },
    });
    const coordSub = (raw) => { const co = coord[raw.__club]; if (!co) return ''; const p = []; if (co.faculty && co.faculty.length) p.push('Faculty: ' + co.faculty.join(', ')); if (co.student && co.student.length) p.push('Students: ' + co.student.join(', ')); return p.join(' · '); };
    const cur = D.cur, prev = D.prev;
    K.header(['Period: ' + fmtDate(D.a) + ' – ' + fmtDate(D.b) + (D.ongoing ? ' (in progress)' : ''), D.filters, 'Data updated: ' + D.updated, 'Report generated: ' + fmtDate(today)]);
    let y = P.y;
    font('b', 19); doc.text('Consolidated Event Report', M, y + 2); font('n', 9, C.mut); doc.text('Clubs, Associations & Professional Bodies · ' + D.period, M, y + 8); y += 15;
    P.y = y + 1;
    const d = prev ? cur.events - prev.events : null;
    kpis([
      ['Club events', fmtN(cur.events), prev ? `${d === 0 ? '±0' : (d > 0 ? '+' : '') + d} vs ${fmtN(prev.events)} last year` : 'events in the period', d > 0 ? C.up : d < 0 ? C.dn : C.mut],
      ['Active organisations', `${cur.active}/${D.nClubs}`, 'held at least one event'],
      ['Average per organisation', cur.avg.toFixed(1), 'events per organisation'],
      ['Most active', cur.top && cur.top.n ? cur.top.club : '–', cur.top && cur.top.n ? cur.top.n + ' events' : ''],
      ['Need attention', D.low.length, `organisations with ${D.thr} or fewer events`],
    ], 23);
    y = P.y; font('n', 7.4, C.mut);
    const semNote = (D.sem === 'all' && D.ay !== 'all' ? `Odd semester (Jul – Nov): ${D.odd} event${D.odd === 1 ? '' : 's'} · Even semester (Dec – Jun): ${D.even} event${D.even === 1 ? '' : 's'}. ` : '') + D.cmpNote;
    if (semNote.trim()) { const sl = doc.splitTextToSize(semNote, CW); doc.text(sl, M, y); y += sl.length * 3.6 + 5; }
    P.y = y;
    // targets summary
    if (D.tgt) {
      const T = D.tgt;
      section(`Targets: ${T.events} events and ${T.weekend} weekend events per organisation ${D.sem === 'all' ? 'this year (' + T.perSem.events + ' and ' + T.perSem.weekend + ' per semester)' : 'this semester'}`, 20);
      kpis([['Events target met', T.met, `of ${D.nClubs} organisations`, C.up], ['On track', T.ontrack, 'for the time elapsed', '#0e7490'], ['Behind target', T.behind, 'need more events', '#b45309'], ['Weekend target met', T.wkMet, `${T.weekend} or more weekend events`, C.up]], 21);
    }
    const CH = D.charts;
    // ---- chart helpers ----
    const legend = (items, x, y) => { items.forEach(([c, t]) => { doc.setFillColor(c); doc.roundedRect(x, y - 2.3, 2.6, 2.6, 0.5, 0.5, 'F'); font('n', 7, C.mut); doc.text(t, x + 3.6, y); x += 4.5 + doc.getTextWidth(t) + 5; }); };
    /** horizontal (optionally stacked) bars: rows [{label, segs: [[value, colour]], total}] */
    function hbars(rows, opts) {
      const labelW = opts.labelW || 52, rowH = opts.rowH || 5.6, x0 = M + labelW, w = CW - labelW - 14;
      const max = Math.max(1, ...rows.map((r) => r.total));
      if (rows.length * rowH < 200) space(rows.length * rowH + 4);  // keep a chart on one page
      rows.forEach((r) => {
        P.y += 0; const y = P.y; if (y + rowH > K.BOTTOM) { doc.addPage(); P.y = 20; }
        const yy = P.y;
        font('n', 7.4, C.ink); doc.text(doc.splitTextToSize(r.label, labelW - 3)[0], x0 - 2.5, yy + rowH / 2 + 1, { align: 'right' });
        let x = x0;
        r.segs.forEach(([v, c]) => { if (!v) return; const bw = v / max * w; doc.setFillColor(c); doc.rect(x, yy + 0.9, bw, rowH - 1.8, 'F'); if (bw > 6 && r.segs.length > 1) { font('b', 6.4, '#ffffff'); doc.text(String(v), x + bw / 2, yy + rowH / 2 + 1, { align: 'center' }); } x += bw; });
        font('b', 7.2, C.ink); doc.text(String(r.total) + (opts.suffix ? opts.suffix(r) : ''), x + 1.8, yy + rowH / 2 + 1);
        P.y = yy + rowH;
      });
      P.y += 3;
    }
    /** vertical bars: items [{label, n, color}] */
    function vbars(items, h) {
      space(h + 8); const y0 = P.y, base = y0 + h - 6, n = items.length, bw = CW / n, max = Math.max(1, ...items.map((i) => i.n));
      doc.setDrawColor(C.line); doc.setLineWidth(0.2); doc.line(M, base, M + CW, base);
      items.forEach((it, i) => {
        const x = M + i * bw + bw * 0.22, w = bw * 0.56, hh = (it.n / max) * (h - 14);
        if (hh > 0) { doc.setFillColor(it.color); doc.roundedRect(x, base - hh, w, hh, 0.8, 0.8, 'F'); }
        font('s', 7.2, C.ink); doc.text(String(it.n), x + w / 2, base - hh - 1.4, { align: 'center' });
        font('n', 7, C.mut); doc.text(it.label, x + w / 2, base + 3.8, { align: 'center' });
      });
      P.y = base + 8;
    }
    // ---- 1. events by month ----
    if (CH.months.length) {
      section('Events by month', 46);
      vbars(CH.months.map((m) => ({ label: m.label, n: m.n, color: m.sem === 'odd' ? C.odd : C.even })), 40);
      legend([[C.odd, 'Odd semester'], [C.even, 'Even semester']], M, P.y); P.y += 8;
    }
    // ---- 2. top 10 bodies: lead vs association ----
    const LEAD = '#4f46e5', ASSOC = '#06b6d4';
    section('Top 10 organisations by number of events (as lead and in association)', 64);
    space(10 * 5.8 + 8); legend([[LEAD, 'As lead organiser'], [ASSOC, 'In association']], M, P.y); P.y += 3;
    hbars(CH.laRows.slice(0, 10).map((r) => ({ label: r.club, segs: [[r.lead, LEAD], [r.assoc, ASSOC]], total: r.lead + r.assoc })), { labelW: 52, rowH: 5.8 });
    P.y += 4;
    // ---- impact ----
    const LV = { 1: '#c7d2fe', 2: '#818cf8', 3: '#4f46e5', 4: '#0e7490', 5: '#7b1e24' };
    space(10 * 5.8 + 22);
    section('Top 10 organisations by impact score', 10);
    legend([[LV[1], 'College / Dept (1)'], [LV[2], 'Inter-College (2)'], [LV[3], 'State (3)'], [LV[4], 'National (4)'], [LV[5], 'International (5)']], M, P.y); P.y += 3;
    hbars(CH.impRows.slice(0, 10).map((r) => ({ label: r.club, segs: [1, 2, 3, 4, 5].map((k) => [r.byLvl[k] || 0, LV[k]]), total: r.imp })), { labelW: 52, rowH: 5.8, suffix: () => ' pts' });
    P.y += 4;
    // ---- 3. events by type ----
    const tTot = CH.types.reduce((t, r) => t + r[1], 0) || 1;
    if (CH.groups && CH.groups.length) {
      section('Events by category', CH.groups.length * 5.2 + 8);
      hbars(CH.groups.map(([k, v]) => ({ label: k, segs: [[v, '#0e7490']], total: v })), { labelW: 62, rowH: 5.2, suffix: (r) => `  (${(r.total / tTot * 100).toFixed(1)}%)` });
      P.y += 4;
    }
    section('Events by event type', Math.min(CH.types.length, 16) * 5.2 + 8);
    hbars(CH.types.slice(0, 16).map(([k, v]) => ({ label: k, segs: [[v, '#6366f1']], total: v })), { labelW: 62, rowH: 5.2, suffix: (r) => `  (${(r.total / tTot * 100).toFixed(1)}%)` });
    P.y += 4;
    // ---- 4. day of week ----
    section(`Events by day of the week · ${CH.fri} on Fridays`, 50);
    const DN = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'], DI = [1, 2, 3, 4, 5, 6, 0];
    vbars(DN.map((l, i) => ({ label: l, n: CH.dow[DI[i]], color: DI[i] === 5 ? C.maroon : DI[i] === 0 || DI[i] === 6 ? C.even : '#a5b4fc' })), 42);
    legend([[C.maroon, 'Friday'], [C.even, 'Weekend'], ['#a5b4fc', 'Other weekdays']], M, P.y); font('n', 6.6, C.mut); doc.text('Counted by the day an event starts.', M + CW, P.y, { align: 'right' }); P.y += 9;
    // ---- 5. weekend events ----
    space(Math.min(15, CH.wkRows.length) * 5.4 + 48);  // keep the weekend section on one page
    section('Events on Saturdays and Sundays', 40);
    kpis([['Weekend events', CH.wk.total, 'held on a Saturday or Sunday'], ['On Saturdays', CH.wk.sat, ''], ['On Sundays', CH.wk.sun, ''], ['Organisations', CH.wk.bodies, 'with weekend events']], 21);
    if (CH.wkRows.length) {
      space(Math.min(15, CH.wkRows.length) * 5.4 + 8); legend([[C.odd, 'Saturday'], [C.even, 'Sunday']], M, P.y); P.y += 3;
      hbars(CH.wkRows.slice(0, 15).map((r) => ({ label: r.club, segs: [[r.sat, C.odd], [r.sun, C.even]], total: r.wk })), { labelW: 52, rowH: 5.4 });
      font('n', 6.6, C.mut); doc.text('An event held over a Saturday and Sunday counts under both days but once in the total.', M, P.y); P.y += 8;
    }
    // ---- body types table ----
    section('By organisation type', 30);
    doc.autoTable(tableBase({ startY: P.y, head: [['Organisation type', 'Organisations', 'Active', 'Events', 'Share']],
      body: D.catRows.map((r) => [r.k, r.bodies, r.active, r.ev, r.share + '%']), columnStyles: { 0: { font: 'InterSB' }, 1: { halign: 'right', cellWidth: 22 }, 2: { halign: 'right', cellWidth: 22 }, 3: { halign: 'right', cellWidth: 22 }, 4: { halign: 'right', cellWidth: 22 } } }));
    P.y = doc.lastAutoTable.finalY + 4; font('n', 6.6, C.mut); doc.text('An event run jointly by organisations of different types counts once in each.', M, P.y); P.y += 9;
    // ---- attention ----
    section(`Organisations needing attention (${D.thr} or fewer events)`, 20);
    if (!D.low.length) { font('n', 8.5, C.mut); doc.text('Every organisation is above the threshold.', M, P.y); P.y += 8; }
    else {
      const lowRows = D.low.slice().sort((x, y2) => x.n - y2.n || x.club.localeCompare(y2.club)).map((r) => { const l = D.lastOf[r.club]; return Object.assign([r.club, D.cats[r.club] || 'Other', r.n, l ? fmtDate(l) : 'None since ' + fmtDate(D.dataStart)], { __club: r.club }); });
      doc.autoTable(tableBase(Object.assign({ startY: P.y, head: [['Organisation', 'Type', 'Events', 'Last event on record']], body: lowRows, columnStyles: { 2: { halign: 'right', font: 'Inter', fontStyle: 'bold', cellWidth: 16 }, 3: { cellWidth: 40 }, 1: { cellWidth: 46 } } }, logoCol(0))));
    }
    // ---- all bodies (with lead / association split) ----
    doc.addPage(); P.y = 20; section('All organisations', 10);
    const T = D.tgt, LA = {}; CH.laRows.forEach((r) => { LA[r.club] = r; });
    const head = ['#', 'Organisation', 'Type', 'Lead', 'Assoc.', 'Events'].concat(T ? ['Wknd'] : []).concat(['Impact']).concat(prev ? ['Change'] : []).concat([T ? 'Target' : 'Status']);
    const allRows = D.rows.map((r, i) => {
      const pvN = D.pv(r.club), tp = T ? T.per[r.club] : null, la = LA[r.club] || { lead: 0, assoc: 0 };
      const status = T ? ({ met: 'Met', ontrack: 'On track', behind: 'Behind', missed: 'Not met', upcoming: 'Not started' })[tp.st] : (r.n === 0 ? 'No events' : r.n <= D.thr ? 'Low activity' : 'Active');
      const row = [i + 1, r.club, D.cats[r.club] || 'Other', la.lead, la.assoc, r.n].concat(T ? [tp.wk] : []).concat([la.imp || 0]).concat(prev ? [r.n - pvN === 0 ? '±0' : (r.n - pvN > 0 ? '+' : '') + (r.n - pvN)] : []).concat([status]);
      return Object.assign(row, { __club: r.club, __n: r.n, __d: prev ? r.n - pvN : 0, __st: tp ? tp.st : null, __wst: tp ? tp.wst : null });
    });
    const nCols = head.length, chIdx = prev ? nCols - 2 : -1, stIdx = nCols - 1, evIdx = head.indexOf('Events'), wkIdx = head.indexOf('Wknd');
    const cs = { 0: { cellWidth: 8.5, textColor: C.mut }, 2: { cellWidth: 27 } };
    head.forEach((h2, i) => { if (i > 2) cs[i] = { halign: 'right', cellWidth: h2 === 'Change' || h2 === 'Impact' || h2 === 'Assoc.' ? 13 : 11.5 }; });
    cs[evIdx] = { halign: 'right', cellWidth: 13, font: 'Inter', fontStyle: 'bold' }; cs[stIdx] = { cellWidth: 20, font: 'InterSB' };
    const lc = logoCol(1, coordSub);
    doc.autoTable(tableBase({ startY: P.y, head: [head], body: allRows, columnStyles: cs,
      didParseCell: (h) => { lc.didParseCell(h); if (h.section !== 'body') return; const raw = h.row.raw;
        if (h.column.index === chIdx) h.cell.styles.textColor = raw.__d > 0 ? C.up : raw.__d < 0 ? C.dn : C.mut;
        if (h.column.index === wkIdx) h.cell.styles.textColor = raw.__wst === 'met' ? C.up : C.ink;
        if (h.column.index === stIdx) h.cell.styles.textColor = raw.__st ? STATUS_COLOR[raw.__st] : raw.__n === 0 ? C.dn : raw.__n <= D.thr ? '#b45309' : C.up; },
      didDrawCell: lc.didDrawCell }));
    { const fy = doc.lastAutoTable.finalY + 5; font('n', 6.6, C.mut); doc.text(doc.splitTextToSize(`Impact = events weighted by level (College/Department 1, Inter-College 2, State 3, National 4, International 5). Lead = the organisation named first as organiser; Assoc. = took part "in association with" another organiser. An event is counted under every organisation named on it.` + (T ? ` Wknd = events on a Saturday or Sunday. Target: ${T.events} events (${T.weekend} on weekends) per organisation for the period; "On track" compares with the share of the target expected by ${fmtDate(today)}.` : ''), CW), M, fy); }
    K.footer();
    doc.setProperties({ title: 'RSET Consolidated Event Report – ' + D.period, subject: 'Consolidated event report – ' + D.period, creator: 'RSET Event Analytics' });
    return doc;
  }

  /** Generic report from a spec (event types, Fridays, weekends, high-level events, organisation types, event list).
      o: { jsPDF, fonts, D: { title, subtitle, meta, kpis: [[label, value, sub]], blocks, today, period }, logos, logoMap, rset, darkLogos }
      blocks: { pb } | { h, text?, bars?: [{label, n, sub, hi}], table?: { head, rows, num: [idx] | 'rest', bold: [idx], club: idx, w: {idx: mm}, small }, note? } */
  function buildSpec(o) {
    const D = o.D;
    const K = kit(o, D.today), { doc, M, CW, C, font, drawLogo, P, space, section, kpis, tableBase } = K;
    K.header(D.meta);
    font('b', 19); doc.text(D.title, M, P.y + 2); font('n', 9, C.mut); doc.text(D.subtitle, M, P.y + 8); P.y += 16;
    for (let i = 0; i < D.kpis.length; i += 5) kpis(D.kpis.slice(i, i + 5), 23);
    P.y += 2;
    const note = (t) => { if (!t) return; font('n', 6.8, C.mut); const l = doc.splitTextToSize(t, CW); space(l.length * 3.4 + 2); doc.text(l, M, P.y); P.y += l.length * 3.4 + 4; };
    function bars(rows) {
      const labelW = 58, rowH = 5.4, x0 = M + labelW, w = CW - labelW - 26, max = Math.max(1, ...rows.map((r) => r.n));
      rows.forEach((r) => {
        if (P.y + rowH > K.BOTTOM) { doc.addPage(); P.y = 20; }
        const yy = P.y;
        font('n', 7.4, C.ink); doc.text(doc.splitTextToSize(r.label, labelW - 3)[0], x0 - 2.5, yy + rowH / 2 + 1, { align: 'right' });
        const bw = r.n / max * w; if (bw > 0) { doc.setFillColor(r.hi ? C.maroon : '#6366f1'); doc.rect(x0, yy + 0.9, bw, rowH - 1.8, 'F'); }
        font('b', 7.2, C.ink); doc.text(String(r.n), x0 + bw + 1.8, yy + rowH / 2 + 1);
        if (r.sub) { const tw = doc.getTextWidth(String(r.n)); font('n', 6.8, C.mut); doc.text(r.sub, x0 + bw + 3.2 + tw, yy + rowH / 2 + 1); }
        P.y = yy + rowH;
      });
      P.y += 3;
    }
    D.blocks.forEach((b) => {
      if (b.pb) { if (P.y > 40) { doc.addPage(); P.y = 20; } return; }
      const t = b.table;
      const need = b.bars ? Math.min(b.bars.length, 30) * 5.4 + 6 : t ? 22 : 12;
      section(b.h, need);
      if (b.text) { font('n', 8.5, C.mut); doc.text(b.text, M, P.y); P.y += 8; }
      if (b.bars) bars(b.bars);
      if (t) {
        const cs = {}; t.head.forEach((h2, i) => { const num = t.num === 'rest' ? i > 0 : (t.num || []).includes(i); const c = {}; if (num) c.halign = 'right'; if ((t.bold || []).includes(i)) { c.font = 'Inter'; c.fontStyle = 'bold'; } if (t.w && t.w[i]) c.cellWidth = t.w[i]; if (i === 0 && !t.club && !(t.w && t.w[0])) c.font = c.font || 'InterSB'; cs[i] = c; });
        const body = t.rows.length ? t.rows.map((r) => r.map((v) => String(v))) : [[{ content: 'None in this period.', colSpan: t.head.length, styles: { textColor: C.mut } }]];
        doc.autoTable(tableBase({ startY: P.y, head: [t.head], body, columnStyles: cs, styles: Object.assign({}, tableBase().styles, t.small ? { fontSize: 7.2 } : {}),
          didParseCell: (h) => { if (t.club != null && h.section === 'body' && h.column.index === t.club && t.rows.length) h.cell.styles.cellPadding = { top: 1.7, bottom: 1.7, left: 8.5, right: 2 }; },
          didDrawCell: (h) => {
            if (h.section !== 'body') return;
            doc.setDrawColor(C.line); doc.setLineWidth(0.15); doc.line(h.cell.x, h.cell.y + h.cell.height, h.cell.x + h.cell.width, h.cell.y + h.cell.height);
            if (t.club != null && h.column.index === t.club && t.rows.length) h.row.raw && h.row.raw[t.club] && drawLogo(String(h.row.raw[t.club]), h.cell.x + 2, h.cell.y + (h.cell.height - 5) / 2, 5);
          } }));
        P.y = doc.lastAutoTable.finalY + 4;
      }
      note(b.note);
      P.y += 3;
    });
    K.footer();
    doc.setProperties({ title: 'RSET ' + D.title + ' – ' + D.period, subject: D.title + ' – ' + D.period, creator: 'RSET Event Analytics' });
    return doc;
  }

  root.RSETClubPdf = { TYPE_GROUPS, typeGroup, typeMatch, typeLabel, buildSpec, LEVEL_POINTS, impactOf, clubData, build, allData, buildAll, semProgress, targetStatus, isWeekend, semRange, DEFAULT_TARGETS, STATUS_TEXT, STATUS_COLOR, ayOf, ayLabel, fmtDate };
})(typeof globalThis !== 'undefined' ? globalThis : this);
