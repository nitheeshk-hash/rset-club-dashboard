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
  const initials = (n) => { const w = n.replace(/\(.*?\)/g, '').split(/[\s&\-]+/).filter((x) => /[A-Za-z0-9]/.test(x)); if (w.length === 1 || /^[A-Z0-9-]{2,5}$/.test(w[0])) return w[0].replace(/[^A-Za-z0-9]/g, '').slice(0, 3).toUpperCase(); return (w[0][0] + w[1][0]).toUpperCase(); };

  /** Works out every number in the club report. events: [{date, end, title, type, level, venue, clubs}] */
  function clubData(o) {
    const { club, ay, today, dataStart } = o;
    const events = o.events.map((e) => (e.ay != null ? e : Object.assign({}, e, { ay: ayOf(e.date), sem: semOf(e.date) })));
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
      types: tally('type'), levels: tally('level'), today, nClubs: o.nClubs, category: o.category || 'Other' };
  }

  /** Draws the report. o: { jsPDF, fonts: [regularB64, semiboldB64, boldB64], D, logos: {file: {data, w, h}}, rset: {data, w, h}, clubLogos: [file], darkLogos: [file] } */
  function build(o) {
    const D = o.D, today = D.today;
    const doc = new o.jsPDF({ unit: 'mm', format: 'a4', compress: true });
    [['Inter-Regular.ttf', 'Inter', 'normal', 0], ['Inter-Bold.ttf', 'Inter', 'bold', 2], ['Inter-SemiBold.ttf', 'InterSB', 'normal', 1]].forEach(([f, n, st, i]) => { doc.addFileToVFS(f, o.fonts[i]); doc.addFont(f, n, st); });
    const PW = 210, PH = 297, M = 14, CW = PW - 2 * M, BOTTOM = PH - 16;
    const C = { ink: '#0f172a', mut: '#64748b', line: '#e2e8f0', soft: '#f8fafc', acc: '#4f46e5', odd: '#4f46e5', even: '#0ea5a4', up: '#059669', dn: '#dc2626', maroon: '#7b1e24' };
    const font = (w, size, color) => { if (w === 'b') doc.setFont('Inter', 'bold'); else if (w === 's') doc.setFont('InterSB', 'normal'); else doc.setFont('Inter', 'normal'); doc.setFontSize(size); doc.setTextColor(color || C.ink); };
    const fit = (im, w, h) => { const k = Math.min(w / im.w, h / im.h); return [im.w * k, im.h * k]; };
    const dark = new Set(o.darkLogos || []);
    function drawLogo(x, y, size) {
      const fs = (o.clubLogos || []).filter((f) => o.logos && o.logos[f]);
      if (!fs.length) {
        doc.setFillColor('#e0e7ff'); doc.roundedRect(x, y, size, size, size * 0.18, size * 0.18, 'F');
        font('b', Math.max(4.5, size * 1.25), '#3730a3'); doc.text(initials(D.club), x + size / 2, y + size / 2 + size * 0.17, { align: 'center' }); return;
      }
      const each = (size - (fs.length - 1) * 0.6) / fs.length;
      fs.forEach((f, i) => {
        const im = o.logos[f], [w, h] = fit(im, size, each), yy = y + i * (each + 0.6) + (each - h) / 2, xx = x + (size - w) / 2;
        if (dark.has(f)) { doc.setFillColor('#0b2a4a'); doc.roundedRect(xx - 0.6, yy - 0.6, w + 1.2, h + 1.2, 0.8, 0.8, 'F'); }
        doc.addImage(im.data, 'PNG', xx, yy, w, h, f, 'FAST');
      });
    }
    let y = 0;
    const space = (need) => { if (y + need > BOTTOM) { doc.addPage(); y = 18; } };
    function section(t, need) { space((need || 0) + 10); doc.setFillColor(C.acc); doc.rect(M, y - 3.6, 1.1, 4.6, 'F'); font('b', 11, C.ink); doc.text(t, M + 3.4, y); y += 5; }
    function kpis(items, h) {
      const n = items.length, gap = 3, w = (CW - gap * (n - 1)) / n; space(h + 2);
      items.forEach(([lab, val, sub, subColor], i) => {
        const x = M + i * (w + gap);
        doc.setFillColor(C.soft); doc.setDrawColor(C.line); doc.roundedRect(x, y, w, h, 2, 2, 'FD');
        font('s', 6.4, C.mut); doc.text(doc.splitTextToSize(lab.toUpperCase(), w - 6)[0], x + 3, y + 5.2, { charSpace: 0.15 });
        let vs = 17; font('b', vs, C.ink); while (doc.getTextWidth(String(val)) > w - 6 && vs > 9) { vs -= 1; font('b', vs, C.ink); }
        doc.text(String(val), x + 3, y + 13.2);
        if (sub) { font('n', 6.8, subColor || C.mut); doc.text(doc.splitTextToSize(sub, w - 6).slice(0, 2), x + 3, y + 17.6); }
      });
      y += h + 4;
    }
    const tableBase = (extra) => Object.assign({
      theme: 'plain', margin: { left: M, right: M, top: 16, bottom: 18 },
      styles: { font: 'Inter', fontSize: 8, textColor: C.ink, cellPadding: { top: 1.7, bottom: 1.7, left: 2, right: 2 }, overflow: 'linebreak', valign: 'middle' },
      headStyles: { font: 'InterSB', fontSize: 6.8, textColor: C.mut, fillColor: '#f1f5f9' },
      didDrawCell: (h) => { if (h.section === 'body') { doc.setDrawColor(C.line); doc.setLineWidth(0.15); doc.line(h.cell.x, h.cell.y + h.cell.height, h.cell.x + h.cell.width, h.cell.y + h.cell.height); } },
    }, extra);

    // header
    if (o.rset) { const [w, h] = fit(o.rset, 40, 15); doc.addImage(o.rset.data, 'PNG', M, 11, w, h, 'rset', 'FAST'); }
    font('n', 7.6, C.mut);
    ['Club activity report · Academic year ' + D.label, fmtDate(D.a) + ' – ' + fmtDate(D.b) + (D.ongoing ? ' (in progress, figures up to ' + fmtDate(today) + ')' : ''), 'Generated ' + fmtDate(today) + ' · Source: Events @ RSET']
      .forEach((t, i) => doc.text(t, PW - M, 14 + i * 3.8, { align: 'right' }));
    doc.setDrawColor(C.maroon); doc.setLineWidth(0.7); doc.line(M, 29, PW - M, 29); doc.setLineWidth(0.2);
    y = 36;
    // club block
    doc.setDrawColor(C.line); doc.setFillColor('#ffffff'); doc.roundedRect(M, y, 26, 26, 3, 3, 'FD'); drawLogo(M + 2.5, y + 2.5, 21);
    const tx = M + 31, tw = CW - 31;
    font('s', 7, C.mut); doc.text(D.category.toUpperCase(), tx, y + 4.5, { charSpace: 0.5 });
    let ns = 20; font('b', ns); while (doc.getTextWidth(D.club) > tw && ns > 13) { ns -= 1; font('b', ns); }
    doc.text(D.club, tx, y + 12.5);
    font('n', 8.6, C.mut); doc.text('Event activity report for the academic year ' + D.label, tx, y + 18);
    let cy = y + 23.5;
    if (D.co) [['Faculty coordinators', D.co.faculty || []], ['Student coordinators', D.co.student || []]].forEach(([k, v]) => { if (!v.length) return; font('n', 7.6, C.mut); doc.text(k, tx, cy); font('s', 7.8, C.ink); const lines = doc.splitTextToSize(v.join(', '), tw - 34); doc.text(lines, tx + 33, cy); cy += 3.8 * lines.length; });
    y = Math.max(y + 31, cy + 3);
    kpis([
      [D.ongoing ? 'Events held so far' : 'Events in the year', D.ongoing ? D.held.length : D.evs.length, D.ongoing && D.sched.length ? D.sched.length + ' more scheduled' : ''],
      ['Odd semester', D.odd, 'Jul – Nov'], ['Even semester', D.even, 'Dec – Jun'],
      ['Compared with last year', D.diff == null ? '–' : (D.diff > 0 ? '+' : '') + D.diff, D.cmpTxt, D.diff > 0 ? C.up : D.diff < 0 ? C.dn : C.mut],
    ], 23);
    font('n', 7.4, C.mut); doc.text(`Average across all ${D.nClubs} clubs and bodies in ${D.label}${D.ongoing ? ' so far' : ''}: ${D.avg.toFixed(1)} events each.`, M, y); y += 8;
    // month chart
    section('Events by month', 46);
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
    y += 9;
    // three columns
    space(40);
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
    y = Math.max(t1 || top, top + 12 + D.hist.length * 5.6) + 10;
    // event list
    section('Event list (' + D.evs.length + ')', 20);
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
    // footer
    const n = doc.getNumberOfPages();
    for (let i = 1; i <= n; i++) {
      doc.setPage(i); doc.setDrawColor(C.line); doc.setLineWidth(0.2); doc.line(M, PH - 12, PW - M, PH - 12);
      font('n', 6.8, C.mut); doc.text('Rajagiri School of Engineering & Technology (Autonomous), Kochi · Based on events recorded on Events @ RSET', M, PH - 8);
      doc.text('Page ' + i + ' of ' + n, PW - M, PH - 8, { align: 'right' });
    }
    doc.setProperties({ title: `RSET-${D.club.replace(/[^A-Za-z0-9]+/g, '-')}-${D.label}-report`, subject: D.club + ' – ' + D.label, creator: 'RSET Event Analytics' });
    return doc;
  }

  root.RSETClubPdf = { clubData, build, ayOf, ayLabel, fmtDate };
})(typeof globalThis !== 'undefined' ? globalThis : this);
