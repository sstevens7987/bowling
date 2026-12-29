// Builds the League Ledger Excel download, and owns the season schedule rules
// (off nights, half endings, roll off) that the download and Settings tab share.
// Needs vendor/exceljs, which index.html loads on the first download.
//
// Every formula is written with its computed result, so previews that don't
// recalculate (phones, email) still show the right numbers.
(function (root) {
  const ORANGE = 'FFF59E0B', YELLOW = 'FFFFFF00', RED = 'FFFF0000', GREEN = 'FF00B050', BLUE = 'FF00B0F0', GREY = 'FFE5E7EB', CREAM = 'FFFEF3C7';
  const MONEY = '"$"#,##0.00';
  const DAY_MS = 86400000;

  // ── Schedule ──
  // Calendar dates are UTC midnight throughout, which is how ExcelJS stores them.
  const parseDate = str => {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(str || '');
    return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null;
  };
  const iso = d => d.toISOString().slice(0, 10);

  function holidayName(d) {
    const m = d.getUTCMonth(), day = d.getUTCDate();
    if (m === 11 && day === 25) return 'Christmas';
    if (m === 0 && day === 1) return "New Year's Day";
    // Thanksgiving is the fourth Thursday of November; the Friday after counts too.
    const thu = d.getUTCDay() === 5 ? day - 1 : day;
    if (m === 10 && (d.getUTCDay() === 4 || d.getUTCDay() === 5) && thu >= 22 && thu <= 28) return 'Thanksgiving';
    return null;
  }

  // Settings saved before these fields existed get defaults: major holidays off,
  // roll off on the last week, and the halves split evenly before it.
  root.leagueSchedule = function (s) {
    const n = Number(s.numWeeks) || 0;
    const start = parseDate(s.startDate);
    const firstHalfWeek = s.firstHalfWeek ?? Math.floor((n - 1) / 2);
    const secondHalfWeek = s.secondHalfWeek ?? n - 1;
    const rollOffWeek = s.rollOffWeek ?? n;
    const nights = [];
    const used = [];
    for (let i = 0, week = 1; week <= n; i++) {
      const date = start ? new Date(start.getTime() + i * 7 * DAY_MS) : null;
      let off = null;
      if (date) {
        if (s.offNights) off = s.offNights.find(o => o.date === iso(date)) || null;
        else if (holidayName(date)) off = { date: iso(date), label: holidayName(date) };
      }
      if (off) { nights.push({ date, off: true, label: off.label || '' }); used.push(off); continue; }
      const kind = week === rollOffWeek ? 'rolloff' : week === secondHalfWeek ? 'half2' : week === firstHalfWeek ? 'half1' : null;
      nights.push({ date, week, kind, label: { rolloff: 'Roll Off', half2: 'Winner 2nd Half', half1: '1st Half' }[kind] || '' });
      week++;
    }
    return { nights, offNights: s.offNights || used, firstHalfWeek, secondHalfWeek, rollOffWeek };
  };

  // ── Workbook ──
  const col = n => { let s = ''; while (n > 0) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };
  const f = (formula, result) => ({ formula, result });
  const sum = arr => arr.reduce((a, b) => a + b, 0);
  const edge = { style: 'thin' };
  const box = { top: edge, left: edge, bottom: edge, right: edge };

  function put(ws, addr, value, { fill, fmt, bold = false, align, size = 10, wrap = true, border = box } = {}) {
    const c = ws.getCell(addr);
    c.value = value;
    c.font = { name: 'Aptos Narrow', size, bold, color: { argb: 'FF000000' } };
    c.alignment = { horizontal: align, vertical: 'middle', wrapText: wrap };
    if (border) c.border = border;
    if (fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
    if (fmt) c.numFmt = fmt;
  }

  root.buildLeagueWorkbook = function (ExcelJS, league, secretaryFee) {
    const s = league.settings;
    const fee = Number(s.weeklyFeePerPlayer) || 0, alley = Number(s.alleyFeePerPlayer) || 0, sec = Number(secretaryFee) || 0;
    const { nights } = root.leagueSchedule(s);
    const wb = new ExcelJS.Workbook();
    wb.creator = 'League Ledger';
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.addWorksheet('League Roster', { views: [{ state: 'frozen', xSplit: 3, ySplit: 8, showGridLines: false }] });

    const W1 = 6;                             // first week column (F)
    const cEnd = W1 + nights.length - 1;      // last week column
    const TOTAL = col(cEnd + 1);
    const wk = i => col(W1 + i);
    const nightFill = x => x.off ? YELLOW : x.kind === 'rolloff' ? GREEN : x.kind ? RED : null;

    // Fees and color key
    [['Alley Fee', alley, MONEY], ['Lines/Wk', s.linesPerWeek], ['Sec Rate', sec, MONEY], ['Weekly Fee', fee, MONEY]].forEach(([label, v, fmt], i) => {
      put(ws, `A${i + 1}`, label); put(ws, `B${i + 1}`, v, { fmt, align: 'right' });
    });
    ws.mergeCells(`D1:${col(Math.max(cEnd, 12))}1`);
    put(ws, 'D1', league.name, { bold: true, size: 14, align: 'center', wrap: false, border: null });
    const key = Math.max(W1, Math.min(W1 + 11, cEnd - 5));
    [['Holiday No Bowling', YELLOW], ['End of 1st and 2nd Half', RED], ['Winner of 1st and 2nd Half Roll Off', GREEN], ['Team Captain', BLUE]].forEach(([label, fill], i) => {
      ws.mergeCells(`${col(key)}${i + 2}:${col(key + 5)}${i + 2}`);
      put(ws, `${col(key)}${i + 2}`, label, { fill, align: 'center', size: 11, wrap: false, border: null });
    });

    // Header: week, date, note
    const head = (addr, v, fill = ORANGE, fmt) => put(ws, addr, v, { fill, fmt, bold: true, align: 'center' });
    ['Team #', 'Team Name', 'Player', 'Role', 'Average'].forEach((h, i) => { head(`${col(i + 1)}6`, h); head(`${col(i + 1)}7`, null); head(`${col(i + 1)}8`, null); });
    nights.forEach((x, i) => {
      const fill = nightFill(x) || ORANGE;
      head(`${wk(i)}6`, x.off ? 'Off' : `Wk ${x.week}`, fill);
      head(`${wk(i)}7`, !x.date ? null : i ? f(`${wk(i - 1)}7+7`, x.date) : x.date, fill, 'd-mmm');
      head(`${wk(i)}8`, x.label || null, fill);
    });
    head(`${TOTAL}6`, 'Total Paid'); head(`${TOTAL}7`, null); head(`${TOTAL}8`, null);
    ws.getRow(8).height = 40.5;

    // Players, with a spacer row between teams
    const first = 9;
    let r = first;
    const paidPerNight = nights.map(() => 0);
    league.teams.map((t, ti) => ({ t, ti, players: t.players.filter(p => p.name.trim()) })).filter(x => x.players.length).forEach(({ t, ti, players }, k) => {
      if (k) {
        for (let c = 1; c <= cEnd + 1; c++) put(ws, `${col(c)}${r}`, null, { fill: nights[c - W1] && nightFill(nights[c - W1]) });
        r++;
      }
      players.forEach(p => {
        const quit = !p.isSubstitute && p.quitWeek ? p.quitWeek : Infinity;
        const mark = p.isCaptain ? BLUE : null;
        put(ws, `A${r}`, ti + 1, { align: 'center', fill: mark });
        put(ws, `B${r}`, t.name, { fill: mark });
        put(ws, `C${r}`, p.name.trim(), { fill: mark });
        put(ws, `D${r}`, p.isSubstitute ? 'Sub' : quit < Infinity ? 'Quit' : 'Regular');
        put(ws, `E${r}`, p.average ? Number(p.average) : null, { align: 'right' });
        let weeksPaid = 0, hasQuit = false;
        nights.forEach((x, i) => {
          const wkData = x.off ? {} : league.weeklyPayments[`week_${x.week}`] || {};
          let v = null, fill = nightFill(x), bold = false;
          if (!x.off && x.week === quit) { v = 'Quit'; bold = true; hasQuit = true; }
          else if (hasQuit) { v = 'N/A'; fill = YELLOW; }
          else if (x.off) v = 'N/A';
          else if (p.isSubstitute) { v = 'N/A'; fill = fill || GREY; }
          else if (p.startWeek && x.week < p.startWeek) v = null; // not on the team yet
          else if (wkData[p.id]) { v = fee; weeksPaid++; paidPerNight[i]++; }
          else if (wkData[`vac_${p.id}`]) v = 'VAC';
          put(ws, `${wk(i)}${r}`, v, { fill, bold, align: 'center' });
        });
        put(ws, `${TOTAL}${r}`, nights.length ? f(`SUM(${wk(0)}${r}:${col(cEnd)}${r})`, weeksPaid * fee) : 0, { fmt: MONEY, align: 'right' });
        r++;
      });
    });
    const last = Math.max(first, r - 1);

    // Money by week
    const m = last + 3;
    const share = amount => cnt => fee ? cnt * amount : 0;
    const perPlayer = rate => c => `IF($B$4=0,0,${c}${m}/$B$4*${rate})`;
    const rows = [
      ['Money Collected', c => `SUM(${c}${first}:${c}${last})`, share(fee)],
      ['Paid To Bowling Alley', perPlayer('$B$1'), share(alley)],
      ['Secretary Pay', perPlayer('$B$3'), share(sec)],
      ['Prize Fund', c => `${c}${m}-${c}${m + 1}-${c}${m + 2}`, share(fee - alley - sec)],
    ];
    rows.forEach(([label, formula, amount], k) => {
      const row = m + k, bold = k === 0 || k === 3;
      ['A', 'C', 'D', 'E'].forEach(c => put(ws, `${c}${row}`, null));
      head(`B${row}`, label);
      nights.forEach((x, i) => put(ws, `${wk(i)}${row}`, f(formula(wk(i)), amount(paidPerNight[i])), { fmt: MONEY, bold, align: 'right', wrap: false, fill: x.off ? YELLOW : null }));
      put(ws, `${TOTAL}${row}`, nights.length ? f(`SUM(${wk(0)}${row}:${col(cEnd)}${row})`, sum(paidPerNight.map(amount))) : 0, { fmt: MONEY, bold: true, align: 'right', wrap: false });
    });

    // Week by week list, read from the rows above
    const h = m + 7;
    ws.getRow(h - 1).addPageBreak();
    ['Week', 'Players Paid', 'Collected', 'To Alley', 'Sec Pay', 'Prize Pool'].forEach((t, i) => head(`${col(i + 1)}${h}`, t));
    let w = h + 1;
    nights.forEach((x, i) => {
      if (x.off) return;
      put(ws, `A${w}`, `Week ${x.week}`);
      put(ws, `B${w}`, f(`COUNT(${wk(i)}${first}:${wk(i)}${last})`, paidPerNight[i]), { align: 'center' });
      rows.forEach(([, , amount], k) => put(ws, `${col(3 + k)}${w}`, f(`${wk(i)}${m + k}`, amount(paidPerNight[i])), { fmt: MONEY, align: 'right', wrap: false }));
      w++;
    });
    const tot = { fill: CREAM, bold: true };
    put(ws, `A${w}`, 'TOTAL', tot);
    const total = c => w > h + 1 ? `SUM(${c}${h + 1}:${c}${w - 1})` : '0';
    put(ws, `B${w}`, f(total('B'), sum(paidPerNight)), { ...tot, align: 'center' });
    rows.forEach(([, , amount], k) => put(ws, `${col(3 + k)}${w}`, f(total(col(3 + k)), sum(paidPerNight.map(amount))), { ...tot, fmt: MONEY, align: 'right', wrap: false }));

    [11.5, 23, 19, 11.5, 10.5].forEach((width, i) => { ws.getColumn(i + 1).width = width; });
    nights.forEach((x, i) => { ws.getColumn(W1 + i).width = !i ? 11 : x.off ? 12.5 : 9.3; });
    ws.getColumn(cEnd + 1).width = 12.5;
    ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.25, right: 0.25, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } };
    return wb;
  };
})(typeof window !== 'undefined' ? window : globalThis);
