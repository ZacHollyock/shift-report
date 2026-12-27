/* Builds the Excel workbook with ExcelJS, then offers it as a download.
   Totals in the workbook are live Excel formulas, so anyone can edit a number and the sheet recalculates. */
{
const S = window.Shift;
const $ = id => document.getElementById(id);
const HEAD = 'FF1F3A5F', OCHRE = 'FF8A5F0F', ERR = 'FFB42318', PAPER = 'FFF1EFEA';
const thin = { style: 'thin', color: { argb: 'FFD9DDE2' } };
const border = { top: thin, left: thin, bottom: thin, right: thin };

// claude.ai previews need the downloads capability; on GitHub Pages a normal link download is used
let dl = null;
window.claude?.use?.('downloads').then(d => { dl = d; }).catch(() => {});

const fileName = () => {
  const R = S.report, r = R.details, site = S.cfg().site;
  const parts = ['Shift Report', r.date || 'undated', `${r.shift || ''} Shift`.trim(), r.pit, site, `rev ${R.revision}`, R.status === 'final' ? 'FINAL' : 'DRAFT'].filter(Boolean);
  return parts.join(' - ').replace(/[\\/:*?"<>|]+/g, '').replace(/\s+/g, ' ') + '.xlsx';
};

function header(ws, row, labels) {
  const r = ws.getRow(row);
  labels.forEach((l, i) => {
    const c = r.getCell(i + 1);
    c.value = l; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEAD } };
    c.border = border; c.alignment = { vertical: 'middle', wrapText: true };
  });
  r.height = 22;
}
function body(ws, from, to, cols) {
  for (let r = from; r <= to; r++) for (let c = 1; c <= cols; c++) ws.getCell(r, c).border = border;
}
function title(ws, text, sub, source) {
  ws.getCell('A1').value = text;
  ws.getCell('A1').font = { bold: true, size: 16, color: { argb: HEAD } };
  ws.getCell('A2').value = sub;
  ws.getCell('A2').font = { color: { argb: 'FF4F5A66' } };
  if (source) { ws.getCell('A3').value = `Source: ${source}`; ws.getCell('A3').font = { bold: true, color: { argb: OCHRE } }; }
}
const n = v => (v === '' || v == null || !isFinite(parseFloat(v))) ? null : parseFloat(v);
const ok = v => v != null && Number.isFinite(v);
// a formula with its cached result; blank results stay blank
const f = (formula, result) => ({ formula, result: ok(result) ? result : '' });
const sumF = (col, a, b) => `IF(COUNT(${col}${a}:${col}${b})=0,"",SUM(${col}${a}:${col}${b}))`;
const fmtN = v => (v != null && Number.isFinite(v)) ? S.fmt(v) : 'not recorded';
const totalRow = (ws, row) => { ws.getRow(row).font = { bold: true }; ws.getRow(row).eachCell(c => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PAPER } }; }); };
const skipNote = (ws, cell, text) => { ws.getCell(cell).value = text; ws.getCell(cell).font = { italic: true, color: { argb: 'FF4F5A66' } }; };
const r2 = v => ok(v) ? Math.round(v * 100) / 100 : null;
const r4 = v => ok(v) ? Math.round(v * 10000) / 10000 : null;

async function build() {
  const R = S.report, ST = S.cfg(), c = S.calc(), d = R.details, issues = S.validate(c);
  const label = ds => S.srcLabel(ds);
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Shift report'; wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;
  const sub = [ST.site, d.pit, d.date, `${d.shift} shift`, d.supervisor && `Supervisor: ${d.supervisor}`, `${R.id} rev ${R.revision}`].filter(Boolean).join('  ·  ');
  const est = c.ps === 'manual' || c.ps === 'fallback';

  /* ---- Production ---- */
  const wp = wb.addWorksheet('Production', { views: [{ state: 'frozen', ySplit: 4 }] });
  title(wp, 'Production', sub, label('production'));
  let pTot = null;
  if (c.ps === 'none') {
    skipNote(wp, 'A5', 'Production is not captured in this report. It is recorded in another system at this site.');
  } else if (c.ps === 'fms') {
    header(wp, 4, ['Excavator', 'Material', 'Source', 'Destination', 'Loads', 'BCM (reported)', 'Tonnes (reported)']);
    c.prod.forEach((p, i) => { wp.getRow(5 + i).values = [p.digger, p.material, p.source, p.dest, n(p.loads), p.bcm, p.t]; });
    const pEnd = 4 + Math.max(c.prod.length, 1); pTot = pEnd + 1;
    wp.getRow(pTot).values = ['Total', null, null, null, f(sumF('E', 5, pEnd), c.loads), f(sumF('F', 5, pEnd), c.bcm), f(sumF('G', 5, pEnd), c.tonnes)];
    totalRow(wp, pTot); body(wp, 5, pTot, 7);
    ['E', 'F', 'G'].forEach(k => wp.getColumn(k).numFmt = '#,##0');
    [12, 12, 14, 20, 9, 15, 16].forEach((w, i) => wp.getColumn(i + 1).width = w);
  } else {
    header(wp, 4, ['Excavator', 'Material', 'Source', 'Destination', 'Truck type', 'Loads', 'Truck factor (BCM/load)', 'Est. BCM', 'Bank density (t/BCM)', 'Est. tonnes']);
    c.prod.forEach((p, i) => {
      const r = 5 + i;
      wp.getRow(r).values = [p.digger, p.material, p.source, p.dest, p.truck, n(p.loads), p.bcmPer, f(`IF(OR(F${r}="",G${r}=""),"",F${r}*G${r})`, p.bcm), p.sg, f(`IF(OR(H${r}="",I${r}=""),"",H${r}*I${r})`, p.t)];
    });
    const pEnd = 4 + Math.max(c.prod.length, 1); pTot = pEnd + 1;
    wp.getRow(pTot).values = ['Total', null, null, null, null, f(sumF('F', 5, pEnd), c.loads), null, f(sumF('H', 5, pEnd), c.bcm), null, f(sumF('J', 5, pEnd), c.tonnes)];
    totalRow(wp, pTot); body(wp, 5, pTot, 10);
    ['F', 'H', 'J'].forEach(k => wp.getColumn(k).numFmt = '#,##0');
    wp.getColumn('G').numFmt = '0.0'; wp.getColumn('I').numFmt = '0.00';
    [12, 12, 14, 20, 12, 9, 14, 11, 14, 11].forEach((w, i) => wp.getColumn(i + 1).width = w);
    skipNote(wp, `A${pTot + 2}`, 'BCM here is estimated from site truck factors, not measured or reconciled to survey.');
  }
  const bcmCol = c.ps === 'fms' ? 'F' : 'H', tCol = c.ps === 'fms' ? 'G' : 'J', loadCol = c.ps === 'fms' ? 'E' : 'F';

  /* ---- Delays (before Equipment, which references it) ---- */
  const wd = wb.addWorksheet('Delays', { views: [{ state: 'frozen', ySplit: 4 }] });
  title(wd, 'Delays and breakdowns', sub, label('delays'));
  let dEnd = 5, dTot = null;
  const dMins = c.ds === 'none' ? null : (R.delays.length ? R.delays.reduce((a, x) => a + S.num(x.minutes), 0) : null);
  if (c.ds === 'none') skipNote(wd, 'A5', 'Delays are not captured in this report. They are recorded in another system at this site.');
  else {
    header(wd, 4, ['Unit', 'Code', 'Description', 'Category', 'Start', 'Minutes', 'Comment']);
    R.delays.forEach((x, i) => { wd.getRow(5 + i).values = [x.unit, x.code, S.delayName(x.code), S.delayCat(x.code), x.start, n(x.minutes), x.comment]; });
    dEnd = 4 + Math.max(R.delays.length, 1); dTot = dEnd + 1;
    wd.getRow(dTot).values = ['Total', null, null, null, null, f(sumF('F', 5, dEnd), dMins), null];
    totalRow(wd, dTot); body(wd, 5, dTot, 7);
    [10, 7, 24, 10, 8, 9, 46].forEach((w, i) => wd.getColumn(i + 1).width = w);
    wd.getColumn('G').alignment = { wrapText: true, vertical: 'top' };
  }

  /* ---- Equipment ---- */
  const we = wb.addWorksheet('Equipment', { views: [{ state: 'frozen', ySplit: 5 }] });
  title(we, 'Equipment hours, availability and utilisation', sub, label('equipment'));
  we.getCell('D3').value = 'Shift length (hrs)'; we.getCell('E3').value = c.H; we.getCell('E3').font = { bold: true };
  let eTot = null;
  if (c.es === 'none') skipNote(we, 'A6', 'Equipment hours are not captured in this report. They are recorded in another system at this site.');
  else {
    const fms = c.es === 'fms';
    header(we, 5, ['Unit', 'Type', 'Operator', fms ? 'SMU start (not used)' : 'SMU start', fms ? 'SMU end (not used)' : 'SMU end', fms ? 'Operating hrs (FMS)' : 'Operating hrs', fms ? 'Down hrs (FMS)' : 'Down hrs', fms ? 'Standby hrs (FMS)' : 'Standby hrs', 'Availability', 'Utilisation']);
    c.equip.forEach((e, i) => {
      const r = 6 + i, dr = `Delays!$A$5:$A$${dEnd}`, cat = `Delays!$D$5:$D$${dEnd}`, mins = `Delays!$F$5:$F$${dEnd}`;
      const op = fms ? e.op : f(`IF(OR(D${r}="",E${r}=""),"",E${r}-D${r})`, e.op);
      const none = `AND(F${r}="",COUNTIF(${dr},A${r})=0)`;
      const down = fms ? e.down : c.ds === 'none' ? null : f(`IF(${none},"",SUMIFS(${mins},${dr},A${r},${cat},"Down")/60)`, e.down);
      const sb = fms ? e.standby : c.ds === 'none' ? null : f(`IF(${none},"",SUMIFS(${mins},${dr},A${r},${cat},"Standby")/60)`, e.standby);
      we.getRow(r).values = [e.unit, e.type, e.operator, fms ? null : n(e.smuStart), fms ? null : n(e.smuEnd), op, down, sb,
        f(`IF(G${r}="","",($E$3-G${r})/$E$3)`, e.avail), f(`IF(OR(F${r}="",G${r}="",$E$3-G${r}<=0),"",F${r}/($E$3-G${r}))`, e.util)];
      if (issues.units.has(i) || issues.dupes.has(i)) we.getRow(r).getCell(1).font = { bold: true, color: { argb: ERR } };
    });
    const eEnd = 5 + Math.max(c.equip.length, 1); eTot = eEnd + 1;
    const sumOf = k => S.calc().equip.map(e => e[k]).filter(ok);
    const sumV = a => a.length ? a.reduce((x, y) => x + y, 0) : null;
    we.getRow(eTot).values = ['Total / average', null, null, null, null, f(sumF('F', 6, eEnd), sumV(sumOf('op'))), f(sumF('G', 6, eEnd), sumV(sumOf('down'))), f(sumF('H', 6, eEnd), sumV(sumOf('standby'))), f(`IFERROR(AVERAGE(I6:I${eEnd}),"")`, c.avail), f(`IFERROR(AVERAGE(J6:J${eEnd}),"")`, c.util)];
    totalRow(we, eTot); body(we, 6, eTot, 10);
    ['D', 'E'].forEach(k => we.getColumn(k).numFmt = '#,##0.0');
    ['F', 'G', 'H'].forEach(k => we.getColumn(k).numFmt = '0.0');
    ['I', 'J'].forEach(k => we.getColumn(k).numFmt = '0%');
    [10, 12, 14, 12, 12, 14, 12, 13, 12, 12].forEach((w, i) => we.getColumn(i + 1).width = w);
    if (c.ds === 'none' && !fms) skipNote(we, `A${eTot + 2}`, 'Delays are not captured, so down time, availability and utilisation are left blank.');
  }

  /* ---- Safety ---- */
  const ws = wb.addWorksheet('Safety');
  title(ws, 'Safety', sub);
  ws.getCell('A4').value = 'Pre-start held and signed'; ws.getCell('B4').value = R.safety.prestart ? 'Yes' : 'No';
  ws.getCell('A5').value = 'Toolbox topic'; ws.getCell('B5').value = R.safety.toolbox;
  ['A4', 'A5'].forEach(k => ws.getCell(k).font = { bold: true });
  header(ws, 7, ['Type', 'Time', 'What happened', 'Action taken', 'Reported to']);
  R.safety.items.forEach((x, i) => { ws.getRow(8 + i).values = [x.type, x.time, x.desc, x.action, x.reported]; });
  if (!R.safety.items.length) ws.getCell('A8').value = 'Nothing reported';
  body(ws, 8, 7 + Math.max(R.safety.items.length, 1), 5);
  [24, 8, 46, 40, 18].forEach((w, i) => ws.getColumn(i + 1).width = w);
  ['C', 'D'].forEach(k => ws.getColumn(k).alignment = { wrapText: true, vertical: 'top' });

  /* ---- Crew ---- */
  const wc = wb.addWorksheet('Crew');
  title(wc, 'Crew on shift', sub);
  header(wc, 4, ['Name', 'Role', 'On shift']);
  R.personnel.forEach((x, i) => { wc.getRow(5 + i).values = [x.name, x.role, x.present ? 'Yes' : 'Away']; });
  if (!R.personnel.length) wc.getCell('A5').value = 'No crew list for this shift';
  body(wc, 5, 4 + Math.max(R.personnel.length, 1), 3);
  [26, 24, 12].forEach((w, i) => wc.getColumn(i + 1).width = w);

  /* ---- Drill & Blast ---- */
  const wdb = wb.addWorksheet('Drill & Blast');
  title(wdb, 'Drill and blast', sub);
  header(wdb, 4, ['Rig', 'Pattern', 'Holes', 'Metres', 'Drill hrs', 'Metres per hr']);
  c.drill.forEach((x, i) => { const r = 5 + i; wdb.getRow(r).values = [x.rig, x.pattern, n(x.holes), n(x.metres), n(x.hours), f(`IF(OR(D${r}="",E${r}="",E${r}=0),"",D${r}/E${r})`, x.mph)]; });
  const drEnd = 4 + Math.max(c.drill.length, 1), drTot = drEnd + 1;
  wdb.getRow(drTot).values = ['Total', null, f(sumF('C', 5, drEnd), c.holes), f(sumF('D', 5, drEnd), c.metres), f(sumF('E', 5, drEnd), null), null];
  totalRow(wdb, drTot); body(wdb, 5, drTot, 6);
  wdb.getColumn('F').numFmt = '0.0';
  const b = R.blast, bRow = drTot + 2;
  [['Blast fired', b.fired ? 'Yes' : 'No'], ['Shot number', b.shot], ['Time fired', b.time], ['Design BCM', n(b.bcm)]].forEach(([k, v], i) => {
    wdb.getCell(bRow + i, 1).value = k; wdb.getCell(bRow + i, 1).font = { bold: true }; wdb.getCell(bRow + i, 2).value = v;
  });
  [12, 14, 9, 10, 10, 14].forEach((w, i) => wdb.getColumn(i + 1).width = w);

  /* ---- Handover ---- */
  const wh = wb.addWorksheet('Handover');
  title(wh, 'Handover', sub);
  [['Shift comments', R.handover.notes], ['For the next shift', R.handover.next]].forEach(([k, v], i) => {
    const r = 4 + i * 2;
    wh.getCell(r, 1).value = k; wh.getCell(r, 1).font = { bold: true };
    wh.getCell(r + 1, 1).value = v; wh.getCell(r + 1, 1).alignment = { wrapText: true, vertical: 'top' };
    wh.getRow(r + 1).height = Math.max(30, Math.ceil(String(v || '').length / 95) * 16);
  });
  wh.getColumn(1).width = 110;

  /* ---- Summary (first tab) ---- */
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: 'FFC8901F' } } });
  title(sm, 'Shift production report', sub);
  const info = [['Report ID', R.id], ['Revision', R.revision], ['Status', R.status === 'final' ? 'Final' : 'Draft, not for the data pipeline'], ['Exported', new Date(R.exportedAt)], ['Site', ST.site], ['Pit or area', d.pit], ['Date', d.date ? new Date(d.date + 'T00:00') : null], ['Shift', d.shift], ['Shift times', [d.start, d.end].filter(Boolean).join(' to ')], ['Supervisor', d.supervisor], ['Crew', d.crew], ['Weather', d.weather],
    ['Production source', label('production')], ['Equipment hours source', label('equipment')], ['Delays source', label('delays')]];
  info.forEach(([k, v], i) => { sm.getCell(4 + i, 1).value = k; sm.getCell(4 + i, 1).font = { bold: true }; sm.getCell(4 + i, 2).value = v; sm.getCell(4 + i, 2).alignment = { horizontal: 'left' }; });
  sm.getCell('B7').numFmt = 'ddd d mmm yyyy h:mm am/pm'; sm.getCell('B10').numFmt = 'ddd d mmm yyyy';
  const k0 = 4 + info.length + 1;
  header(sm, k0, ['Measure', 'Actual', 'Target', 'Variance']);
  const tgt = S.num(ST.bcmTarget) || null;
  const nc = 'Not captured';
  const prodCell = col => c.ps === 'none' ? nc : f(`Production!${col}${pTot}`, col === bcmCol ? c.bcm : col === tCol ? c.tonnes : c.loads);
  const kp = [
    [c.ps === 'fms' ? 'BCM moved (reported by FMS)' : c.ps === 'none' ? 'BCM moved' : 'BCM moved (estimated)', prodCell(bcmCol), c.ps === 'none' ? null : tgt, tgt && c.ps !== 'none' ? f(`IF(B${k0 + 1}="","",B${k0 + 1}-C${k0 + 1})`, ok(c.bcm) ? c.bcm - tgt : null) : null, '#,##0'],
    ['Truck loads', prodCell(loadCol), null, null, '#,##0'],
    [c.ps === 'fms' ? 'Tonnes moved (reported)' : c.ps === 'none' ? 'Tonnes moved' : 'Tonnes moved (estimated)', prodCell(tCol), null, null, '#,##0'],
    ['Metres drilled', f(`'Drill & Blast'!D${drTot}`, c.metres), null, null, '#,##0'],
    ['Holes drilled', f(`'Drill & Blast'!C${drTot}`, c.holes), null, null, '#,##0'],
    ['Average availability', c.es === 'none' ? nc : f(`Equipment!I${eTot}`, c.avail), null, null, '0%'],
    ['Average utilisation', c.es === 'none' ? nc : f(`Equipment!J${eTot}`, c.util), null, null, '0%'],
    ['Delay minutes', c.ds === 'none' ? nc : f(`Delays!F${dTot}`, dMins), null, null, '#,##0'],
    ['Crew on shift', R.personnel.length ? `${R.personnel.filter(x => x.present).length} of ${R.personnel.length}` : 'Not recorded', null, null, '@'],
    ['Safety items logged', R.safety.items.length, null, null, '0'],
    ['Blast fired', b.fired ? `Yes (${b.shot || 'shot'})` : 'No', null, null, '@'],
  ];
  kp.forEach(([lab, a, t, v, fm], i) => {
    const r = k0 + 1 + i;
    sm.getRow(r).values = [lab, a, t, v];
    ['B', 'C', 'D'].forEach(col => sm.getCell(`${col}${r}`).numFmt = fm);
  });
  body(sm, k0 + 1, k0 + kp.length, 4);
  if (tgt && ok(c.bcm) && c.ps !== 'none') sm.getCell(`D${k0 + 1}`).font = { bold: true, color: { argb: c.bcm >= tgt ? 'FF1D6B3A' : OCHRE } };
  let nr = k0 + kp.length + 2;
  skipNote(sm, `A${nr}`, 'Totals link to the other tabs, so a change there updates this page. Blank means not recorded, not zero.');
  if (issues.list.length) {
    nr += 2;
    sm.getCell(`A${nr}`).value = 'Checks flagged at export'; sm.getCell(`A${nr}`).font = { bold: true, color: { argb: ERR } };
    issues.list.forEach((t, i) => { sm.getCell(`A${nr + 1 + i}`).value = t; });
  }
  [26, 30, 14, 14].forEach((w, i) => sm.getColumn(i + 1).width = w);

  /* ---- Machine-readable tabs for Power BI: a locked snapshot of this revision ----
     The same three tables, with the same columns, are in every export whatever the site captures. */
  const final = R.status === 'final', todo = S.missing(c), valid = !todo.length && !issues.list.length;
  const snap = `Snapshot of ${R.id} revision ${R.revision} (${final ? 'final' : 'draft'}), exported ${new Date(R.exportedAt).toLocaleString('en-AU')}. Locked so it can't drift from the app: change the report in the app and export a new revision. Load only Final rows, and only the highest revision of each ReportID.`;
  const base = [R.id, R.revision, final ? 'Final' : 'Draft', new Date(R.exportedAt), d.date ? new Date(d.date + 'T00:00') : null, d.shift, ST.site, d.pit, d.supervisor];
  const baseCols = ['ReportID', 'Revision', 'Status', 'ExportedAt', 'Date', 'Shift', 'Site', 'Pit', 'Supervisor'];
  async function dataSheet(name, table, cols, rows) {
    const w = wb.addWorksheet(name);
    w.addTable({ name: table, ref: 'A1', style: { theme: 'TableStyleMedium2', showRowStripes: true }, columns: [...baseCols, ...cols].map(c2 => ({ name: c2, filterButton: true })), rows });
    const noteCol = baseCols.length + cols.length + 2;
    w.getCell(1, noteCol).value = snap; w.getCell(1, noteCol).font = { italic: true, color: { argb: 'FF5B5F67' } };
    w.getColumn(4).numFmt = 'yyyy-mm-dd hh:mm'; w.getColumn(5).numFmt = 'yyyy-mm-dd';
    w.columns.forEach(col => { col.width = 14; }); w.getColumn(1).width = 26;
    await w.protect('', { selectLockedCells: true, selectUnlockedCells: true, autoFilter: true, sort: true });
  }
  // a report with no lines still gets one NoData row, so every export has the same shape
  const basis = c.ps === 'fms' ? 'Reported' : c.ps === 'none' ? null : 'Estimated';
  const pCols = ['RowType', 'LineNo', 'Excavator', 'Material', 'FromBlock', 'Destination', 'TruckType', 'Loads', 'BCM', 'Tonnes', 'Basis', 'DataSource', 'Note'];
  const pRows = c.ps !== 'none' && c.prod.length ? c.prod.map((p, i) => [...base, 'Line', i + 1, p.digger, p.material, p.source, p.dest, c.ps === 'fms' ? null : p.truck, n(p.loads), ok(p.bcm) ? Math.round(p.bcm) : null, ok(p.t) ? Math.round(p.t) : null, basis, label('production'), null])
    : [[...base, 'NoData', null, null, null, null, null, null, null, null, null, null, label('production'), c.ps === 'none' ? 'Production not captured in this report' : 'No production lines']];
  await dataSheet('Data_Production', 'ProductionData', pCols, pRows);
  const eCols = ['RowType', 'LineNo', 'Unit', 'Type', 'OperatingHrs', 'DownHrs', 'StandbyHrs', 'Availability', 'Utilisation', 'Flagged', 'HoursSource', 'DelaysSource', 'Note'];
  const eRows = c.es !== 'none' && c.equip.length ? c.equip.map((e, i) => [...base, 'Line', i + 1, e.unit, e.type, r2(e.op), r2(e.down), r2(e.standby), r4(e.avail), r4(e.util), issues.units.has(i) || issues.dupes.has(i) ? 'Yes' : 'No', label('equipment'), label('delays'), null])
    : [[...base, 'NoData', null, null, null, null, null, null, null, null, null, label('equipment'), label('delays'), c.es === 'none' ? 'Equipment hours not captured in this report' : 'No equipment']];
  await dataSheet('Data_Equipment', 'EquipmentData', eCols, eRows);

  // one row describing the export itself
  const cap = ST.capture;
  const meta = [['SchemaVersion', S.SCHEMA_VERSION], ['ReportID', R.id], ['Revision', R.revision], ['Status', final ? 'Final' : 'Draft'],
    ['ValidationStatus', valid ? 'Passed' : 'Failed'], ['ErrorCount', issues.list.length], ['MissingCount', todo.length],
    ['ExportedAt', new Date(R.exportedAt)], ['Site', ST.site || null], ['Pit', d.pit || null], ['Date', d.date ? new Date(d.date + 'T00:00') : null], ['Shift', d.shift || null], ['Supervisor', d.supervisor || null],
    ['ProductionCapture', cap.production], ['EquipmentCapture', cap.equipment], ['DelaysCapture', cap.delays],
    ['ProductionSource', label('production')], ['EquipmentSource', label('equipment')], ['DelaysSource', label('delays')],
    ['ShiftHours', c.H], ['ProductionLines', c.ps === 'none' ? 0 : c.prod.length], ['EquipmentLines', c.es === 'none' ? 0 : c.equip.length],
    ['SettingsTakenAt', ST.takenAt ? new Date(ST.takenAt) : null], ['Issues', [...issues.list, ...todo].join(' | ') || null]];
  const wm = wb.addWorksheet('ReportMetadata');
  wm.addTable({ name: 'ReportMetadata', ref: 'A1', style: { theme: 'TableStyleMedium2', showRowStripes: false }, columns: meta.map(([k]) => ({ name: k, filterButton: false })), rows: [meta.map(([, v]) => v)] });
  wm.getCell('A4').value = snap; wm.getCell('A4').font = { italic: true, color: { argb: 'FF5B5F67' } };
  wm.columns.forEach(col => { col.width = 16; }); wm.getColumn(2).width = 26;
  ['H', 'W'].forEach(k => wm.getColumn(k).numFmt = 'yyyy-mm-dd hh:mm'); wm.getColumn('K').numFmt = 'yyyy-mm-dd';
  await wm.protect('', { selectLockedCells: true, selectUnlockedCells: true });

  // Summary first, then the report sections in reading order, data tabs last
  const order = ['Summary', 'Safety', 'Crew', 'Production', 'Equipment', 'Delays', 'Drill & Blast', 'Handover', 'ReportMetadata', 'Data_Production', 'Data_Equipment'];
  order.forEach((name, i) => { wb.getWorksheet(name).orderNo = i; });
  // hidden copy of the form, so Open a saved report can carry on from this file
  const wa = wb.addWorksheet('_app', { state: 'veryHidden' });
  const json = JSON.stringify({ app: 'shift-report', v: 3, schema: S.SCHEMA_VERSION, report: R, settings: S.settings });
  for (let i = 0, r = 1; i < json.length; i += 30000, r++) wa.getCell(r, 1).value = json.slice(i, i + 30000);
  await wa.protect('', {});

  wb.worksheets.forEach(w => { w.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 }; });
  wb.views = [{ activeTab: 0, firstSheet: 0 }];
  return wb;
}

async function saveBlob(name, blob) {
  if (dl) { await dl.save({ filename: name, data: blob }); return; }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}
window.ShiftSaveBlob = saveBlob;

async function exportXlsx(final = false) {
  const msg = $('exportMsg');
  if (!window.ExcelJS) { msg.textContent = 'The Excel library is still loading. Try again in a moment.'; return; }
  const c = S.calc(), errs = S.validate(c).list.length, todo = S.missing(c).length;
  if (final && (errs || todo)) { msg.textContent = `It can't be marked final yet: ${[errs && `${errs} ${errs === 1 ? 'figure doesn\'t' : 'figures don\'t'} add up`, todo && `${todo} still to fill in`].filter(Boolean).join(' and ')}. Export a draft to keep a backup.`; return; }
  msg.textContent = 'Building the workbook…';
  const R = S.report, before = [R.revision, R.exportedAt, R.status, R.configLocked];
  R.revision = (R.revision || 0) + 1; R.exportedAt = new Date().toISOString(); R.status = final ? 'final' : 'draft';
  S.cfg(); R.configLocked = true;   // from the first export on, the report keeps its own copy of the site settings
  try {
    const wb = await build();
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const name = fileName();
    await saveBlob(name, blob);
    S.save(); S.refresh();
    msg.textContent = final ? `Saved ${name}. This is the final revision ${R.revision}, ready for the data pipeline. Any later change makes it a draft again.`
      : `Saved ${name} as a draft (revision ${R.revision}). Drafts are backups and are left out of the data pipeline.`;
    window.ShiftLastExport = { name, buf };
  } catch (e) {
    [R.revision, R.exportedAt, R.status, R.configLocked] = before; S.refresh();
    msg.textContent = e?.code === 'declined' ? 'Download cancelled.' : `Could not save the file (${e?.message || e}).`;
  }
}

function summaryText() {
  const c = S.calc(), d = S.report.details, ST = S.cfg();
  return [
    `${ST.site ? ST.site + ' ' : ''}${d.pit ? d.pit + ' ' : ''}shift report ${S.report.id}, ${d.date} ${d.shift} shift (supervisor ${d.supervisor || 'not set'})`,
    c.ps === 'none' ? 'Production: not captured here' : `BCM moved (${S.srcLabel('production').toLowerCase()}): ${fmtN(c.bcm)}${c.target && c.bcm != null ? ` of ${S.fmt(c.target)} target (${S.pct(c.bcm / c.target)})` : ''}`,
    c.ps === 'none' ? '' : `Truck loads: ${fmtN(c.loads)}, tonnes: ${fmtN(c.tonnes)}`,
    `Metres drilled: ${fmtN(c.metres)} from ${fmtN(c.holes)} holes`,
    `Availability ${S.pct(c.avail)}, utilisation ${S.pct(c.util)}`,
    `Safety items: ${c.safety}${S.report.blast.fired ? `. Blast ${S.report.blast.shot} fired at ${S.report.blast.time}` : ''}`,
    S.report.handover.notes ? `\nComments: ${S.report.handover.notes}` : '',
  ].filter(Boolean).join('\n');
}

$('btnExport').onclick = () => exportXlsx(false);
$('btnExport2').onclick = () => exportXlsx(false);
$('btnFinal').onclick = () => exportXlsx(true);
window.ShiftExport = exportXlsx;
$('btnCopy').onclick = async () => {
  try { await navigator.clipboard.writeText(summaryText()); $('exportMsg').textContent = 'Summary copied. Paste it into an email or a message.'; }
  catch { $('exportMsg').textContent = 'Copying is blocked here. Select the summary in the export file instead.'; }
};
$('btnEmail').onclick = () => {
  const d = S.report.details, to = (S.settings.email || '').replace(/\s/g, '');
  const subject = `Production Supervisor's Report ${d.date} - ${d.shift} Shift${d.pit ? ' - ' + d.pit : ''}`;
  const bodyText = `Hi all,\n\nPlease find attached the ${d.date} ${d.shift.toLowerCase()} shift production report${d.pit ? ' for ' + d.pit : ''}.\n\n${summaryText()}\n\n${d.supervisor || ''}`;
  const href = `mailto:${encodeURIComponent(to).replace(/%2C/g, ',')}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(bodyText)}`;
  const a = document.createElement('a'); a.href = href; a.target = '_top'; a.click();
  $('exportMsg').textContent = `Your email app should open with the subject and summary filled in${to ? ` for ${to}` : ''}. Attach the Excel file before sending. If nothing opened, use Copy summary instead.`;
};
}
