/* Builds the Excel workbook with ExcelJS, then offers it as a download.
   Totals in the workbook are live Excel formulas, so anyone can edit a number and the sheet recalculates. */
{
const S = window.Shift;
const $ = id => document.getElementById(id);
const HEAD = 'FF1C2340', SEAL = 'FFC0462E', PAPER = 'FFF3E6D8';
const thin = { style: 'thin', color: { argb: 'FFD9DDE2' } };
const border = { top: thin, left: thin, bottom: thin, right: thin };

// claude.ai previews need the downloads capability; on GitHub Pages a normal link download is used
let dl = null;
window.claude?.use?.('downloads').then(d => { dl = d; }).catch(() => {});

const fileName = () => {
  const r = S.report.details, site = S.settings.site;
  const parts = ['Shift Report', r.date || 'undated', `${r.shift || ''} Shift`.trim(), r.pit, site].filter(Boolean);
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
function title(ws, text, sub) {
  ws.getCell('A1').value = text;
  ws.getCell('A1').font = { bold: true, size: 16, color: { argb: HEAD } };
  ws.getCell('A2').value = sub;
  ws.getCell('A2').font = { color: { argb: 'FF4F5A66' } };
}
const n = v => (v === '' || v == null || !isFinite(parseFloat(v))) ? null : parseFloat(v);
const f = (formula, result) => ({ formula, result: Number.isFinite(result) ? result : undefined });
const totalRow = (ws, row) => { ws.getRow(row).font = { bold: true }; ws.getRow(row).eachCell(c => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PAPER } }; }); };

async function build() {
  const R = S.report, ST = S.settings, c = S.calc(), d = R.details;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Shift report'; wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;
  const sub = [ST.site, d.pit, d.date, `${d.shift} shift`, d.supervisor && `Supervisor: ${d.supervisor}`].filter(Boolean).join('  ·  ');

  /* ---- Production ---- */
  const wp = wb.addWorksheet('Production', { views: [{ state: 'frozen', ySplit: 4 }] });
  title(wp, 'Production', sub);
  header(wp, 4, ['Excavator', 'Material', 'Source', 'Destination', 'Truck type', 'Loads', 'BCM per load', 'BCM', 'Density (t/BCM)', 'Tonnes']);
  c.prod.forEach((p, i) => {
    const r = 5 + i;
    wp.getRow(r).values = [p.digger, p.material, p.source, p.dest, p.truck, n(p.loads), p.bcmPer || null, f(`F${r}*G${r}`, p.bcm), p.sg || null, f(`H${r}*I${r}`, p.t)];
  });
  const pEnd = 4 + Math.max(c.prod.length, 1), pTot = pEnd + 1;
  wp.getRow(pTot).values = ['Total', null, null, null, null, f(`SUM(F5:F${pEnd})`, c.loads), null, f(`SUM(H5:H${pEnd})`, c.bcm), null, f(`SUM(J5:J${pEnd})`, c.tonnes)];
  totalRow(wp, pTot); body(wp, 5, pTot, 10);
  ['F', 'H', 'J'].forEach(k => wp.getColumn(k).numFmt = '#,##0');
  wp.getColumn('G').numFmt = '0.0'; wp.getColumn('I').numFmt = '0.00';
  [12, 12, 14, 20, 12, 9, 12, 11, 14, 11].forEach((w, i) => wp.getColumn(i + 1).width = w);

  /* ---- Delays (before Equipment, which references it) ---- */
  const wd = wb.addWorksheet('Delays', { views: [{ state: 'frozen', ySplit: 4 }] });
  title(wd, 'Delays and breakdowns', sub);
  header(wd, 4, ['Unit', 'Code', 'Description', 'Category', 'Start', 'Minutes', 'Comment']);
  R.delays.forEach((x, i) => { wd.getRow(5 + i).values = [x.unit, x.code, S.delayName(x.code), S.delayCat(x.code), x.start, n(x.minutes), x.comment]; });
  const dEnd = 4 + Math.max(R.delays.length, 1), dTot = dEnd + 1;
  const dMins = R.delays.reduce((a, x) => a + S.num(x.minutes), 0);
  wd.getRow(dTot).values = ['Total', null, null, null, null, f(`SUM(F5:F${dEnd})`, dMins), null];
  totalRow(wd, dTot); body(wd, 5, dTot, 7);
  [10, 7, 24, 10, 8, 9, 46].forEach((w, i) => wd.getColumn(i + 1).width = w);
  wd.getColumn('G').alignment = { wrapText: true, vertical: 'top' };

  /* ---- Equipment ---- */
  const we = wb.addWorksheet('Equipment', { views: [{ state: 'frozen', ySplit: 5 }] });
  title(we, 'Equipment hours, availability and utilisation', sub);
  we.getCell('A3').value = 'Shift length (hrs)'; we.getCell('B3').value = c.H; we.getCell('B3').font = { bold: true };
  header(we, 5, ['Unit', 'Type', 'Operator', 'SMU start', 'SMU end', 'Operating hrs', 'Down hrs', 'Standby hrs', 'Availability', 'Utilisation']);
  c.equip.forEach((e, i) => {
    const r = 6 + i, dr = `Delays!$A$5:$A$${dEnd}`, cat = `Delays!$D$5:$D$${dEnd}`, mins = `Delays!$F$5:$F$${dEnd}`;
    we.getRow(r).values = [e.unit, e.type, e.operator, n(e.smuStart), n(e.smuEnd),
      f(`MAX(0,E${r}-D${r})`, e.op),
      f(`SUMIFS(${mins},${dr},A${r},${cat},"Down")/60`, e.down),
      f(`SUMIFS(${mins},${dr},A${r},${cat},"Standby")/60`, e.standby),
      f(`($B$3-G${r})/$B$3`, e.avail),
      f(`IF($B$3-G${r}>0,F${r}/($B$3-G${r}),"")`, e.util)];
  });
  const eEnd = 5 + Math.max(c.equip.length, 1), eTot = eEnd + 1;
  we.getRow(eTot).values = ['Average', null, null, null, null, f(`SUM(F6:F${eEnd})`, c.equip.reduce((a, e) => a + e.op, 0)), f(`SUM(G6:G${eEnd})`, c.equip.reduce((a, e) => a + e.down, 0)), f(`SUM(H6:H${eEnd})`, c.equip.reduce((a, e) => a + e.standby, 0)), f(`IFERROR(AVERAGE(I6:I${eEnd}),"")`, c.avail), f(`IFERROR(AVERAGE(J6:J${eEnd}),"")`, c.util)];
  totalRow(we, eTot); body(we, 6, eTot, 10);
  ['D', 'E'].forEach(k => we.getColumn(k).numFmt = '#,##0.0');
  ['F', 'G', 'H'].forEach(k => we.getColumn(k).numFmt = '0.0');
  ['I', 'J'].forEach(k => we.getColumn(k).numFmt = '0%');
  [10, 12, 14, 11, 11, 13, 10, 12, 12, 12].forEach((w, i) => we.getColumn(i + 1).width = w);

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
  c.drill.forEach((x, i) => { const r = 5 + i; wdb.getRow(r).values = [x.rig, x.pattern, n(x.holes), n(x.metres), n(x.hours), f(`IF(E${r}>0,D${r}/E${r},"")`, x.mph)]; });
  const drEnd = 4 + Math.max(c.drill.length, 1), drTot = drEnd + 1;
  wdb.getRow(drTot).values = ['Total', null, f(`SUM(C5:C${drEnd})`, c.holes), f(`SUM(D5:D${drEnd})`, c.metres), f(`SUM(E5:E${drEnd})`, c.drill.reduce((a, x) => a + S.num(x.hours), 0)), null];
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
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: SEAL } } });
  title(sm, 'Shift production report', sub);
  const info = [['Site', ST.site], ['Pit or area', d.pit], ['Date', d.date ? new Date(d.date + 'T00:00') : null], ['Shift', d.shift], ['Shift times', [d.start, d.end].filter(Boolean).join(' to ')], ['Supervisor', d.supervisor], ['Crew', d.crew], ['Weather', d.weather]];
  info.forEach(([k, v], i) => { sm.getCell(4 + i, 1).value = k; sm.getCell(4 + i, 1).font = { bold: true }; sm.getCell(4 + i, 2).value = v; });
  sm.getCell('B6').numFmt = 'ddd d mmm yyyy'; sm.getCell('B6').alignment = { horizontal: 'left' };
  const k0 = 14;
  header(sm, k0, ['Measure', 'Actual', 'Target', 'Variance']);
  const tgt = S.num(ST.bcmTarget) || null;
  const kp = [
    ['BCM moved', f(`Production!H${pTot}`, c.bcm), tgt, tgt ? f(`B${k0 + 1}-C${k0 + 1}`, c.bcm - tgt) : null, '#,##0'],
    ['Truck loads', f(`Production!F${pTot}`, c.loads), null, null, '#,##0'],
    ['Tonnes moved', f(`Production!J${pTot}`, c.tonnes), null, null, '#,##0'],
    ['Metres drilled', f(`'Drill & Blast'!D${drTot}`, c.metres), null, null, '#,##0'],
    ['Holes drilled', f(`'Drill & Blast'!C${drTot}`, c.holes), null, null, '#,##0'],
    ['Average availability', f(`Equipment!I${eTot}`, c.avail), null, null, '0%'],
    ['Average utilisation', f(`Equipment!J${eTot}`, c.util), null, null, '0%'],
    ['Delay minutes', f(`Delays!F${dTot}`, dMins), null, null, '#,##0'],
    ['Crew on shift', R.personnel.length ? `${R.personnel.filter(x => x.present).length} of ${R.personnel.length}` : 'Not recorded', null, null, '@'],
    ['Safety items logged', R.safety.items.length, null, null, '0'],
    ['Blast fired', b.fired ? `Yes (${b.shot || 'shot'})` : 'No', null, null, '@'],
  ];
  kp.forEach(([label, a, t, v, fm], i) => {
    const r = k0 + 1 + i;
    sm.getRow(r).values = [label, a, t, v];
    ['B', 'C', 'D'].forEach(col => sm.getCell(`${col}${r}`).numFmt = fm);
  });
  body(sm, k0 + 1, k0 + kp.length, 4);
  if (tgt) sm.getCell(`D${k0 + 1}`).font = { bold: true, color: { argb: c.bcm >= tgt ? 'FF1D6B3A' : 'FFB3261E' } };
  sm.getCell(k0 + kp.length + 2, 1).value = 'Totals link to the other tabs, so a change there updates this page.';
  sm.getCell(k0 + kp.length + 2, 1).font = { italic: true, color: { argb: 'FF4F5A66' } };
  [24, 16, 14, 14].forEach((w, i) => sm.getColumn(i + 1).width = w);

  /* ---- Flat data tabs for Power BI ---- */
  const base = [d.date ? new Date(d.date + 'T00:00') : null, d.shift, ST.site, d.pit, d.supervisor];
  const baseCols = ['Date', 'Shift', 'Site', 'Pit', 'Supervisor'].map(name => ({ name, filterButton: true }));
  const dp = wb.addWorksheet('Data_Production');
  dp.addTable({ name: 'ProductionData', ref: 'A1', style: { theme: 'TableStyleMedium15', showRowStripes: true },
    columns: [...baseCols, ...['Excavator', 'Material', 'Source', 'Destination', 'TruckType', 'Loads', 'BCM', 'Tonnes'].map(name => ({ name, filterButton: true }))],
    rows: c.prod.length ? c.prod.map(p => [...base, p.digger, p.material, p.source, p.dest, p.truck, S.num(p.loads), Math.round(p.bcm), Math.round(p.t)]) : [[...base, '', '', '', '', '', 0, 0, 0]] });
  const de = wb.addWorksheet('Data_Equipment');
  de.addTable({ name: 'EquipmentData', ref: 'A1', style: { theme: 'TableStyleMedium15', showRowStripes: true },
    columns: [...baseCols, ...['Unit', 'Type', 'OperatingHrs', 'DownHrs', 'StandbyHrs', 'Availability', 'Utilisation'].map(name => ({ name, filterButton: true }))],
    rows: c.equip.length ? c.equip.map(e => [...base, e.unit, e.type, +e.op.toFixed(2), +e.down.toFixed(2), +e.standby.toFixed(2), +e.avail.toFixed(4), isFinite(e.util) ? +e.util.toFixed(4) : null]) : [[...base, '', '', 0, 0, 0, null, null]] });
  [dp, de].forEach(w => { w.getColumn(1).numFmt = 'yyyy-mm-dd'; w.columns.forEach(col => { col.width = 14; }); });

  // Summary first, then the report sections in reading order, data tabs last
  const order = ['Summary', 'Safety', 'Crew', 'Production', 'Equipment', 'Delays', 'Drill & Blast', 'Handover', 'Data_Production', 'Data_Equipment'];
  order.forEach((name, i) => { wb.getWorksheet(name).orderNo = i; });
  // hidden copy of the form, so Open a saved report can carry on from this file
  const wa = wb.addWorksheet('_app', { state: 'veryHidden' });
  const json = JSON.stringify({ app: 'shift-report', v: 1, report: R, settings: ST });
  for (let i = 0, r = 1; i < json.length; i += 30000, r++) wa.getCell(r, 1).value = json.slice(i, i + 30000);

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

async function exportXlsx() {
  const msg = $('exportMsg');
  if (!window.ExcelJS) { msg.textContent = 'The Excel library is still loading. Try again in a moment.'; return; }
  msg.textContent = 'Building the workbook…';
  try {
    const wb = await build();
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const name = fileName();
    await saveBlob(name, blob);
    msg.textContent = `Saved ${name}. Attach it to your email or drop it in the shared drive.`;
  } catch (e) {
    msg.textContent = e?.code === 'declined' ? 'Download cancelled.' : `Could not save the file (${e?.message || e}).`;
  }
}

function summaryText() {
  const c = S.calc(), d = S.report.details, ST = S.settings;
  return [
    `${ST.site ? ST.site + ' ' : ''}${d.pit ? d.pit + ' ' : ''}shift report, ${d.date} ${d.shift} shift (supervisor ${d.supervisor || 'not set'})`,
    `BCM moved: ${S.fmt(c.bcm)}${c.target ? ` of ${S.fmt(c.target)} target (${S.pct(c.bcm / c.target)})` : ''}`,
    `Truck loads: ${S.fmt(c.loads)}, tonnes: ${S.fmt(c.tonnes)}`,
    `Metres drilled: ${S.fmt(c.metres)} from ${S.fmt(c.holes)} holes`,
    `Availability ${S.pct(c.avail)}, utilisation ${S.pct(c.util)}`,
    `Safety items: ${c.safety}${S.report.blast.fired ? `. Blast ${S.report.blast.shot} fired at ${S.report.blast.time}` : ''}`,
    S.report.handover.notes ? `\nComments: ${S.report.handover.notes}` : '',
  ].filter(Boolean).join('\n');
}

$('btnExport').onclick = exportXlsx;
$('btnExport2').onclick = exportXlsx;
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
