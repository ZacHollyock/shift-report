/* Site setup file: save the site's pits, fleet, crews and factors as an Excel workbook,
   and read one back. The workbook is plain enough to edit straight in Excel. */
{
const HEAD = 'FF1F3A5F';
const CAP = { manual: 'Manual', fms: 'FMS', none: 'Not captured' };
const capOf = v => /fms|fleet/i.test(v) ? 'fms' : /not|none|skip/i.test(v) ? 'none' : 'manual';
const SHEETS = {
  Pits: ['Pit or area'],
  Fleet: ['Unit', 'Type', 'Make and model'],
  Crews: ['Crew', 'Name', 'Role'],
  Trucks: ['Truck type', 'Material', 'BCM per load'],
  Materials: ['Material', 'Density (t per BCM)'],
};

function sheet(wb, name, headers, rows, widths) {
  const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.addRow(headers);
  ws.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEAD } }; });
  rows.forEach(r => ws.addRow(r));
  (widths || headers.map(() => 22)).forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  return ws;
}

async function save(st) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Shift report';
  const site = sheet(wb, 'Site', ['Setting', 'Value'], [
    ['Site name', st.site || ''], ['Shift length (hours)', Number(st.shiftHours) || 12],
    ['BCM target per shift', Number(st.bcmTarget) || 0], ['Send reports to (email)', st.email || ''],
    ['Production capture', CAP[st.capture?.production] || 'Manual'], ['Equipment hours capture', CAP[st.capture?.equipment] || 'Manual'], ['Delays capture', CAP[st.capture?.delays] || 'Manual'],
  ], [26, 40]);
  site.getCell('D1').value = 'How to use this file';
  site.getCell('D1').font = { bold: true };
  ['Upload it in the Shift report app (Site setup or the banner on the report) to load this site.',
   'You can edit any tab here in Excel. Keep the headings in row 1 as they are.',
   'On Crews, put one person per row with their crew name in the first column.',
   'Capture can be Manual, FMS or Not captured. On Trucks, leave Material blank for a factor that covers all materials.']
    .forEach((t, i) => { site.getCell(2 + i, 4).value = t; });
  site.getColumn(4).width = 90;
  sheet(wb, 'Pits', SHEETS.Pits, st.pits.filter(x => x.name).map(x => [x.name]), [28]);
  sheet(wb, 'Fleet', SHEETS.Fleet, st.fleet.filter(x => x.unit).map(x => [x.unit, x.type || '', x.model || '']), [12, 16, 26]);
  sheet(wb, 'Crews', SHEETS.Crews, st.crews.flatMap(c => c.people.filter(p => p.name).map(p => [c.name, p.name, p.role || ''])), [14, 24, 24]);
  sheet(wb, 'Trucks', SHEETS.Trucks, st.trucks.filter(x => x.type).map(x => [x.type, x.material || '', has(x.bcm) ? Number(x.bcm) : null]), [18, 16, 14]);
  sheet(wb, 'Materials', SHEETS.Materials, st.materials.filter(x => x.name).map(x => [x.name, Number(x.sg) || 0]), [18, 20]);
  const buf = await wb.xlsx.writeBuffer();
  const name = `Site setup - ${(st.site || 'My site').replace(/[\\/:*?"<>|]+/g, '').trim()}.xlsx`;
  await window.ShiftSaveBlob(name, new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  return name;
}

const text = c => String(c?.text ?? '').trim();
const has = v => v !== '' && v != null && isFinite(parseFloat(v));
function rowsOf(wb, name) {
  const ws = wb.worksheets.find(w => w.name.trim().toLowerCase() === name.toLowerCase());
  if (!ws) return [];
  const out = [];
  ws.eachRow((row, i) => { if (i > 1) { const vals = []; for (let c = 1; c <= 4; c++) vals.push(text(row.getCell(c))); if (vals.some(Boolean)) out.push(vals); } });
  return out;
}

async function read(file) {
  if (!window.ExcelJS) throw new Error('the Excel library is still loading');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await file.arrayBuffer());
  const names = wb.worksheets.map(w => w.name.trim().toLowerCase());
  if (!['pits', 'fleet', 'crews'].some(n => names.includes(n))) throw new Error('it has no Pits, Fleet or Crews tab');
  const st = window.Shift.defaultSettings();
  rowsOf(wb, 'Site').forEach(([k, v]) => {
    const key = k.toLowerCase();
    if (key.startsWith('site')) st.site = v;
    else if (key.startsWith('production')) st.capture.production = capOf(v);
    else if (key.startsWith('equipment')) st.capture.equipment = capOf(v);
    else if (key.startsWith('delay')) st.capture.delays = capOf(v);
    else if (key.startsWith('shift')) st.shiftHours = parseFloat(v) || 12;
    else if (key.startsWith('bcm')) st.bcmTarget = parseFloat(v) || 0;
    else if (key.includes('email')) st.email = v;
  });
  st.pits = rowsOf(wb, 'Pits').map(([name]) => ({ name })).filter(x => x.name);
  st.fleet = rowsOf(wb, 'Fleet').map(([unit, type, model]) => ({ unit, type: type || 'Other', model })).filter(x => x.unit);
  const crews = [];
  rowsOf(wb, 'Crews').forEach(([crew, name, role]) => {
    if (!crew || !name) return;
    let c = crews.find(x => x.name === crew);
    if (!c) crews.push(c = { name: crew, people: [] });
    c.people.push({ name, role });
  });
  st.crews = crews;
  const tHead = (wb.worksheets.find(w => w.name.trim().toLowerCase() === 'trucks')?.getRow(1).getCell(2).text || '').toLowerCase();
  const trucks = rowsOf(wb, 'Trucks').map(r => tHead.startsWith('material') ? { type: r[0], material: r[1], bcm: has(r[2]) ? parseFloat(r[2]) : '' } : { type: r[0], material: '', bcm: has(r[1]) ? parseFloat(r[1]) : '' }).filter(x => x.type);
  if (trucks.length) st.trucks = trucks;
  const mats = rowsOf(wb, 'Materials').map(([name, sg]) => ({ name, sg: parseFloat(sg) || 0 })).filter(x => x.name);
  if (mats.length) st.materials = mats;
  return st;
}

window.ShiftSetupIO = { save, read };

/* reads a report workbook exported by this app back into the form */
async function readReport(file) {
  if (!window.ExcelJS) throw new Error('the Excel library is still loading');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await file.arrayBuffer());
  const ws = wb.getWorksheet('_app');
  if (!ws) throw new Error('it has no saved form inside');
  let json = '';
  ws.eachRow(row => { json += String(row.getCell(1).value ?? ''); });
  const data = JSON.parse(json);
  if (data.app !== 'shift-report' || !data.report) throw new Error('it was not made by this app');
  return data;
}
window.ShiftReportIO = { read: readReport };
}
