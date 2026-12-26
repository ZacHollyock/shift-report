/* Shift report: form, autosave and live totals.
   All data stays in this browser (localStorage). export.js builds the Excel file. */
{
const KEY = 'shiftReport.report.v1';
const SKEY = 'shiftReport.settings.v1';

const DELAY_CODES = [
  ['BD', 'Breakdown', 'Down'],
  ['PM', 'Planned maintenance', 'Down'],
  ['WX', 'Weather', 'Standby'],
  ['BL', 'Blast clearance', 'Standby'],
  ['CR', 'Crib break', 'Standby'],
  ['SC', 'Shift change', 'Standby'],
  ['NO', 'No operator', 'Standby'],
  ['WT', 'Waiting on truck or loader', 'Standby'],
  ['OT', 'Other', 'Standby'],
];
const EQUIP_TYPES = ['Excavator', 'Loader', 'Truck', 'Drill', 'Dozer', 'Grader', 'Water cart', 'Other'];
const SAFETY_TYPES = ['Hazard', 'Near miss', 'First aid', 'Incident'];
const WEATHER = ['Fine', 'Hot', 'Windy', 'Dusty', 'Rain', 'Storm', 'Fog'];

const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };

const defaultSettings = () => ({
  site: '', shiftHours: 12, bcmTarget: 0, email: '',
  trucks: [{ type: 'CAT 777', bcm: 35 }, { type: 'CAT 785', bcm: 50 }, { type: 'CAT 789', bcm: 70 }],
  materials: [{ name: 'Ore', sg: 2.7 }, { name: 'Low grade', sg: 2.6 }, { name: 'Waste', sg: 2.4 }, { name: 'Topsoil', sg: 1.8 }],
});

const blank = () => ({
  v: 1,
  details: { date: today(), shift: 'Day', pit: '', supervisor: '', crew: '', weather: 'Fine', start: '06:00', end: '18:00' },
  safety: { prestart: false, toolbox: '', items: [] },
  production: [], equipment: [], delays: [], drill: [],
  blast: { fired: false, shot: '', time: '', bcm: '' },
  handover: { notes: '', next: '' },
  updated: null,
});

const load = (k, fallback) => { try { const v = JSON.parse(localStorage.getItem(k)); return v || fallback(); } catch { return fallback(); } };
let report = load(KEY, blank);
let settings = Object.assign(defaultSettings(), load(SKEY, defaultSettings));
// fill in any keys added in later versions
report = Object.assign(blank(), report);

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const num = v => { const n = parseFloat(v); return isFinite(n) ? n : 0; };
const fmt = (n, d = 0) => Number(n).toLocaleString('en-AU', { maximumFractionDigits: d, minimumFractionDigits: d });
const pct = n => isFinite(n) ? `${Math.round(n * 100)}%` : '–';

/* ---------- calculations (shared with export.js) ---------- */
const truckBcm = t => num(settings.trucks.find(x => x.type === t)?.bcm);
const matSg = m => num(settings.materials.find(x => x.name === m)?.sg);
const delayCat = code => DELAY_CODES.find(c => c[0] === code)?.[2] || 'Standby';
const delayName = code => DELAY_CODES.find(c => c[0] === code)?.[1] || '';

function calc() {
  const H = num(settings.shiftHours) || 12;
  const prod = report.production.map(r => {
    const bcmPer = truckBcm(r.truck), bcm = num(r.loads) * bcmPer, sg = matSg(r.material);
    return { ...r, bcmPer, bcm, sg, t: bcm * sg };
  });
  const equip = report.equipment.map(r => {
    const op = Math.max(0, num(r.smuEnd) - num(r.smuStart));
    const mins = cat => report.delays.filter(d => d.unit && d.unit === r.unit && delayCat(d.code) === cat).reduce((a, d) => a + num(d.minutes), 0);
    const down = mins('Down') / 60, standby = mins('Standby') / 60;
    const avail = (H - down) / H, util = (H - down) > 0 ? op / (H - down) : NaN;
    return { ...r, op, down, standby, avail, util, smuBad: r.smuStart !== '' && r.smuEnd !== '' && num(r.smuEnd) < num(r.smuStart), overHours: op > H };
  });
  const drill = report.drill.map(r => ({ ...r, mph: num(r.hours) > 0 ? num(r.metres) / num(r.hours) : NaN }));
  const sum = (a, k) => a.reduce((s, r) => s + num(r[k]), 0);
  const withAvail = equip.filter(e => e.unit);
  return {
    H, prod, equip, drill,
    loads: sum(prod, 'loads'), bcm: sum(prod, 'bcm'), tonnes: sum(prod, 't'),
    oreT: prod.filter(p => /ore|low/i.test(p.material || '')).reduce((s, p) => s + p.t, 0),
    metres: sum(drill, 'metres'), holes: sum(drill, 'holes'),
    safety: report.safety.items.length,
    incidents: report.safety.items.filter(i => i.type === 'Incident' || i.type === 'First aid').length,
    avail: withAvail.length ? withAvail.reduce((s, e) => s + e.avail, 0) / withAvail.length : NaN,
    util: withAvail.filter(e => isFinite(e.util)).length ? withAvail.filter(e => isFinite(e.util)).reduce((s, e) => s + e.util, 0) / withAvail.filter(e => isFinite(e.util)).length : NaN,
    target: num(settings.bcmTarget),
  };
}

/* ---------- field builders ---------- */
const opts = (list, val, blankLabel) => (blankLabel !== undefined ? `<option value="">${esc(blankLabel)}</option>` : '') +
  list.map(o => { const [v, l] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(v)}"${String(v) === String(val) ? ' selected' : ''}>${esc(l)}</option>`; }).join('');

// path is like "details.date" or "production.2.loads" or "@settings.site"
const field = (label, path, val, type = 'text', extra = '') => {
  const id = 'f-' + path.replace(/[.@]/g, '-');
  if (type === 'textarea') return `<label class="wide" for="${id}">${label}<textarea id="${id}" data-p="${path}" ${extra}>${esc(val)}</textarea></label>`;
  if (type === 'check') return `<label class="check" for="${id}"><input type="checkbox" id="${id}" data-p="${path}"${val ? ' checked' : ''} ${extra}>${label}</label>`;
  const im = type === 'number' ? ' inputmode="decimal" step="any"' : '';
  return `<label for="${id}">${label}<input id="${id}" type="${type}" data-p="${path}" value="${esc(val)}"${im} ${extra}></label>`;
};
const select = (label, path, val, list, blankLabel) => {
  const id = 'f-' + path.replace(/[.@]/g, '-');
  return `<label for="${id}">${label}<select id="${id}" data-p="${path}">${opts(list, val, blankLabel)}</select></label>`;
};
const out = (label, key) => `<div class="calc">${label}<output data-c="${key}">–</output></div>`;
const del = (list, i) => `<button type="button" class="del" data-del="${list}" data-i="${i}" aria-label="Remove line">Remove</button>`;
const empty = t => `<p class="empty">${t}</p>`;

/* ---------- render ---------- */
function renderDetails() {
  const d = report.details;
  $('detailsBody').innerHTML = [
    field('Date', 'details.date', d.date, 'date', 'required'),
    select('Shift', 'details.shift', d.shift, ['Day', 'Night']),
    field('Pit or area', 'details.pit', d.pit, 'text', 'placeholder="e.g. Pit 3"'),
    field('Supervisor', 'details.supervisor', d.supervisor, 'text', 'autocomplete="name" required'),
    field('Crew', 'details.crew', d.crew, 'text', 'placeholder="e.g. B crew"'),
    select('Weather', 'details.weather', d.weather, WEATHER),
    field('Shift start', 'details.start', d.start, 'time'),
    field('Shift end', 'details.end', d.end, 'time'),
  ].join('');
}
function renderSafety() {
  const s = report.safety;
  $('safetyBody').innerHTML = field('Pre-start meeting held and signed', 'safety.prestart', s.prestart, 'check') +
    field('Toolbox topic', 'safety.toolbox', s.toolbox, 'text', 'placeholder="e.g. Working near the crest"');
  $('safetyList').innerHTML = s.items.length ? s.items.map((r, i) => `<div class="row">
      ${select('Type', `safety.items.${i}.type`, r.type, SAFETY_TYPES)}
      ${field('Time', `safety.items.${i}.time`, r.time, 'time')}
      ${field('What happened', `safety.items.${i}.desc`, r.desc)}
      ${field('Action taken', `safety.items.${i}.action`, r.action)}
      ${field('Reported to', `safety.items.${i}.reported`, r.reported)}
      ${del('safety.items', i)}</div>`).join('') : empty('Nothing logged. Add an item if anything came up this shift.');
}
function renderProduction() {
  const units = report.equipment.filter(e => /Excavator|Loader/.test(e.type)).map(e => e.unit).filter(Boolean);
  $('productionList').innerHTML = report.production.length ? report.production.map((r, i) => `<div class="row">
      ${units.length ? select('Excavator', `production.${i}.digger`, r.digger, units, 'Pick a unit') : field('Excavator', `production.${i}.digger`, r.digger, 'text', 'placeholder="e.g. EX01"')}
      ${select('Material', `production.${i}.material`, r.material, settings.materials.map(m => m.name), 'Pick')}
      ${field('Source (block)', `production.${i}.source`, r.source)}
      ${field('Destination', `production.${i}.dest`, r.dest, 'text', 'list="destList"')}
      ${select('Truck type', `production.${i}.truck`, r.truck, settings.trucks.map(t => t.type), 'Pick')}
      ${field('Loads', `production.${i}.loads`, r.loads, 'number', 'min="0"')}
      ${out('BCM', `p${i}bcm`)}${out('Tonnes', `p${i}t`)}
      ${del('production', i)}</div>`).join('') + `<datalist id="destList">${opts(['ROM pad', 'Crusher', 'Waste dump', 'Low grade stockpile', 'Topsoil stockpile'])}</datalist>`
    : empty('No loads yet. Add a line for each excavator and material.');
}
function renderEquipment() {
  $('equipmentList').innerHTML = report.equipment.length ? report.equipment.map((r, i) => `<div class="row">
      ${field('Unit', `equipment.${i}.unit`, r.unit, 'text', 'placeholder="e.g. EX01"')}
      ${select('Type', `equipment.${i}.type`, r.type, EQUIP_TYPES)}
      ${field('Operator', `equipment.${i}.operator`, r.operator)}
      ${field('SMU start', `equipment.${i}.smuStart`, r.smuStart, 'number')}
      ${field('SMU end', `equipment.${i}.smuEnd`, r.smuEnd, 'number')}
      ${out('Operating hrs', `e${i}op`)}${out('Availability', `e${i}av`)}${out('Utilisation', `e${i}ut`)}
      ${del('equipment', i)}</div>`).join('') : empty('No units yet. Add each piece of equipment that worked this shift.');
  const units = report.equipment.map(e => e.unit).filter(Boolean);
  $('delayList').innerHTML = report.delays.length ? report.delays.map((r, i) => `<div class="row">
      ${select('Unit', `delays.${i}.unit`, r.unit, units, 'Pick a unit')}
      ${select('Delay code', `delays.${i}.code`, r.code, DELAY_CODES.map(c => [c[0], `${c[0]} · ${c[1]}`]))}
      ${field('Start', `delays.${i}.start`, r.start, 'time')}
      ${field('Minutes', `delays.${i}.minutes`, r.minutes, 'number', 'min="0"')}
      ${field('Comment', `delays.${i}.comment`, r.comment)}
      ${del('delays', i)}</div>`).join('') : empty('No delays logged.');
}
function renderDrill() {
  $('drillList').innerHTML = report.drill.length ? report.drill.map((r, i) => `<div class="row">
      ${field('Rig', `drill.${i}.rig`, r.rig, 'text', 'placeholder="e.g. DR02"')}
      ${field('Pattern', `drill.${i}.pattern`, r.pattern)}
      ${field('Holes', `drill.${i}.holes`, r.holes, 'number', 'min="0"')}
      ${field('Metres', `drill.${i}.metres`, r.metres, 'number', 'min="0"')}
      ${field('Drill hours', `drill.${i}.hours`, r.hours, 'number', 'min="0"')}
      ${out('Metres per hour', `d${i}mph`)}
      ${del('drill', i)}</div>`).join('') : empty('No drilling this shift.');
  const b = report.blast;
  $('blastBody').innerHTML = field('Blast fired this shift', 'blast.fired', b.fired, 'check') +
    field('Shot number', 'blast.shot', b.shot) + field('Time fired', 'blast.time', b.time, 'time') +
    field('Design BCM', 'blast.bcm', b.bcm, 'number', 'min="0"');
}
function renderHandover() {
  const h = report.handover;
  $('handoverBody').innerHTML = field('Shift comments', 'handover.notes', h.notes, 'textarea', 'placeholder="How the shift went, what held things up, anything the superintendent should know"') +
    field('For the next shift', 'handover.next', h.next, 'textarea', 'placeholder="Where each digger is, what is set up, what to watch for"');
}
function renderSettings() {
  $('settingsBody').innerHTML = field('Site name', '@settings.site', settings.site, 'text', 'placeholder="e.g. Iron Wattle"') +
    field('Shift length (hours)', '@settings.shiftHours', settings.shiftHours, 'number', 'min="1" max="24"') +
    field('BCM target per shift', '@settings.bcmTarget', settings.bcmTarget, 'number', 'min="0"') +
    field('Send reports to (email)', '@settings.email', settings.email, 'email', 'placeholder="Separate addresses with commas"');
  $('truckList').innerHTML = settings.trucks.map((r, i) => `<div class="row">
      ${field('Truck type', `@settings.trucks.${i}.type`, r.type)}
      ${field('BCM per load', `@settings.trucks.${i}.bcm`, r.bcm, 'number', 'min="0"')}
      ${del('@settings.trucks', i)}</div>`).join('');
  $('materialList').innerHTML = settings.materials.map((r, i) => `<div class="row">
      ${field('Material', `@settings.materials.${i}.name`, r.name)}
      ${field('Density (t per BCM)', `@settings.materials.${i}.sg`, r.sg, 'number', 'min="0"')}
      ${del('@settings.materials', i)}</div>`).join('');
}
function renderAll() {
  renderDetails(); renderSafety(); renderProduction(); renderEquipment(); renderDrill(); renderHandover();
  update();
}

/* ---------- live totals ---------- */
function update() {
  const c = calc();
  const setOut = (k, v) => { const o = document.querySelector(`[data-c="${k}"]`); if (o) o.textContent = v; };
  c.prod.forEach((p, i) => { setOut(`p${i}bcm`, fmt(p.bcm)); setOut(`p${i}t`, fmt(p.t)); });
  c.equip.forEach((e, i) => {
    setOut(`e${i}op`, fmt(e.op, 1)); setOut(`e${i}av`, pct(e.avail)); setOut(`e${i}ut`, pct(e.util));
    const end = $(`f-equipment-${i}-smuEnd`); if (end) end.classList.toggle('bad', e.smuBad || e.overHours);
  });
  c.drill.forEach((d, i) => setOut(`d${i}mph`, isFinite(d.mph) ? fmt(d.mph, 1) : '–'));

  const share = c.target ? c.bcm / c.target : NaN;
  $('kpis').innerHTML = `
    <div class="kpi main"><span>BCM moved${c.target ? ` · target ${fmt(c.target)}` : ''}</span><b>${fmt(c.bcm)}</b>
      ${c.target ? `<div class="meter" role="img" aria-label="${pct(share)} of target"><i style="width:${Math.min(100, share * 100)}%"></i></div><span>${pct(share)} of target</span>` : '<span>Set a target in Site settings to track progress</span>'}</div>
    <div class="kpi"><span>Truck loads</span><b>${fmt(c.loads)}</b></div>
    <div class="kpi"><span>Tonnes</span><b>${fmt(c.tonnes)}</b></div>
    <div class="kpi"><span>Metres drilled</span><b>${fmt(c.metres)}</b></div>
    <div class="kpi"><span>Availability</span><b>${pct(c.avail)}</b></div>
    <div class="kpi"><span>Utilisation</span><b>${pct(c.util)}</b></div>
    <div class="kpi"><span>Safety items</span><b>${c.safety}</b></div>`;
  $('barStats').innerHTML = `<span>BCM <b>${fmt(c.bcm)}</b></span><span>Loads <b>${fmt(c.loads)}</b></span><span>Tonnes <b>${fmt(c.tonnes)}</b></span><span>Metres <b>${fmt(c.metres)}</b></span>`;
  const d = report.details;
  $('headline').textContent = [settings.site, d.pit, d.date && new Date(d.date + 'T00:00').toLocaleDateString('en-AU', { weekday: 'short', day: 'numeric', month: 'short' }), d.shift && d.shift + ' shift'].filter(Boolean).join(' · ') || 'New report';
  renderChecks(c);
}
function problems(c = calc()) {
  const p = [], d = report.details;
  if (!d.date) p.push('Add the shift date.');
  if (!d.supervisor.trim()) p.push('Add the supervisor name.');
  if (!report.safety.prestart) p.push('Tick the pre-start box, or note why it was missed.');
  if (!c.prod.length) p.push('No production lines yet.');
  c.prod.forEach((r, i) => { if (num(r.loads) > 0 && !r.truck) p.push(`Load line ${i + 1} needs a truck type.`); if (num(r.loads) > 0 && !r.material) p.push(`Load line ${i + 1} needs a material.`); });
  c.equip.forEach(e => { if (e.smuBad) p.push(`${e.unit || 'A unit'}: SMU end is lower than SMU start.`); else if (e.overHours) p.push(`${e.unit || 'A unit'}: more operating hours than the shift length.`); });
  report.delays.forEach((r, i) => { if (!r.unit) p.push(`Delay ${i + 1} needs a unit.`); });
  return p;
}
function renderChecks(c) {
  const p = problems(c);
  $('checks').innerHTML = p.length ? p.map(t => `<div class="warn">${esc(t)}</div>`).join('') + '<div class="tiny muted">You can still export with these open.</div>'
    : '<div class="ok">Everything needed is filled in.</div>';
}

/* ---------- state edits ---------- */
function setPath(path, value) {
  const isSet = path.startsWith('@settings.');
  const parts = (isSet ? path.slice(10) : path).split('.');
  let o = isSet ? settings : report;
  for (let i = 0; i < parts.length - 1; i++) o = o[parts[i]];
  o[parts.at(-1)] = value;
}
function getList(name) {
  if (name.startsWith('@settings.')) return settings[name.slice(10)];
  return name.split('.').reduce((o, k) => o[k], report);
}
let saveTimer;
function save() {
  report.updated = new Date().toISOString();
  try { localStorage.setItem(KEY, JSON.stringify(report)); localStorage.setItem(SKEY, JSON.stringify(settings)); $('saved').textContent = 'Saved ' + new Date().toLocaleTimeString('en-AU', { hour: 'numeric', minute: '2-digit' }); }
  catch { $('saved').textContent = 'Not saved on this device'; }
  window.claude?.hot?.snapshot?.(() => ({ report, settings }));
}
const saveSoon = () => { clearTimeout(saveTimer); saveTimer = setTimeout(save, 250); };

document.addEventListener('input', e => {
  const p = e.target.dataset?.p; if (!p) return;
  setPath(p, e.target.type === 'checkbox' ? e.target.checked : e.target.value);
  // unit names, truck types and materials feed other dropdowns: re-render those on change only
  update(); saveSoon();
});
document.addEventListener('change', e => {
  const p = e.target.dataset?.p; if (!p) return;
  if (/^equipment\.\d+\.(unit|type)$/.test(p)) { renderProduction(); renderEquipment(); update(); }
  if (/^@settings\.(trucks|materials)/.test(p)) { renderProduction(); update(); }
});

const ROW = {
  'safety': () => ({ type: 'Hazard', time: '', desc: '', action: '', reported: '' }),
  'production': () => ({ digger: '', material: '', source: '', dest: '', truck: settings.trucks[0]?.type || '', loads: '' }),
  'equipment': () => ({ unit: '', type: 'Truck', operator: '', smuStart: '', smuEnd: '' }),
  'delays': () => ({ unit: '', code: 'BD', start: '', minutes: '', comment: '' }),
  'drill': () => ({ rig: '', pattern: '', holes: '', metres: '', hours: '' }),
  'trucks': () => ({ type: '', bcm: '' }),
  'materials': () => ({ name: '', sg: '' }),
};
const LIST = { safety: 'safety.items', production: 'production', equipment: 'equipment', delays: 'delays', drill: 'drill', trucks: '@settings.trucks', materials: '@settings.materials' };
const RERENDER = { 'safety.items': renderSafety, production: renderProduction, equipment: () => { renderEquipment(); renderProduction(); }, delays: renderEquipment, drill: renderDrill, '@settings.trucks': () => { renderSettings(); renderProduction(); }, '@settings.materials': () => { renderSettings(); renderProduction(); } };

document.addEventListener('click', e => {
  const add = e.target.closest('[data-add]');
  if (add) {
    const name = LIST[add.dataset.add];
    getList(name).push(ROW[add.dataset.add]());
    RERENDER[name](); update(); save();
    const box = add.previousElementSibling; box?.lastElementChild?.querySelector('input,select')?.focus();
    return;
  }
  const d = e.target.closest('[data-del]');
  if (d) {
    const name = d.dataset.del;
    getList(name).splice(+d.dataset.i, 1);
    RERENDER[name](); update(); save();
  }
});

/* ---------- top buttons ---------- */
function ask(text) {
  const dlg = $('confirm');
  $('confirmText').textContent = text;
  return new Promise(res => { dlg.onclose = () => res(dlg.returnValue === 'yes'); dlg.returnValue = ''; dlg.showModal(); });
}
$('btnNext').onclick = async () => {
  if (!await ask('Start the next shift? This keeps the crew, supervisor and equipment list, moves SMU end readings across as the new start readings, and clears loads, delays, safety items and notes. Export this report first if you have not already.')) return;
  const old = report, n = blank(), d = old.details;
  const next = new Date((d.date || today()) + 'T00:00');
  if (d.shift === 'Night') next.setDate(next.getDate() + 1);
  n.details = { ...d, date: `${next.getFullYear()}-${String(next.getMonth() + 1).padStart(2, '0')}-${String(next.getDate()).padStart(2, '0')}`, shift: d.shift === 'Day' ? 'Night' : 'Day', start: d.end, end: d.start };
  n.equipment = old.equipment.map(e => ({ ...e, smuStart: e.smuEnd, smuEnd: '' }));
  n.production = old.production.map(p => ({ ...p, loads: '' }));
  n.drill = old.drill.map(r => ({ ...r, holes: '', metres: '', hours: '' }));
  report = n; renderAll(); save(); scrollTo({ top: 0 });
};
$('btnClear').onclick = async () => {
  if (!await ask('Clear the whole report and start blank? Site settings stay as they are.')) return;
  report = blank(); renderAll(); save();
};
$('btnSample').onclick = async () => {
  if ((report.production.length || report.equipment.length) && !await ask('Replace what is on screen with the made-up sample shift?')) return;
  report = window.ShiftSample(); if (!settings.site) settings.site = 'Iron Wattle (demo)';
  if (!num(settings.bcmTarget)) settings.bcmTarget = 22000;
  renderAll(); save();
};
$('btnSettings').onclick = () => { renderSettings(); $('settings').showModal(); };
$('settings').addEventListener('close', () => { renderAll(); save(); });

/* expose for export.js */
window.Shift = { get report() { return report; }, get settings() { return settings; }, calc, problems, delayCat, delayName, DELAY_CODES, fmt, pct, num };

/* ---------- sample shift (synthetic) ---------- */
window.ShiftSample = () => {
  const r = blank();
  r.details = { date: today(), shift: 'Day', pit: 'Pit 3', supervisor: 'Sam Carter', crew: 'B crew', weather: 'Hot', start: '06:00', end: '18:00' };
  r.safety = { prestart: true, toolbox: 'Heat stress and hydration', items: [
    { type: 'Near miss', time: '09:40', desc: 'Light vehicle entered haul road without radio call at ramp 2', action: 'Stopped traffic, driver re-briefed on radio protocol', reported: 'Superintendent' },
    { type: 'Hazard', time: '14:15', desc: 'Windrow low on west side of ramp 1', action: 'Dozer DZ01 rebuilt windrow', reported: 'Day shift log' }] };
  r.equipment = [
    { unit: 'EX01', type: 'Excavator', operator: 'J. Nguyen', smuStart: '12450.2', smuEnd: '12461.0' },
    { unit: 'EX02', type: 'Excavator', operator: 'R. Patel', smuStart: '9871.4', smuEnd: '9879.9' },
    { unit: 'DT11', type: 'Truck', operator: 'K. Wilson', smuStart: '20113.0', smuEnd: '20124.1' },
    { unit: 'DT12', type: 'Truck', operator: 'L. Brown', smuStart: '18990.5', smuEnd: '18998.2' },
    { unit: 'DT14', type: 'Truck', operator: 'M. Singh', smuStart: '15432.8', smuEnd: '15443.5' },
    { unit: 'DR02', type: 'Drill', operator: 'T. Moore', smuStart: '6650.0', smuEnd: '6659.5' },
    { unit: 'DZ01', type: 'Dozer', operator: 'A. Clarke', smuStart: '7781.3', smuEnd: '7788.0' }];
  r.production = [
    { digger: 'EX01', material: 'Ore', source: '3-480-012', dest: 'ROM pad', truck: 'CAT 785', loads: '96' },
    { digger: 'EX01', material: 'Low grade', source: '3-480-013', dest: 'Low grade stockpile', truck: 'CAT 785', loads: '38' },
    { digger: 'EX02', material: 'Waste', source: '3-470-021', dest: 'Waste dump', truck: 'CAT 785', loads: '214' },
    { digger: 'EX02', material: 'Waste', source: '3-470-022', dest: 'Waste dump', truck: 'CAT 777', loads: '41' }];
  r.delays = [
    { unit: 'EX02', code: 'BD', start: '10:20', minutes: '150', comment: 'Hydraulic hose on boom, replaced by field service' },
    { unit: 'DT12', code: 'PM', start: '12:00', minutes: '180', comment: '250 hr service' },
    { unit: 'EX01', code: 'BL', start: '12:30', minutes: '45', comment: 'Pit cleared for blast 3-490-004' },
    { unit: 'DT11', code: 'WT', start: '15:10', minutes: '25', comment: 'Queued at EX01 while EX02 was down' }];
  r.drill = [{ rig: 'DR02', pattern: '3-490-006', holes: '58', metres: '348', hours: '8.6' }];
  r.blast = { fired: true, shot: '3-490-004', time: '12:45', bcm: '41500' };
  r.handover = { notes: 'EX02 down 2.5 hrs on a boom hose, which held waste movement back. Ore feed to the ROM held up with EX01. Blast 3-490-004 fired on time, no fly rock reported.',
    next: 'EX01 on ore at 3-480-012, about 2 hrs left on the block before moving to 013. EX02 in waste at 3-470-022. DT12 back from service at 15:00. Watch the west windrow on ramp 1.' };
  return r;
};

/* ---------- design style picker ---------- */
const STYLES = [
  ['hivis', 'Hi-vis', ['#ffffff', '#ffd84a', '#101418'], 'Clean white with safety yellow. The original, for comparison.'],
  ['japandi', 'Japandi', ['#f6f1ea', '#8a6a4f', '#ede5d9'], 'Warm paper, light wood and soft arches, with an elegant serif for headings.'],
  ['poster', 'Mid-century poster', ['#f1e8d5', '#a9b79b', '#d9a441'], 'Cream, sage, mustard and a tomato line, with bold poster headings.'],
  ['sage', 'Sage and clay', ['#f4f1ea', '#6f8460', '#e0a878'], 'Soft, rounded shapes in sage green with clay accents.'],
  ['sumi', 'Sumi ink', ['#fbf4ec', '#1c2340', '#c0462e'], 'Rice paper, indigo ink and a vermilion seal mark.'],
];
const STYLE_KEY = 'shiftReport.style';
function applyStyle(id) {
  if (id === 'hivis') delete document.documentElement.dataset.style; else document.documentElement.dataset.style = id;
  try { localStorage.setItem(STYLE_KEY, id); } catch {}
  const s = STYLES.find(x => x[0] === id) || STYLES[0];
  $('picker').innerHTML = '<span>Design style:</span>' + STYLES.map(([k, name, sw]) =>
    `<button type="button" data-style-pick="${k}" aria-pressed="${k === s[0]}"><i>${sw.map(c => `<b style="background:${c}"></b>`).join('')}</i>${name}</button>`).join('') +
    `<span class="tiny muted" style="flex-basis:100%">${esc(s[3])}</span>`;
}
document.addEventListener('click', e => { const b = e.target.closest('[data-style-pick]'); if (b) applyStyle(b.dataset.stylePick); });
applyStyle((() => { try { const v = localStorage.getItem(STYLE_KEY); return STYLES.some(x => x[0] === v) ? v : null; } catch { return null; } })() || 'japandi');

/* ---------- boot ---------- */
const hot = window.claude?.hot;
const boot = d => { if (d?.report) { report = Object.assign(blank(), d.report); settings = Object.assign(defaultSettings(), d.settings); } renderAll(); if (report.updated) $('saved').textContent = 'Restored'; };
hot?.ready ? hot.ready(boot) : boot();

// offline install (GitHub Pages only; sandboxed previews ignore it)
if ('serviceWorker' in navigator && location.protocol === 'https:' && !window.claude) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
}
