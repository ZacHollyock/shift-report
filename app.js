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
  pits: [], fleet: [], crews: [],
});
const hasSetup = () => !!(settings.pits.length || settings.fleet.length || settings.crews.length);

const blank = () => ({
  v: 1,
  details: { date: today(), shift: 'Day', pit: '', supervisor: '', crew: '', weather: 'Fine', start: '06:00', end: '18:00' },
  safety: { prestart: false, toolbox: '', items: [] },
  personnel: [], production: [], equipment: [], delays: [], drill: [],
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
    settings.pits.length ? select('Pit or area', 'details.pit', d.pit, settings.pits.map(x => x.name).filter(Boolean), 'Pick a pit') : field('Pit or area', 'details.pit', d.pit, 'text', 'placeholder="e.g. Pit 3"'),
    settings.crews.length ? select('Crew', 'details.crew', d.crew, settings.crews.map(x => x.name).filter(Boolean), 'Pick a crew') : field('Crew', 'details.crew', d.crew, 'text', 'placeholder="e.g. B crew"'),
    field('Supervisor', 'details.supervisor', d.supervisor, 'text', 'autocomplete="name" required list="peopleList"'),
    select('Weather', 'details.weather', d.weather, WEATHER),
    field('Shift start', 'details.start', d.start, 'time'),
    field('Shift end', 'details.end', d.end, 'time'),
  ].join('') + `<datalist id="peopleList">${opts(report.personnel.map(x => x.name).filter(Boolean))}</datalist>`;
  renderCrew();
}
function renderCrew() {
  const list = report.personnel;
  $('crewList').innerHTML = list.length ? list.map((x, i) => `<label class="person${x.present ? '' : ' away'}" for="f-personnel-${i}-present">
      <input type="checkbox" id="f-personnel-${i}-present" data-p="personnel.${i}.present"${x.present ? ' checked' : ''}>
      <span>${esc(x.name)}<small>${esc(x.role || '')}${x.present ? '' : ' · away'}</small></span></label>`).join('')
    : empty(settings.crews.length ? 'Pick a crew above and its people show here. Untick anyone who is away.' : 'Add crews in Site setup and they show here when you pick one.');
}
function applyCrew() {
  const crew = settings.crews.find(c => c.name === report.details.crew);
  if (!crew) return;
  report.personnel = crew.people.filter(x => x.name).map(x => ({ name: x.name, role: x.role || '', present: true }));
  const sup = crew.people.find(x => /supervisor/i.test(x.role || ''));
  if (sup && !report.details.supervisor) report.details.supervisor = sup.name;
  if (!report.equipment.length && settings.fleet.length) {
    report.equipment = settings.fleet.filter(f => f.unit).map(f => ({ unit: f.unit, type: f.type || 'Other', operator: '', smuStart: '', smuEnd: '' }));
  }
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
  const operators = report.personnel.filter(x => x.present).map(x => x.name);
  report.equipment.forEach(e => { if (e.operator && !operators.includes(e.operator) && operators.length) operators.push(e.operator); });
  $('equipmentList').innerHTML = report.equipment.length ? report.equipment.map((r, i) => `<div class="row">
      ${field('Unit', `equipment.${i}.unit`, r.unit, 'text', 'placeholder="e.g. EX01"')}
      ${select('Type', `equipment.${i}.type`, r.type, EQUIP_TYPES)}
      ${operators.length ? select('Operator', `equipment.${i}.operator`, r.operator, operators, 'Pick') : field('Operator', `equipment.${i}.operator`, r.operator)}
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
function renderSetup() {
  $('settingsBody').innerHTML = field('Site name', '@settings.site', settings.site, 'text', 'placeholder="e.g. Iron Wattle"') +
    field('Shift length (hours)', '@settings.shiftHours', settings.shiftHours, 'number', 'min="1" max="24"') +
    field('BCM target per shift', '@settings.bcmTarget', settings.bcmTarget, 'number', 'min="0"') +
    field('Send reports to (email)', '@settings.email', settings.email, 'email', 'placeholder="Separate addresses with commas"');
  $('pitList').innerHTML = settings.pits.length ? settings.pits.map((r, i) => `<div class="row">
      ${field('Pit or area', `@settings.pits.${i}.name`, r.name, 'text', 'placeholder="e.g. Pit 3"')}
      ${del('@settings.pits', i)}</div>`).join('') : empty('No pits yet.');
  $('fleetList').innerHTML = settings.fleet.length ? settings.fleet.map((r, i) => `<div class="row">
      ${field('Unit', `@settings.fleet.${i}.unit`, r.unit, 'text', 'placeholder="e.g. DT11"')}
      ${select('Type', `@settings.fleet.${i}.type`, r.type, EQUIP_TYPES)}
      ${field('Make and model', `@settings.fleet.${i}.model`, r.model, 'text', 'placeholder="e.g. CAT 785"')}
      ${del('@settings.fleet', i)}</div>`).join('') : empty('No units yet.');
  $('crewSetup').innerHTML = settings.crews.length ? settings.crews.map((c, i) => `<div class="crew-card">
      <div class="grid">${field('Crew name', `@settings.crews.${i}.name`, c.name, 'text', 'placeholder="e.g. A crew"')}</div>
      <div class="rows">${c.people.map((x, j) => `<div class="row">
        ${field('Name', `@settings.crews.${i}.people.${j}.name`, x.name)}
        ${field('Role', `@settings.crews.${i}.people.${j}.role`, x.role, 'text', 'list="roleList"')}
        ${del(`@settings.crews.${i}.people`, j)}</div>`).join('')}</div>
      <button type="button" class="add" data-add="person" data-list="@settings.crews.${i}.people">Add person to ${esc(c.name || 'this crew')}</button>
      <button type="button" class="del" data-del="@settings.crews" data-i="${i}">Remove crew</button></div>`).join('') +
      `<datalist id="roleList">${opts(['Supervisor', 'Excavator operator', 'Truck operator', 'Driller', 'Dozer operator', 'Grader operator', 'Water cart operator', 'Trainee'])}</datalist>`
    : empty('No crews yet.');
  $('truckList').innerHTML = settings.trucks.map((r, i) => `<div class="row">
      ${field('Truck type', `@settings.trucks.${i}.type`, r.type)}
      ${field('BCM per load', `@settings.trucks.${i}.bcm`, r.bcm, 'number', 'min="0"')}
      ${del('@settings.trucks', i)}</div>`).join('');
  $('materialList').innerHTML = settings.materials.map((r, i) => `<div class="row">
      ${field('Material', `@settings.materials.${i}.name`, r.name)}
      ${field('Density (t per BCM)', `@settings.materials.${i}.sg`, r.sg, 'number', 'min="0"')}
      ${del('@settings.materials', i)}</div>`).join('');
  setupKpis();
}
function setupKpis() {
  const people = settings.crews.reduce((a, c) => a + c.people.filter(x => x.name).length, 0);
  $('setupKpis').innerHTML = `
    <div class="kpi main"><span>Site</span><b>${esc(settings.site || 'Not named yet')}</b></div>
    <div class="kpi"><span>Pits</span><b>${settings.pits.filter(x => x.name).length}</b></div>
    <div class="kpi"><span>Units</span><b>${settings.fleet.filter(x => x.unit).length}</b></div>
    <div class="kpi"><span>People</span><b>${people}</b></div>`;
}
function renderAll() {
  renderDetails(); renderSafety(); renderProduction(); renderEquipment(); renderDrill(); renderHandover();
  $('setupBanner').hidden = hasSetup();
  update();
}
function rerenderEverything() { renderAll(); if (!$('setupView').hidden) renderSetup(); }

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
  if (name.startsWith('@settings.')) return name.slice(10).split('.').reduce((o, k) => o[k], settings);
  return name.split('.').reduce((o, k) => o[k], report);
}
let saveTimer;
function save() {
  report.updated = new Date().toISOString();
  clearTimeout(saveTimer);
  try {
    localStorage.setItem(KEY, JSON.stringify(report)); localStorage.setItem(SKEY, JSON.stringify(settings));
    const t = 'Saved on this device at ' + new Date().toLocaleTimeString('en-AU', { hour: 'numeric', minute: '2-digit' });
    $('saved').textContent = t; $('barSaved').textContent = t;
  } catch {
    $('saved').textContent = $('barSaved').textContent = 'Not saving on this device. Export to keep a copy.';
  }
  window.claude?.hot?.snapshot?.(() => ({ report, settings }));
}
const saveSoon = () => { clearTimeout(saveTimer); saveTimer = setTimeout(save, 250); };
// save straight away when the tab closes, the app is switched away from or the phone locks
addEventListener('pagehide', save);
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') save(); });
// ask the browser not to clear this site's saved data when space runs low
try { navigator.storage?.persist?.().catch(() => {}); } catch {}

document.addEventListener('input', e => {
  const p = e.target.dataset?.p; if (!p) return;
  setPath(p, e.target.type === 'checkbox' ? e.target.checked : e.target.value);
  // unit names, truck types and materials feed other dropdowns: re-render those on change only
  update(); saveSoon();
});
document.addEventListener('change', e => {
  const p = e.target.dataset?.p; if (!p) return;
  if (/^equipment\.\d+\.(unit|type)$/.test(p)) { renderProduction(); renderEquipment(); update(); }
  if (p === 'details.crew') { applyCrew(); renderAll(); save(); }
  if (/^personnel\.\d+\.present$/.test(p)) { renderCrew(); renderEquipment(); update(); }
  if (p.startsWith('@settings.')) { renderAll(); setupKpis(); }
});

const ROW = {
  'safety': () => ({ type: 'Hazard', time: '', desc: '', action: '', reported: '' }),
  'production': () => ({ digger: '', material: '', source: '', dest: '', truck: settings.trucks[0]?.type || '', loads: '' }),
  'equipment': () => ({ unit: '', type: 'Truck', operator: '', smuStart: '', smuEnd: '' }),
  'delays': () => ({ unit: '', code: 'BD', start: '', minutes: '', comment: '' }),
  'drill': () => ({ rig: '', pattern: '', holes: '', metres: '', hours: '' }),
  'trucks': () => ({ type: '', bcm: '' }),
  'materials': () => ({ name: '', sg: '' }),
  'pits': () => ({ name: '' }),
  'fleet': () => ({ unit: '', type: 'Truck', model: '' }),
  'crews': () => ({ name: '', people: [] }),
  'person': () => ({ name: '', role: '' }),
};
const LIST = { safety: 'safety.items', production: 'production', equipment: 'equipment', delays: 'delays', drill: 'drill', trucks: '@settings.trucks', materials: '@settings.materials', pits: '@settings.pits', fleet: '@settings.fleet', crews: '@settings.crews' };

document.addEventListener('click', e => {
  const add = e.target.closest('[data-add]');
  if (add) {
    const name = add.dataset.list || LIST[add.dataset.add];
    getList(name).push(ROW[add.dataset.add]());
    rerenderEverything(); save();
    return;
  }
  const d = e.target.closest('[data-del]');
  if (d) {
    const name = d.dataset.del;
    getList(name).splice(+d.dataset.i, 1);
    rerenderEverything(); save();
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
  n.personnel = old.personnel.map(x => ({ ...x, present: true }));
  n.production = old.production.map(p => ({ ...p, loads: '' }));
  n.drill = old.drill.map(r => ({ ...r, holes: '', metres: '', hours: '' }));
  report = n; renderAll(); save(); scrollTo({ top: 0 });
};
$('btnClear').onclick = async () => {
  if (!await ask('Clear the whole report and start blank? Site setup stays as it is.')) return;
  report = blank(); renderAll(); save();
};
$('btnSample').onclick = async () => {
  if ((report.production.length || report.equipment.length) && !await ask('Replace what is on screen with the made-up sample shift?')) return;
  if (!hasSetup()) settings = demoSetup();
  report = window.ShiftSample();
  renderAll(); save();
};

/* ---------- site setup: views, demo site, file upload ---------- */
function route() {
  const setup = location.hash === '#setup';
  $('setupView').hidden = !setup; $('reportView').hidden = setup;
  $('reportNav').hidden = setup; $('bar').hidden = setup;
  if (setup) { renderSetup(); scrollTo({ top: 0 }); }
}
addEventListener('hashchange', route);
function useSetup(next, msg) {
  settings = Object.assign(defaultSettings(), next);
  if (report.details.pit && settings.pits.length && !settings.pits.some(x => x.name === report.details.pit)) report.details.pit = '';
  if (report.details.crew && settings.crews.length && !settings.crews.some(x => x.name === report.details.crew)) report.details.crew = '';
  save(); rerenderEverything();
  for (const id of ['setupMsg', 'exportMsg']) if ($(id) && msg) $(id).textContent = msg;
}
$('btnDemoSite').onclick = () => useSetup(demoSetup(), 'Demo site loaded. Pick a crew under Shift details to fill in the people and fleet.');
async function upload(e) {
  const file = e.target.files?.[0]; e.target.value = '';
  if (!file) return;
  const msgEl = location.hash === '#setup' ? $('setupMsg') : $('setupBanner').querySelector('p');
  try {
    const next = await window.ShiftSetupIO.read(file);
    useSetup(next, `Loaded ${next.site || 'your site'}: ${next.pits.length} pits, ${next.fleet.length} units and ${next.crews.length} crews.`);
    if (location.hash !== '#setup') { $('exportMsg').textContent = ''; scrollTo({ top: 0 }); }
  } catch (err) { msgEl.textContent = `That file couldn't be read as a site setup (${err.message || err}). Save one from Site setup and try again.`; }
}
$('setupUpload').addEventListener('change', upload);
$('setupUpload2').addEventListener('change', upload);
$('btnSaveSetup').onclick = async () => {
  const msg = $('setupMsg');
  try { const name = await window.ShiftSetupIO.save(settings); msg.textContent = `Saved ${name}. Upload it on any device to load this site.`; }
  catch (err) { msg.textContent = err?.code === 'declined' ? 'Download cancelled.' : `Could not save the file (${err?.message || err}).`; }
};

/* made-up demo site, not a real operation */
function demoSetup() {
  return Object.assign(defaultSettings(), {
    site: 'Iron Wattle (demo)', shiftHours: 12, bcmTarget: 22000, email: '',
    trucks: [{ type: 'CAT 777', bcm: 35 }, { type: 'CAT 785', bcm: 50 }, { type: 'CAT 789', bcm: 70 }],
    pits: [{ name: 'Pit 3' }, { name: 'Pit 1' }, { name: 'North cutback' }],
    fleet: [
      { unit: 'EX01', type: 'Excavator', model: 'Hitachi EX2600' }, { unit: 'EX02', type: 'Excavator', model: 'Liebherr R9250' },
      { unit: 'DT11', type: 'Truck', model: 'CAT 785' }, { unit: 'DT12', type: 'Truck', model: 'CAT 785' }, { unit: 'DT14', type: 'Truck', model: 'CAT 785' },
      { unit: 'DT15', type: 'Truck', model: 'CAT 777' }, { unit: 'DR02', type: 'Drill', model: 'Epiroc D65' },
      { unit: 'DZ01', type: 'Dozer', model: 'CAT D10' }, { unit: 'GR01', type: 'Grader', model: 'CAT 16M' }, { unit: 'WC01', type: 'Water cart', model: 'CAT 777 water cart' }],
    crews: [
      { name: 'A crew', people: [
        { name: 'Priya Shah', role: 'Supervisor' }, { name: 'D. Kowalski', role: 'Excavator operator' }, { name: 'H. Tran', role: 'Excavator operator' },
        { name: 'B. Okafor', role: 'Truck operator' }, { name: 'C. Murray', role: 'Truck operator' }, { name: 'E. Silva', role: 'Truck operator' },
        { name: 'F. Lindqvist', role: 'Driller' }, { name: 'G. Rossi', role: 'Dozer operator' }] },
      { name: 'B crew', people: [
        { name: 'Sam Carter', role: 'Supervisor' }, { name: 'J. Nguyen', role: 'Excavator operator' }, { name: 'R. Patel', role: 'Excavator operator' },
        { name: 'K. Wilson', role: 'Truck operator' }, { name: 'L. Brown', role: 'Truck operator' }, { name: 'M. Singh', role: 'Truck operator' },
        { name: 'T. Moore', role: 'Driller' }, { name: 'A. Clarke', role: 'Dozer operator' }, { name: 'N. Hughes', role: 'Water cart operator' }] }],
  });
}

/* expose for export.js */
window.Shift = { get report() { return report; }, get settings() { return settings; }, defaultSettings, calc, problems, delayCat, delayName, DELAY_CODES, fmt, pct, num };

/* ---------- sample shift (synthetic) ---------- */
window.ShiftSample = () => {
  const r = blank();
  r.details = { date: today(), shift: 'Day', pit: 'Pit 3', supervisor: 'Sam Carter', crew: 'B crew', weather: 'Hot', start: '06:00', end: '18:00' };
  r.safety = { prestart: true, toolbox: 'Heat stress and hydration', items: [
    { type: 'Near miss', time: '09:40', desc: 'Light vehicle entered haul road without radio call at ramp 2', action: 'Stopped traffic, driver re-briefed on radio protocol', reported: 'Superintendent' },
    { type: 'Hazard', time: '14:15', desc: 'Windrow low on west side of ramp 1', action: 'Dozer DZ01 rebuilt windrow', reported: 'Day shift log' }] };
  r.personnel = demoSetup().crews[1].people.map(x => ({ ...x, present: x.name !== 'N. Hughes' }));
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

/* ---------- boot ---------- */
const hot = window.claude?.hot;
try { localStorage.removeItem('shiftReport.style'); } catch {}
// check this browser actually keeps what's saved (private windows and in-app browsers often don't)
function storageWorks() {
  try { localStorage.setItem('shiftReport.test', '1'); const ok = localStorage.getItem('shiftReport.test') === '1'; localStorage.removeItem('shiftReport.test'); return ok; } catch { return false; }
}
if (!storageWorks()) $('storageWarn').hidden = false;
else navigator.storage?.estimate?.().then(e => { if (e && e.quota && e.quota < 120 * 1024 * 1024) $('storageWarn').hidden = false; }).catch(() => {});
const boot = d => {
  if (d?.report) { report = Object.assign(blank(), d.report); settings = Object.assign(defaultSettings(), d.settings); }
  renderAll();
  if (report.updated) {
    const when = new Date(report.updated), dd = report.details;
    const t = 'Saved on this device at ' + when.toLocaleTimeString('en-AU', { hour: 'numeric', minute: '2-digit' });
    $('saved').textContent = $('barSaved').textContent = t;
    const has = report.production.length || report.safety.items.length || report.delays.length || report.handover.notes || report.personnel.length;
    if (has) {
      $('resumeTitle').textContent = `Welcome back${dd.supervisor ? ', ' + dd.supervisor.split(' ')[0] : ''}`;
      $('resumeText').textContent = `Your ${dd.shift ? dd.shift.toLowerCase() + ' shift ' : ''}report${dd.date ? ' for ' + new Date(dd.date + 'T00:00').toLocaleDateString('en-AU', { weekday: 'short', day: 'numeric', month: 'short' }) : ''} is just as you left it, last saved ${when.toLocaleString('en-AU', { weekday: 'short', hour: 'numeric', minute: '2-digit' })}.`;
      $('resumeBanner').hidden = false;
    }
  }
};
$('btnResume').onclick = () => { $('resumeBanner').hidden = true; };
$('btnFresh').onclick = () => { $('resumeBanner').hidden = true; $('btnNext').click(); };

/* open a report exported from this app (the workbook carries its own copy of the form) */
$('reportUpload').addEventListener('change', async e => {
  const file = e.target.files?.[0]; e.target.value = '';
  if (!file) return;
  const msg = $('hereMsg');
  try {
    const saved = await window.ShiftReportIO.read(file);
    if ((report.production.length || report.handover.notes) && !await ask('Replace the report on screen with the one in this file? Export the current one first if you need it.')) return;
    report = Object.assign(blank(), saved.report);
    if (saved.settings && !hasSetup()) settings = Object.assign(defaultSettings(), saved.settings);
    $('resumeBanner').hidden = true;
    renderAll(); save();
    msg.textContent = `Opened the ${report.details.shift || ''} shift report for ${report.details.date || 'an undated shift'}. Carry on where it left off.`;
  } catch (err) { msg.textContent = `That file couldn't be opened as a report (${err.message || err}). Only files exported from this app can be opened.`; }
});
hot?.ready ? hot.ready(boot) : boot();
route();

// offline install (GitHub Pages only; sandboxed previews ignore it)
if ('serviceWorker' in navigator && location.protocol === 'https:' && !window.claude) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
}
