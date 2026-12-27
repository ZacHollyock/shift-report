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
// how each set of figures is captured at a site
const CAPTURE = [['manual', 'Manual entry'], ['fms', 'Fleet management system (FMS)'], ['none', 'Not captured here']];
const DATASETS = { production: 'Production', equipment: 'Equipment hours', delays: 'Delays' };
const SOURCE_LABEL = {
  production: { manual: 'Estimated from truck factors', fms: 'Reported by FMS', fallback: 'Estimated from truck factors (FMS unavailable)', none: 'Not captured' },
  equipment: { manual: 'Manual SMU readings', fms: 'Reported by FMS', fallback: 'Manual SMU readings (FMS unavailable)', none: 'Not captured' },
  delays: { manual: 'Manual entry', fms: 'Reported by FMS', fallback: 'Manual entry (FMS unavailable)', none: 'Not captured' },
};

const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };

const defaultSettings = () => ({
  site: '', shiftHours: 12, bcmTarget: 0, email: '',
  trucks: [{ type: 'CAT 777', bcm: 35 }, { type: 'CAT 785', bcm: 50 }, { type: 'CAT 789', bcm: 70 }],
  materials: [{ name: 'Ore', sg: 2.7 }, { name: 'Low grade', sg: 2.6 }, { name: 'Waste', sg: 2.4 }, { name: 'Topsoil', sg: 1.8 }],
  pits: [], fleet: [], crews: [],
  capture: { production: 'manual', equipment: 'manual', delays: 'manual' },
});
const hasSetup = () => !!(settings.pits.length || settings.fleet.length || settings.crews.length);

const newId = () => {
  const d = new Date(), pad = n => String(n).padStart(2, '0');
  const rand = Array.from(crypto.getRandomValues(new Uint8Array(3)), b => 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'[b % 32]).join('');
  return `SR-${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}-${rand}`;
};
const blank = () => ({
  v: 3, id: newId(), revision: 0, exportedAt: null, status: 'draft', config: null, configLocked: false,
  fallback: { production: false, equipment: false, delays: false },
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
if (!report.fallback) report.fallback = { production: false, equipment: false, delays: false };
settings.capture = Object.assign({ production: 'manual', equipment: 'manual', delays: 'manual' }, settings.capture);

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const num = v => { const n = parseFloat(v); return isFinite(n) ? n : 0; };
const fmt = (n, d = 0) => Number(n).toLocaleString('en-AU', { maximumFractionDigits: d, minimumFractionDigits: d });
const pct = n => (n != null && isFinite(n)) ? `${Math.round(n * 100)}%` : '–';
const fmtN = (n, d = 0) => (n != null && isFinite(n)) ? fmt(n, d) : '–';
const has = v => v !== '' && v != null && isFinite(parseFloat(v));
const val = v => has(v) ? parseFloat(v) : null;
const sumN = a => { const v = a.filter(x => x != null && isFinite(x)); return v.length ? v.reduce((s, x) => s + x, 0) : null; };
const avgN = a => { const v = a.filter(x => x != null && isFinite(x)); return v.length ? v.reduce((s, x) => s + x, 0) / v.length : null; };

/* ---------- the site settings a report was worked out with ---------- */
// A report follows the device's site setup until it is first exported or reopened from a file.
// After that it keeps its own copy, so changing a truck factor later can't change an old report.
const SCHEMA_VERSION = '1.0';   // structure of the export's machine-readable tables
const CONFIG_KEYS = ['site', 'shiftHours', 'bcmTarget', 'capture', 'trucks', 'materials'];
const snapConfig = () => ({ ...JSON.parse(JSON.stringify(Object.fromEntries(CONFIG_KEYS.map(k => [k, settings[k]])))), takenAt: new Date().toISOString() });
const cfg = () => {
  if (!report.config || !report.configLocked) report.config = snapConfig();
  const c = report.config;
  c.capture = Object.assign({ production: 'manual', equipment: 'manual', delays: 'manual' }, c.capture);
  c.trucks = c.trucks || []; c.materials = c.materials || [];
  return c;
};
const sameConfig = () => { const a = { ...cfg() }, b = snapConfig(); delete a.takenAt; delete b.takenAt; return JSON.stringify(a) === JSON.stringify(b); };

/* ---------- calculations (shared with export.js) ---------- */
// truck factor: a row for this truck and material wins over the truck's "all materials" row
const factorFor = (truck, material) => {
  const rows = cfg().trucks.filter(x => x.type === truck);
  const row = rows.find(x => x.material && x.material === material) || rows.find(x => !x.material);
  return row && has(row.bcm) ? parseFloat(row.bcm) : null;
};
const matSg = m => val(cfg().materials.find(x => x.name === m)?.sg);
const delayCat = code => DELAY_CODES.find(c => c[0] === code)?.[2] || 'Standby';
const delayName = code => DELAY_CODES.find(c => c[0] === code)?.[1] || '';
// effective source of a dataset for this report: manual, fms, fallback (FMS unavailable) or none
const src = ds => { const m = cfg().capture[ds] || 'manual'; return m === 'none' ? 'none' : m === 'fms' ? (report.fallback[ds] ? 'fallback' : 'fms') : 'manual'; };
const srcLabel = ds => SOURCE_LABEL[ds][src(ds)];
const entersManually = ds => src(ds) === 'manual' || src(ds) === 'fallback';

// minutes from shift start, wrapping past midnight
const minsFromStart = t => {
  if (!/^\d{1,2}:\d{2}/.test(t || '')) return null;
  const [h, m] = t.split(':').map(Number), [sh, sm] = (report.details.start || '00:00').split(':').map(Number);
  let x = h * 60 + m - (sh * 60 + sm); if (x < 0) x += 1440; return x;
};

function calc() {
  const H = num(cfg().shiftHours) || 12;
  const ps = src('production'), es = src('equipment'), ds = src('delays');
  const prod = ps === 'none' ? [] : report.production.map(r => {
    if (ps === 'fms') return { ...r, bcmPer: null, bcm: val(r.bcm), sg: matSg(r.material), t: val(r.tonnes) };
    const bcmPer = factorFor(r.truck, r.material), loads = val(r.loads), sg = matSg(r.material);
    const bcm = loads != null && bcmPer != null ? loads * bcmPer : null;
    return { ...r, bcmPer, bcm, sg, t: bcm != null && sg != null ? bcm * sg : null };
  });
  const delays = ds === 'none' ? [] : report.delays;
  const equip = es === 'none' ? [] : report.equipment.map(r => {
    let op, down, standby;
    if (es === 'fms') { op = val(r.opHrs); down = val(r.downHrs); standby = val(r.standbyHrs); }
    else {
      op = has(r.smuStart) && has(r.smuEnd) ? parseFloat(r.smuEnd) - parseFloat(r.smuStart) : null;
      const mins = cat => delays.filter(d => d.unit && d.unit === r.unit && delayCat(d.code) === cat).reduce((a, d) => a + num(d.minutes), 0) / 60;
      down = ds === 'none' ? null : mins('Down'); standby = ds === 'none' ? null : mins('Standby');
    }
    // a unit with no hours and no delays logged has nothing recorded, so its availability stays blank
    const logged = es === 'fms' ? op != null || down != null : op != null || delays.some(d => d.unit && d.unit === r.unit);
    if (!logged) { down = null; standby = null; }
    const availHrs = down != null ? H - down : null;
    const avail = down != null ? availHrs / H : null;
    const util = op != null && availHrs != null && availHrs > 0 ? op / availHrs : null;
    return { ...r, op, down, standby, availHrs, avail, util };
  });
  const drill = report.drill.map(r => ({ ...r, mph: num(r.hours) > 0 ? num(r.metres) / num(r.hours) : null }));
  return {
    H, prod, equip, drill, ps, es, ds,
    loads: sumN(prod.map(p => val(p.loads))), bcm: sumN(prod.map(p => p.bcm)), tonnes: sumN(prod.map(p => p.t)),
    metres: sumN(drill.map(d => val(d.metres))), holes: sumN(drill.map(d => val(d.holes))),
    safety: report.safety.items.length,
    avail: avgN(equip.map(e => e.avail)), util: avgN(equip.map(e => e.util)),
    target: num(cfg().bcmTarget),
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
// the line above each dataset: where its figures come from, an FMS import and a fallback switch
function modeBar(ds, intro) {
  const mode = cfg().capture[ds] || 'manual', s = src(ds);
  if (mode === 'none') return `<div class="mode"><span class="src">${SOURCE_LABEL[ds].none}</span><p class="skip">This site records ${DATASETS[ds].toLowerCase()} in another system, so it isn't entered here. Change it in Site setup if that's wrong.</p></div>`;
  const est = ds === 'production' && s !== 'fms';
  let html = `<div class="mode"><span class="src${est ? ' est' : ''}">${esc(srcLabel(ds))}</span>`;
  if (mode === 'fms') {
    html += s === 'fms' ? `<label class="btn ghost file-btn">Import FMS export (CSV)<input type="file" accept=".csv,text/csv" data-import="${ds}"></label>` : '';
    html += field('FMS unavailable this shift, enter manually', `fallback.${ds}`, report.fallback[ds], 'check');
  }
  html += `<p class="muted">${intro[s] || ''}</p><p class="muted" id="msg-${ds}" aria-live="polite"></p></div>`;
  return html;
}
function renderProduction() {
  const ps = src('production');
  $('prodMode').innerHTML = modeBar('production', {
    manual: 'One line per excavator, material and destination. BCM is estimated from the site truck factors, and tonnes from bank density.',
    fallback: 'The FMS is down, so loads are entered by hand and BCM is estimated from truck factors. The export marks these as estimates.',
    fms: 'Enter or import the totals the FMS reports. Loads are optional. These are reported figures, not estimates.',
  });
  if (ps === 'none') { $('productionList').innerHTML = ''; return; }
  const units = report.equipment.filter(e => /Excavator|Loader/.test(e.type)).map(e => e.unit).filter(Boolean);
  const digger = (r, i) => units.length ? select('Excavator', `production.${i}.digger`, r.digger, units, 'Pick a unit') : field('Excavator', `production.${i}.digger`, r.digger, 'text', 'placeholder="e.g. EX01"');
  const rows = report.production.map((r, i) => `<div class="row">
      ${digger(r, i)}
      ${select('Material', `production.${i}.material`, r.material, cfg().materials.map(m => m.name), 'Pick')}
      ${field('Source (block)', `production.${i}.source`, r.source)}
      ${field('Destination', `production.${i}.dest`, r.dest, 'text', 'list="destList"')}
      ${ps === 'fms'
        ? field('Loads (optional)', `production.${i}.loads`, r.loads, 'number', 'min="0"') + field('BCM (reported)', `production.${i}.bcm`, r.bcm, 'number', 'min="0"') + field('Tonnes (reported)', `production.${i}.tonnes`, r.tonnes, 'number', 'min="0"')
        : select('Truck type', `production.${i}.truck`, r.truck, [...new Set(cfg().trucks.map(t => t.type).filter(Boolean))], 'Pick') + field('Loads', `production.${i}.loads`, r.loads, 'number', 'min="0"') + out('Est. BCM', `p${i}bcm`) + out('Est. tonnes', `p${i}t`)}
      ${del('production', i)}</div>`).join('');
  $('productionList').innerHTML = (rows || empty(ps === 'fms' ? 'No FMS figures yet. Import the FMS export or add lines.' : 'No loads yet. Add a line for each excavator and material.')) +
    `<datalist id="destList">${opts(['ROM pad', 'Crusher', 'Waste dump', 'Low grade stockpile', 'Topsoil stockpile'])}</datalist>` +
    `<button type="button" class="add" data-add="production">Add ${ps === 'fms' ? 'line' : 'load line'}</button>`;
}
function renderEquipment() {
  const es = src('equipment'), ds = src('delays');
  $('equipMode').innerHTML = modeBar('equipment', {
    manual: ds === 'none' ? 'Hour meter (SMU) readings for each unit. Delays aren\'t captured here, so availability and utilisation are left blank.' : 'Hour meter (SMU) readings for each unit. Availability and utilisation come from the delays below.',
    fallback: 'The FMS is down, so hours come from SMU readings typed in here.',
    fms: 'Enter or import the hours the FMS reports for each unit: operating, down and standby.',
  });
  const operators = report.personnel.filter(x => x.present).map(x => x.name);
  report.equipment.forEach(e => { if (e.operator && !operators.includes(e.operator) && operators.length) operators.push(e.operator); });
  if (es === 'none') { $('equipmentList').innerHTML = ''; }
  else {
    const rows = report.equipment.map((r, i) => `<div class="row">
      ${field('Unit', `equipment.${i}.unit`, r.unit, 'text', 'placeholder="e.g. EX01"')}
      ${select('Type', `equipment.${i}.type`, r.type, EQUIP_TYPES)}
      ${operators.length ? select('Operator', `equipment.${i}.operator`, r.operator, operators, 'Pick') : field('Operator', `equipment.${i}.operator`, r.operator)}
      ${es === 'fms'
        ? field('Operating hrs', `equipment.${i}.opHrs`, r.opHrs, 'number', 'min="0"') + field('Down hrs', `equipment.${i}.downHrs`, r.downHrs, 'number', 'min="0"') + field('Standby hrs', `equipment.${i}.standbyHrs`, r.standbyHrs, 'number', 'min="0"')
        : field('SMU start', `equipment.${i}.smuStart`, r.smuStart, 'number') + field('SMU end', `equipment.${i}.smuEnd`, r.smuEnd, 'number') + out('Operating hrs', `e${i}op`)}
      ${out('Availability', `e${i}av`)}${out('Utilisation', `e${i}ut`)}
      ${del('equipment', i)}</div>`).join('');
    $('equipmentList').innerHTML = (rows || empty('No units yet. Add each piece of equipment that worked this shift.')) + '<button type="button" class="add" data-add="equipment">Add unit</button>';
  }
  $('delayMode').innerHTML = modeBar('delays', {
    manual: 'Breakdowns and planned maintenance count as down time. Everything else counts as standby.',
    fallback: 'The FMS is down, so delays are typed in here. Breakdowns and planned maintenance count as down time.',
    fms: 'Import the delays the FMS logged, or add them. Breakdowns and planned maintenance count as down time.',
  });
  if (ds === 'none') { $('delayList').innerHTML = ''; return; }
  const units = report.equipment.map(e => e.unit).filter(Boolean);
  const rows = report.delays.map((r, i) => `<div class="row">
      ${units.length ? select('Unit', `delays.${i}.unit`, r.unit, units.includes(r.unit) || !r.unit ? units : [...units, r.unit], 'Pick a unit') : field('Unit', `delays.${i}.unit`, r.unit)}
      ${select('Delay code', `delays.${i}.code`, r.code, DELAY_CODES.map(c => [c[0], `${c[0]} · ${c[1]}`]))}
      ${field('Start', `delays.${i}.start`, r.start, 'time')}
      ${field('Minutes', `delays.${i}.minutes`, r.minutes, 'number', 'min="0"')}
      ${field('Comment', `delays.${i}.comment`, r.comment)}
      ${del('delays', i)}</div>`).join('');
  $('delayList').innerHTML = (rows || empty('No delays logged.')) + '<button type="button" class="add" data-add="delays">Add delay</button>';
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
  $('captureBody').innerHTML = Object.entries(DATASETS).map(([k, l]) => select(l, `@settings.capture.${k}`, settings.capture[k], CAPTURE)).join('');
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
      ${select('Material', `@settings.trucks.${i}.material`, r.material || '', settings.materials.map(m => m.name).filter(Boolean), 'All materials')}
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
// hide what this site doesn't capture, so supervisors only see what they fill in
function applyCapture() {
  const cap = cfg().capture, noProd = cap.production === 'none', noEq = cap.equipment === 'none', noDl = cap.delays === 'none';
  $('production').hidden = noProd;
  $('equipment').hidden = noEq && noDl;
  ['equipMode', 'equipmentList'].forEach(id => { $(id).hidden = noEq; });
  ['delaysHead', 'delayMode', 'delayList'].forEach(id => { $(id).hidden = noDl; });
  $('equipment').querySelector('h2').textContent = noEq ? 'Delays' : noDl ? 'Equipment' : 'Equipment and delays';
  document.querySelectorAll('#reportNav a').forEach(a => {
    if (a.hash === '#production') a.hidden = noProd;
    if (a.hash === '#equipment') { a.hidden = noEq && noDl; a.textContent = noEq ? 'Delays' : 'Equipment'; }
  });
}
function renderAll() {
  renderDetails(); renderSafety(); renderProduction(); renderEquipment(); renderDrill(); renderHandover(); applyCapture();
  $('setupBanner').hidden = hasSetup();
  update();
}
function rerenderEverything() { renderAll(); if (!$('setupView').hidden) renderSetup(); }

/* ---------- live totals ---------- */
function update() {
  const c = calc(), issues = validate(c);
  const setOut = (k, v) => { const o = document.querySelector(`[data-c="${k}"]`); if (o) o.textContent = v; };
  c.prod.forEach((p, i) => { setOut(`p${i}bcm`, fmtN(p.bcm)); setOut(`p${i}t`, fmtN(p.t)); });
  c.equip.forEach((e, i) => {
    setOut(`e${i}op`, fmtN(e.op, 1)); setOut(`e${i}av`, pct(e.avail)); setOut(`e${i}ut`, pct(e.util));
    for (const k of ['smuEnd', 'opHrs', 'downHrs']) { const el = $(`f-equipment-${i}-${k}`); if (el) el.classList.toggle('bad', issues.units.has(i)); }
    const u = $(`f-equipment-${i}-unit`); if (u) u.classList.toggle('bad', issues.dupes.has(i));
  });
  report.delays.forEach((r, i) => { const el = $(`f-delays-${i}-start`); if (el) el.classList.toggle('bad', issues.overlaps.has(i)); });
  c.drill.forEach((d, i) => setOut(`d${i}mph`, fmtN(d.mph, 1)));

  const est = c.ps === 'manual' || c.ps === 'fallback', none = c.ps === 'none';
  const share = c.target && c.bcm != null ? c.bcm / c.target : null;
  const u = (v, unit) => v === '–' ? v : `${v}<small>${unit}</small>`;
  const kpi = (label, value) => `<div class="kpi"><span>${label}</span><b>${value}</b></div>`;
  $('kpis').innerHTML = (none ? '' : `
    <div class="kpi main"><span>${est ? 'Estimated BCM moved' : 'BCM moved, reported by FMS'}${c.target ? ` · target ${fmt(c.target)} BCM` : ''}</span><b>${u(fmtN(c.bcm), 'BCM')}</b>
      ${c.target ? `<div class="meter" role="img" aria-label="${pct(share)} of target"><i style="width:${Math.min(100, (share || 0) * 100)}%"></i></div><span>${share != null ? pct(share) + ' of target' : 'No loads yet'}</span>` : '<span>Set a target in Site setup to track progress</span>'}</div>
    ${kpi('Truck loads', u(fmtN(c.loads), 'loads'))}
    ${kpi(est ? 'Estimated tonnes' : 'Tonnes', u(fmtN(c.tonnes), 't'))}`) +
    kpi('Metres drilled', u(fmtN(c.metres), 'm')) +
    (c.es === 'none' && c.ds === 'none' ? '' : kpi('Availability', pct(c.avail)) + kpi('Utilisation', pct(c.util))) +
    kpi('Safety items', c.safety);
  $('barStats').innerHTML = (none ? '' : `<span>${est ? 'Est. BCM' : 'BCM'} <b>${fmtN(c.bcm)}</b></span><span>Loads <b>${fmtN(c.loads)}</b></span><span>Tonnes <b>${fmtN(c.tonnes)}</b></span>`) + `<span>Metres <b>${fmtN(c.metres)}</b></span>`;
  // status: saved, still to fill in, figures that don't add up, ready
  const todo = missing(c).length, errs = issues.list.length;
  $('btnFinal').disabled = !!(todo || errs);
  $('btnFinal').title = todo || errs ? 'Clear the checks above to mark it final' : '';
  const showCfg = report.configLocked && !sameConfig();
  $('configNote').hidden = !showCfg;
  if (showCfg) $('configText').textContent = `Its truck factors, densities, capture modes and target are the ones saved ${report.config.takenAt ? 'on ' + new Date(report.config.takenAt).toLocaleString('en-AU', { day: 'numeric', month: 'short', year: 'numeric', hour: 'numeric', minute: '2-digit' }) : 'with the report'}, which differ from this device's site setup. That keeps old figures from changing.`;
  $('barStatus').innerHTML = `<span class="status ${saveState === 'idle' ? 'saving' : saveState}">${STATE_LABEL[saveState]}</span>` +
    (errs ? `<span class="status error">${errs} ${errs === 1 ? 'error' : 'errors'}</span>` : '') +
    (todo ? `<span class="status incomplete">${todo} to fill in</span>` : '') +
    (!errs && !todo ? '<span class="status ready">Ready to export</span>' : '');
  const d = report.details;
  $('headline').textContent = [settings.site, d.pit, d.date && new Date(d.date + 'T00:00').toLocaleDateString('en-AU', { weekday: 'short', day: 'numeric', month: 'short' }), d.shift && d.shift + ' shift'].filter(Boolean).join(' · ') || 'New report';
  $('reportId').innerHTML = `Report <b>${esc(report.id)}</b> · <span class="status ${report.status === 'final' ? 'ready' : 'incomplete'}">${report.status === 'final' ? 'Final' : 'Draft'}</span> · ${report.revision ? `revision ${report.revision}, last exported ${new Date(report.exportedAt).toLocaleString('en-AU', { day: 'numeric', month: 'short', hour: 'numeric', minute: '2-digit' })}. The next export is revision ${report.revision + 1}.` : 'not exported yet. The first export is revision 1.'}`;
  renderChecks(c, issues);
}

// checks that flag figures that don't add up, without changing them
function validate(c = calc()) {
  const list = [], units = new Set(), dupes = new Set(), overlaps = new Set(), H = c.H;
  const name = e => e.unit || 'A unit';
  const seen = {};
  c.equip.forEach((e, i) => { const k = (e.unit || '').trim().toUpperCase(); if (!k) return; (seen[k] = seen[k] || []).push(i); });
  Object.values(seen).filter(a => a.length > 1).forEach(a => { a.forEach(i => dupes.add(i)); list.push(`${c.equip[a[0]].unit} is listed ${a.length} times on the equipment list.`); });
  c.equip.forEach((e, i) => {
    if (e.op != null && e.op < 0) { units.add(i); list.push(`${name(e)}: SMU end is lower than SMU start (${fmtN(e.op, 1)} hrs).`); }
    if (e.down != null && e.down > H) { units.add(i); list.push(`${name(e)}: ${fmtN(e.down, 1)} hrs of down time is more than the ${H} hr shift.`); }
    if (e.op != null && e.op >= 0 && e.availHrs != null && e.availHrs >= 0 && e.op > e.availHrs + 0.05) { units.add(i); list.push(`${name(e)}: ${fmtN(e.op, 1)} operating hrs is more than the ${fmtN(e.availHrs, 1)} hrs it was available.`); }
    else if (e.op != null && e.availHrs == null && e.op > H + 0.05) { units.add(i); list.push(`${name(e)}: ${fmtN(e.op, 1)} operating hrs is more than the ${H} hr shift.`); }
    if (e.op != null && e.down != null && e.standby != null && e.op >= 0 && e.op + e.down + e.standby > H + 0.05) { units.add(i); list.push(`${name(e)}: operating, down and standby hours add up to ${fmtN(e.op + e.down + e.standby, 1)}, more than the ${H} hr shift.`); }
  });
  if (c.ds !== 'none') {
    const byUnit = {};
    report.delays.forEach((d, i) => { const s0 = minsFromStart(d.start), m = val(d.minutes); if (!d.unit || s0 == null || m == null) return; (byUnit[d.unit] = byUnit[d.unit] || []).push({ i, a: s0, b: s0 + m }); });
    Object.entries(byUnit).forEach(([u, arr]) => {
      arr.sort((x, y) => x.a - y.a);
      for (let k = 1; k < arr.length; k++) if (arr[k].a < arr[k - 1].b) { overlaps.add(arr[k].i); overlaps.add(arr[k - 1].i); list.push(`${u}: two delays overlap, starting ${report.delays[arr[k - 1].i].start} and ${report.delays[arr[k].i].start}.`); }
    });
    report.delays.forEach((d, i) => { if (d.unit && c.es !== 'none' && report.equipment.length && !report.equipment.some(e => e.unit === d.unit)) list.push(`Delay ${i + 1} is for ${d.unit}, which isn't on the equipment list.`); if (val(d.minutes) != null && val(d.minutes) > H * 60) list.push(`Delay ${i + 1} is longer than the shift.`); });
  }
  return { list, units, dupes, overlaps };
}
function problems(c = calc(), issues = validate(c)) { return missing(c).concat(issues.list); }
// things still to fill in, as opposed to figures that don't add up
function missing(c = calc()) {
  const p = [], d = report.details;
  if (!d.date) p.push('Add the shift date.');
  if (!d.supervisor.trim()) p.push('Add the supervisor name.');
  if (!report.safety.prestart) p.push('Tick the pre-start box, or note why it was missed.');
  if (c.ps !== 'none' && !c.prod.length) p.push('No production lines yet.');
  c.prod.forEach((r, i) => {
    if (c.ps === 'fms') { if (r.bcm == null && r.t == null) p.push(`Production line ${i + 1} has no reported BCM or tonnes.`); return; }
    if (val(r.loads) == null) return;
    if (!r.truck) p.push(`Load line ${i + 1} needs a truck type.`);
    if (!r.material) p.push(`Load line ${i + 1} needs a material.`);
    if (r.truck && r.material && r.bcmPer == null) p.push(`There's no truck factor for a ${r.truck} carrying ${r.material}. Add one in Site setup.`);
    if (r.material && r.sg == null) p.push(`There's no bank density for ${r.material}, so its tonnes are left blank.`);
  });
  return p;
}
function renderChecks(c, issues) {
  const todo = missing(c), errs = issues.list;
  $('checks').innerHTML = !todo.length && !errs.length ? '<div class="ok">Everything needed is filled in and the figures add up. Ready to export.</div>'
    : (errs.length ? `<div class="group">Figures that don't add up</div>` + errs.map(t => `<div class="err">${esc(t)}</div>`).join('') : '')
    + (todo.length ? `<div class="group">Still to fill in</div>` + todo.map(t => `<div class="todo">${esc(t)}</div>`).join('') : '')
    + '<div class="tiny muted">You can still export with these open. Figures are never changed to make them fit.</div>';
}

/* ---------- state edits ---------- */
function setPath(path, value) {
  const isSet = path.startsWith('@settings.');
  if (!isSet && report.status === 'final') report.status = 'draft';
  const parts = (isSet ? path.slice(10) : path).split('.');
  let o = isSet ? settings : report;
  for (let i = 0; i < parts.length - 1; i++) o = o[parts[i]];
  o[parts.at(-1)] = value;
}
function getList(name) {
  if (name.startsWith('@settings.')) return name.slice(10).split('.').reduce((o, k) => o[k], settings);
  return name.split('.').reduce((o, k) => o[k], report);
}
let saveTimer, saveState = 'idle';
function save() {
  report.updated = new Date().toISOString();
  clearTimeout(saveTimer);
  try {
    localStorage.setItem(KEY, JSON.stringify(report)); localStorage.setItem(SKEY, JSON.stringify(settings));
    const t = 'Saved on this device at ' + new Date().toLocaleTimeString('en-AU', { hour: 'numeric', minute: '2-digit' });
    $('saved').textContent = t; $('barSaved').textContent = t; saveState = 'saved';
  } catch {
    $('saved').textContent = $('barSaved').textContent = 'Not saving on this device. Export to keep a copy.'; saveState = 'error';
  }
  paintSaved();
  window.claude?.hot?.snapshot?.(() => ({ report, settings }));
}
const saveSoon = () => { clearTimeout(saveTimer); if (saveState !== 'error') saveState = 'saving'; paintSaved(); saveTimer = setTimeout(save, 250); };
function paintSaved() { const el = document.querySelector('#barStatus .status'); if (!el) return; el.className = `status ${saveState === 'idle' ? 'saving' : saveState}`; el.textContent = STATE_LABEL[saveState]; }
const STATE_LABEL = { idle: 'Nothing to save yet', saving: 'Saving…', saved: 'Saved', error: 'Not saving' };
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
  // older browsers send no input event for ticks and dropdowns
  setPath(p, e.target.type === 'checkbox' ? e.target.checked : e.target.value);
  if (/^equipment\.\d+\.(unit|type)$/.test(p)) { renderProduction(); renderEquipment(); update(); }
  if (p === 'details.crew') { applyCrew(); renderAll(); save(); }
  if (/^personnel\.\d+\.present$/.test(p)) { renderCrew(); renderEquipment(); update(); }
  if (p.startsWith('@settings.')) { renderAll(); setupKpis(); }
  if (p.startsWith('fallback.')) { renderAll(); save(); }
});

const ROW = {
  'safety': () => ({ type: 'Hazard', time: '', desc: '', action: '', reported: '' }),
  'production': () => ({ digger: '', material: '', source: '', dest: '', truck: cfg().trucks[0]?.type || '', loads: '', bcm: '', tonnes: '' }),
  'equipment': () => ({ unit: '', type: 'Truck', operator: '', smuStart: '', smuEnd: '', opHrs: '', downHrs: '', standbyHrs: '' }),
  'delays': () => ({ unit: '', code: 'BD', start: '', minutes: '', comment: '' }),
  'drill': () => ({ rig: '', pattern: '', holes: '', metres: '', hours: '' }),
  'trucks': () => ({ type: '', material: '', bcm: '' }),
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
  n.equipment = old.equipment.map(e => ({ ...e, smuStart: e.smuEnd, smuEnd: '', opHrs: '', downHrs: '', standbyHrs: '' }));
  n.personnel = old.personnel.map(x => ({ ...x, present: true }));
  n.production = old.production.map(p => ({ ...p, loads: '', bcm: '', tonnes: '' }));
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

/* ---------- section tabs follow the scroll ---------- */
if ('IntersectionObserver' in window) {
  const links = [...document.querySelectorAll('#reportNav a')];
  const seen = new Map();
  const io = new IntersectionObserver(es => {
    es.forEach(e => seen.set(e.target.id, e.isIntersecting ? e.boundingClientRect.top : null));
    const vis = [...seen].filter(([, t]) => t != null).sort((a, b) => a[1] - b[1])[0];
    if (vis) links.forEach(a => a.classList.toggle('on', a.hash === '#' + vis[0]));
  }, { rootMargin: '-130px 0px -55% 0px' });
  links.forEach(a => { const s = document.querySelector(a.hash); if (s) io.observe(s); });
}

/* ---------- FMS import (CSV) ---------- */
function parseCsv(text) {
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) { if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; } else if (ch === '"') q = false; else cell += ch; }
    else if (ch === '"') q = true;
    else if (ch === ',' || ch === ';' || ch === '\t') { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += ch;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows.map(r => r.map(x => x.trim())).filter(r => r.some(Boolean));
}
const COLS = {
  production: { digger: /^(excavator|loader|digger|loading unit|loader id|unit)$/, material: /^(material|material type)$/, source: /^(source|block|from|origin)$/, dest: /^(destination|dest|to|dump|dump location)$/, loads: /^(loads|trips|load count|truck loads)$/, bcm: /^(bcm|volume|bcm moved|bank volume)$/, tonnes: /^(tonnes|tons|t|payload|tonnage)$/ },
  equipment: { unit: /^(unit|equipment|equipment id|machine|asset)$/, type: /^(type|class|equipment type)$/, operator: /^(operator|operator name)$/, opHrs: /^(operating|operating hrs|operating hours|op hrs|run hours|working hours)$/, downHrs: /^(down|down hrs|down hours|downtime|breakdown hours)$/, standbyHrs: /^(standby|standby hrs|standby hours|idle|idle hours)$/ },
  delays: { unit: /^(unit|equipment|equipment id|machine|asset)$/, code: /^(code|delay code|reason code)$/, start: /^(start|start time|time)$/, minutes: /^(minutes|duration|duration min|duration mins|mins)$/, hours: /^(hours|duration hrs|duration hours)$/, comment: /^(comment|comments|notes|description|reason)$/ },
};
const CONTEXT = { date: /^(date|shift date|report date)$/, shift: /^(shift|shift name|crew shift)$/, site: /^(site|mine|site name)$/ };
const NUMERIC = ['loads', 'bcm', 'tonnes', 'opHrs', 'downHrs', 'standbyHrs', 'minutes', 'hours'];
const REQUIRED = { production: [['digger'], ['bcm', 'tonnes']], equipment: [['unit'], ['opHrs']], delays: [['unit'], ['minutes', 'hours']] };
const FIELD_NAME = { digger: 'Excavator', material: 'Material', source: 'Source', dest: 'Destination', loads: 'Loads', bcm: 'BCM', tonnes: 'Tonnes', unit: 'Unit', type: 'Type', operator: 'Operator', opHrs: 'Operating hrs', downHrs: 'Down hrs', standbyHrs: 'Standby hrs', code: 'Delay code', start: 'Start', minutes: 'Minutes', hours: 'Hours', comment: 'Comment', date: 'Date', shift: 'Shift', site: 'Site' };
// dates in an FMS file: 2026-12-27, 27/12/2026 or 27-12-26
const isoDate = v => {
  v = String(v || '').trim(); let m;
  if ((m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  if ((m = v.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})/))) return `${m[3].length === 2 ? '20' + m[3] : m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return null;
};
const shiftOf = v => { const t = String(v || '').trim().toLowerCase(); return /^(d|day|ds|day shift|days)$/.test(t) ? 'Day' : /^(n|night|ns|night shift|nights)$/.test(t) ? 'Night' : null; };
// Checks an FMS export before anything goes into the report. Pure, so the tests can call it directly.
function checkImport(ds, text, ctx = { date: report.details.date, shift: report.details.shift, site: cfg().site, fleet: settings.fleet.map(f => f.unit).filter(Boolean) }) {
  const rows = parseCsv(text), out = { ds, map: {}, problems: [], warnings: [], items: [], skipped: [], total: Math.max(rows.length - 1, 0) };
  if (rows.length < 2) { out.problems.push('The file has no rows under the heading row.'); return out; }
  const head = rows[0].map(h => h.toLowerCase().replace(/[()]/g, '').replace(/\s+/g, ' ').trim());
  const fields = { ...COLS[ds], ...CONTEXT };
  for (const [k, re] of Object.entries(fields)) {
    const hits = head.map((h, j) => re.test(h) ? j : -1).filter(j => j >= 0);
    if (hits.length > 1) out.problems.push(`Two columns could be ${FIELD_NAME[k] || k}: ${hits.map(j => rows[0][j]).join(' and ')}. Rename one in the file.`);
    if (hits.length) out.map[k] = hits[0];
  }
  for (const group of REQUIRED[ds]) if (!group.some(k => out.map[k] != null)) out.problems.push(`No ${group.map(k => FIELD_NAME[k]).join(' or ')} column was found.`);
  out.unmapped = rows[0].filter((h, j) => !Object.values(out.map).includes(j) && h);
  if (out.map.date == null && out.map.shift == null) out.warnings.push("The file has no date or shift column, so it can't be checked against this shift. Only import it if you know it's this shift's data.");
  if (out.problems.length) return out;
  const fleet = new Map((ctx.fleet || []).map(u => [u.trim().toUpperCase(), u]));
  const get = (r, k) => out.map[k] != null ? (r[out.map[k]] || '').trim() : '';
  rows.slice(1).forEach((r, idx) => {
    const line = idx + 2, why = [];
    if (out.map.date != null) { const dt = isoDate(get(r, 'date')); if (!dt) why.push(`date "${get(r, 'date')}" isn't a date`); else if (ctx.date && dt !== ctx.date) why.push(`date ${dt} isn't this shift's date (${ctx.date})`); }
    if (out.map.shift != null) { const sh = shiftOf(get(r, 'shift')); if (!sh) why.push(`shift "${get(r, 'shift')}" isn't day or night`); else if (ctx.shift && sh !== ctx.shift) why.push(`${sh.toLowerCase()} shift, not ${ctx.shift.toLowerCase()} shift`); }
    if (out.map.site != null && ctx.site && get(r, 'site') && get(r, 'site').toLowerCase() !== String(ctx.site).toLowerCase()) why.push(`site "${get(r, 'site')}" isn't ${ctx.site}`);
    for (const k of NUMERIC) { const v = get(r, k); if (v !== '' && !(isFinite(Number(v)) && Number(v) >= 0)) why.push(`${FIELD_NAME[k]} "${v}" isn't a number of 0 or more`); }
    const idField = ds === 'production' ? 'digger' : 'unit';
    let unit = get(r, idField);
    if (!unit) why.push(`no ${FIELD_NAME[idField].toLowerCase()}`);
    else if (fleet.size) { const known = fleet.get(unit.toUpperCase()); if (!known) why.push(`${unit} isn't in this site's fleet`); else unit = known; }
    if (why.length) { out.skipped.push({ line, why }); return; }
    if (ds === 'production') out.items.push({ ...ROW.production(), truck: '', digger: unit, material: get(r, 'material'), source: get(r, 'source'), dest: get(r, 'dest'), loads: get(r, 'loads'), bcm: get(r, 'bcm'), tonnes: get(r, 'tonnes') });
    else if (ds === 'equipment') out.items.push({ ...ROW.equipment(), unit, type: EQUIP_TYPES.find(t => t.toLowerCase() === get(r, 'type').toLowerCase()) || settings.fleet.find(f => f.unit === unit)?.type || (get(r, 'type') ? 'Other' : 'Truck'), operator: get(r, 'operator'), opHrs: get(r, 'opHrs'), downHrs: get(r, 'downHrs'), standbyHrs: get(r, 'standbyHrs') });
    else {
      const mins = get(r, 'minutes') || (get(r, 'hours') !== '' ? String(Math.round(Number(get(r, 'hours')) * 60)) : '');
      const code = get(r, 'code').toUpperCase(), known = DELAY_CODES.some(c => c[0] === code);
      out.items.push({ unit, code: known ? code : 'OT', start: get(r, 'start').slice(0, 5), minutes: mins, comment: [known ? '' : get(r, 'code'), get(r, 'comment')].filter(Boolean).join(' · ') });
    }
  });
  return out;
}
function importPreview(res) {
  const ds = res.ds, list = Object.entries(res.map).sort((a, b) => a[1] - b[1]);
  const cols = ds === 'production' ? ['digger', 'material', 'loads', 'bcm', 'tonnes'] : ds === 'equipment' ? ['unit', 'type', 'opHrs', 'downHrs', 'standbyHrs'] : ['unit', 'code', 'start', 'minutes', 'comment'];
  return (res.problems.length ? `<div class="checks">${res.problems.map(t => `<div class="err">${esc(t)}</div>`).join('')}</div><p class="muted">Nothing will be imported. Fix the file and try again.</p>` : `
    <p><b>${res.items.length} of ${res.total} rows</b> are ready for ${esc(report.details.shift.toLowerCase())} shift on ${esc(report.details.date)}${res.skipped.length ? `, and ${res.skipped.length} will be skipped` : ''}.</p>
    ${res.warnings.map(t => `<div class="checks"><div class="todo">${esc(t)}</div></div>`).join('')}
    ${res.skipped.length ? `<h3>Skipped</h3><div class="checks">${res.skipped.slice(0, 8).map(x => `<div class="err">Row ${x.line}: ${esc(x.why.join('; '))}</div>`).join('')}${res.skipped.length > 8 ? `<div class="tiny muted">and ${res.skipped.length - 8} more</div>` : ''}</div>` : ''}
    ${res.items.length ? `<h3>First rows</h3><div class="scroll"><table class="preview"><tr>${cols.map(k => `<th>${FIELD_NAME[k]}</th>`).join('')}</tr>${res.items.slice(0, 5).map(it => `<tr>${cols.map(k => `<td>${esc(it[k])}</td>`).join('')}</tr>`).join('')}</table></div>` : ''}`) +
    `<h3>How the columns were read</h3><p class="tiny">${list.map(([k, j]) => `${esc(FIELD_NAME[k] || k)} ← column ${j + 1}`).join(' · ')}${res.unmapped?.length ? `<br>Not used: ${res.unmapped.map(esc).join(', ')}` : ''}</p>`;
}
document.addEventListener('change', async e => {
  const ds = e.target.dataset?.import; if (!ds) return;
  const file = e.target.files?.[0]; e.target.value = '';
  if (!file) return;
  const say = t => { const el = $(`msg-${ds}`); if (el) el.textContent = t; };
  let res;
  try { res = checkImport(ds, await file.text()); } catch (err) { say(`That file couldn't be read (${err.message || err}).`); return; }
  const dlg = $('importDlg');
  $('importTitle').textContent = `Check the ${DATASETS[ds].toLowerCase()} import`;
  $('importBody').innerHTML = importPreview(res);
  const go = $('importGo'), list = ds === 'equipment' ? 'equipment' : ds;
  go.hidden = !!res.problems.length || !res.items.length;
  go.textContent = report[list].length ? `Replace ${report[list].length} lines with ${res.items.length}` : `Import ${res.items.length} rows`;
  const yes = await new Promise(r => { dlg.onclose = () => r(dlg.returnValue === 'yes'); dlg.returnValue = ''; dlg.showModal(); });
  if (!yes || res.problems.length || !res.items.length) { say(res.problems.length ? "That file wasn't imported. The preview lists what to fix." : 'Import cancelled. Nothing changed.'); return; }
  report[list] = res.items;
  if (report.status === 'final') report.status = 'draft';
  renderAll(); save();
  say(`Imported ${res.items.length} ${DATASETS[ds].toLowerCase()} lines from the FMS export${res.skipped.length ? `, skipped ${res.skipped.length}` : ''}. They're marked as reported by FMS.`);
});
$('btnUseCurrent').onclick = async () => {
  if (!await ask("Work this report out again with the device's current site setup? Truck factors, densities, capture modes and the target change to today's, so its figures may change. The next export records the new settings.")) return;
  report.config = snapConfig(); renderAll(); save();
};

/* expose for export.js */
window.Shift = { get report() { return report; }, get settings() { return settings; }, defaultSettings, calc, validate, missing, cfg, snapConfig, checkImport, parseCsv, SCHEMA_VERSION, src, srcLabel, SOURCE_LABEL, DATASETS, val, save: () => save(), refresh: () => update(), problems, delayCat, delayName, DELAY_CODES, fmt, pct, num };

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
    $('saved').textContent = $('barSaved').textContent = t; saveState = 'saved'; paintSaved();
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
    report.fallback = Object.assign({ production: false, equipment: false, delays: false }, report.fallback);
    // keep the settings the report was made with: its own copy, or the site setup saved in the file
    if (!report.config && saved.settings) report.config = JSON.parse(JSON.stringify(Object.fromEntries(CONFIG_KEYS.map(k => [k, saved.settings[k]]))));
    report.configLocked = !!report.config;
    if (!report.status) report.status = 'draft';
    settings.capture = Object.assign({ production: 'manual', equipment: 'manual', delays: 'manual' }, settings.capture);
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
