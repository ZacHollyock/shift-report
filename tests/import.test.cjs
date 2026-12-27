// An FMS export can hold several days, shifts or sites. Only this shift's rows may come in.
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadApp } = require('./helpers.cjs');

async function fmsSite() {
  const app = await loadApp();
  await app.sample();                              // demo site: Iron Wattle, day shift
  await app.capture('production', 'fms');
  await app.capture('equipment', 'fms');
  return app;
}

test('importing the wrong shift: other dates, shifts and sites are skipped, not attributed to this shift', async () => {
  const app = await fmsSite(), d = app.report.details;
  const [y, m, dd] = d.date.split('-');
  const csv = [
    'Date,Shift,Site,Excavator,Material,Loads,BCM,Tonnes',
    `${d.date},Day,Iron Wattle (demo),EX01,Ore,120,5900,15930`,      // this shift
    `${d.date},Night,Iron Wattle (demo),EX01,Ore,110,5400,14580`,    // same day, other shift
    `2020-01-01,Day,Iron Wattle (demo),EX02,Waste,200,9800,23520`,   // other day
    `${dd}/${m}/${y},D,Iron Wattle (demo),EX02,Waste,230,11300,27120`, // this shift, other date format
    `${d.date},Day,Other Mine,EX02,Waste,99,4000,9600`,              // other site
  ].join('\n');
  const res = app.S.checkImport('production', csv);
  assert.equal(res.problems.length, 0);
  assert.equal(res.items.length, 2, 'only the two rows for this date and shift');
  assert.deepEqual(Array.from(res.skipped, s => s.line), [3, 4, 6]);
  assert.match(res.skipped[0].why.join(), /night shift, not day shift/);
  assert.match(res.skipped[1].why.join(), /isn't this shift's date/);
  assert.match(res.skipped[2].why.join(), /site "Other Mine"/);

  await app.importCsv('production', csv);
  assert.equal(app.report.production.length, 2);
  assert.equal(app.S.calc().bcm, 5900 + 11300);
  assert.equal(app.S.srcLabel('production'), 'Reported by FMS');
});

test('bad numbers and unknown units are rejected row by row', async () => {
  const app = await fmsSite(), d = app.report.details;
  const csv = ['Date,Shift,Unit,Type,Operating hrs,Down hrs,Standby hrs',
    `${d.date},Day,EX01,Excavator,10.5,0.5,1`,
    `${d.date},Day,DT11,Truck,eleven,0,0`,       // not a number
    `${d.date},Day,DT12,Truck,-2,0,0`,           // negative
    `${d.date},Day,XX99,Truck,9,0,0`,            // not in the site's fleet
    `${d.date},Day,dt14,Truck,9.5,1,0`,          // known unit, different case
  ].join('\n');
  const res = app.S.checkImport('equipment', csv);
  assert.equal(res.items.length, 2);
  assert.deepEqual(Array.from(res.items, i => i.unit), ['EX01', 'DT14']);
  assert.match(res.skipped.find(s => s.line === 3).why.join(), /"eleven" isn't a number/);
  assert.match(res.skipped.find(s => s.line === 4).why.join(), /"-2" isn't a number/);
  assert.match(res.skipped.find(s => s.line === 5).why.join(), /XX99 isn't in this site's fleet/);
});

test('missing or doubled columns stop the whole import, and nothing changes', async () => {
  const app = await fmsSite();
  const before = JSON.stringify(app.report.production);
  const noVolume = app.S.checkImport('production', 'Excavator,Material,Loads\nEX01,Ore,120');
  assert.match(noVolume.problems.join(), /No BCM or Tonnes column/);
  const doubled = app.S.checkImport('production', 'Excavator,Loader,BCM\nEX01,EX02,100');
  assert.match(doubled.problems.join(), /Two columns could be Excavator/);
  await app.importCsv('production', 'Excavator,Material,Loads\nEX01,Ore,120');
  assert.equal(JSON.stringify(app.report.production), before);
});

test('a file with no date or shift column is flagged before it can be imported', async () => {
  const app = await fmsSite();
  const res = app.S.checkImport('production', 'Excavator,BCM\nEX01,5000');
  assert.equal(res.items.length, 1);
  assert.match(res.warnings.join(), /no date or shift column/);
});

test('cancelling the preview leaves the report as it was', async () => {
  const app = await fmsSite(), d = app.report.details;
  const before = JSON.stringify(app.report.production);
  app.w.answer = false;
  await app.importCsv('production', `Date,Shift,Excavator,BCM\n${d.date},Day,EX01,5000`);
  assert.equal(JSON.stringify(app.report.production), before);
});
