// A report keeps the site settings it was made with, so a later change of truck factor can't rewrite history.
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadApp } = require('./helpers.cjs');

test('reopening an old report uses its own settings, not the device\'s current site setup', async () => {
  const a = await loadApp(); await a.sample();
  const bcm1 = a.S.calc().bcm;
  const out = await a.exportWb(false);
  assert.equal(a.report.configLocked, true);

  // the site later changes every truck factor on this device
  a.S.settings.trucks.forEach(t => { t.bcm = Number(t.bcm) * 2; }); a.S.save(); a.rerender();
  assert.equal(a.S.calc().bcm, bcm1, 'the exported report keeps its figures on the same device');

  // a second device that has the new factors opens the old file
  const b = await loadApp({ storage: { 'shiftReport.settings.v1': JSON.stringify(a.S.settings) } });
  await b.openFile(out.buf);
  assert.equal(b.report.id, a.report.id);
  assert.equal(b.S.calc().bcm, bcm1);
  assert.equal(b.doc.getElementById('configNote').hidden, false, 'the screen says it keeps its own settings');

  // only an explicit choice moves it to the current setup
  b.click('btnUseCurrent'); await new Promise(r => setTimeout(r, 30));
  assert.equal(b.S.calc().bcm, bcm1 * 2);
  assert.deepEqual([...a.errors, ...b.errors], []);
});

test('a new report follows the site setup until its first export', async () => {
  const app = await loadApp(); await app.sample();
  const bcm1 = app.S.calc().bcm;
  app.S.settings.trucks.forEach(t => { t.bcm = Number(t.bcm) * 2; }); app.rerender();
  assert.equal(app.S.calc().bcm, bcm1 * 2);
});
