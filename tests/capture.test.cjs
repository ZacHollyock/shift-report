// Switching how a site captures figures changes what is shown and labelled, never the export's structure.
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadApp, tableRows } = require('./helpers.cjs');

test('switching capture modes: labels, hidden sections and figures follow the mode', async () => {
  const app = await loadApp(); await app.sample();
  const { doc, S } = app;
  assert.equal(S.srcLabel('production'), 'Estimated from truck factors');
  assert.ok(S.calc().bcm > 0);

  await app.capture('production', 'fms');
  assert.equal(S.srcLabel('production'), 'Reported by FMS');
  assert.equal(S.calc().bcm, null, 'manual loads are not turned into FMS figures');

  app.set('f-fallback-production', true);
  assert.equal(S.srcLabel('production'), 'Estimated from truck factors (FMS unavailable)');
  assert.ok(S.calc().bcm > 0);
  app.set('f-fallback-production', false);

  await app.capture('production', 'none');
  assert.equal(doc.getElementById('production').hidden, true);
  assert.ok(![...doc.querySelectorAll('#reportNav a')].some(a => a.hash === '#production' && !a.hidden));
  assert.equal(S.calc().bcm, null);
  assert.ok(!S.missing().some(t => /production/i.test(t)), 'no production line is asked for');

  await app.capture('delays', 'none');
  const ex01 = S.calc().equip.find(e => e.unit === 'EX01');
  assert.equal(ex01.down, null, 'down time is unknown, not 0');
  assert.equal(ex01.avail, null, 'availability is blank, not 100%');
  assert.equal(doc.getElementById('delaysHead').hidden, true);
  assert.deepEqual(app.errors, []);
});

test('every export has the same three tables and columns, whatever is captured', async () => {
  const shapes = [];
  for (const mode of ['manual', 'fms', 'none']) {
    const app = await loadApp(); await app.sample();
    await app.capture('production', mode); await app.capture('equipment', mode === 'none' ? 'none' : mode);
    const out = await app.exportWb(false);
    const p = tableRows(out.wb, 'Data_Production'), e = tableRows(out.wb, 'Data_Equipment'), m = tableRows(out.wb, 'ReportMetadata');
    assert.ok(out.wb.getWorksheet('Data_Production').getTable('ProductionData'));
    assert.ok(out.wb.getWorksheet('Data_Equipment').getTable('EquipmentData'));
    assert.ok(out.wb.getWorksheet('ReportMetadata').getTable('ReportMetadata'));
    assert.equal(m.rows.length, 1);
    assert.equal(m.rows[0].ProductionCapture, mode);
    assert.equal(m.rows[0].SchemaVersion, '1.0');
    if (mode === 'none') {
      assert.equal(p.rows.length, 1); assert.equal(p.rows[0].RowType, 'NoData'); assert.equal(p.rows[0].BCM, null);
      assert.equal(e.rows[0].RowType, 'NoData');
    }
    shapes.push(JSON.stringify([p.head, e.head, m.head]));
  }
  assert.equal(new Set(shapes).size, 1, 'same columns in manual, FMS and not-captured exports');
});
