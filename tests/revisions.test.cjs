// Revised exports must not duplicate records downstream, and only valid reports can be final.
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadApp, tableRows } = require('./helpers.cjs');

// what a pipeline does with a folder of exports: final rows only, newest revision of each report
function ingest(files) {
  const rows = files.flatMap(f => tableRows(f.wb, 'Data_Production').rows).filter(r => r.Status === 'Final' && r.RowType === 'Line');
  const latest = {};
  rows.forEach(r => { latest[r.ReportID] = Math.max(latest[r.ReportID] || 0, r.Revision); });
  return rows.filter(r => r.Revision === latest[r.ReportID]);
}

test('exporting a revised report does not duplicate records', async () => {
  const app = await loadApp(); await app.sample();
  const rev1 = await app.exportWb(true);
  assert.equal(app.report.revision, 1);
  assert.match(rev1.name, /rev 1 - FINAL\.xlsx$/);
  const lines = app.report.production.length;

  app.set('f-production-0-loads', '150');                 // a correction after sending
  assert.equal(app.report.status, 'draft', 'a change makes a final report a draft again');
  const rev2 = await app.exportWb(true);
  assert.equal(app.report.revision, 2);
  assert.equal(rev2.wb.getWorksheet('ReportMetadata').getRow(2).getCell(3).value, 2);

  const loaded = ingest([rev1, rev2]);
  assert.equal(loaded.length, lines, 'one row per production line, not two');
  assert.equal(new Set(loaded.map(r => `${r.ReportID}#${r.LineNo}`)).size, lines);
  assert.ok(loaded.every(r => r.Revision === 2));
  assert.equal(loaded.find(r => r.LineNo === 1).Loads, 150);
});

test('drafts can always be exported, but final needs every check to pass', async () => {
  const app = await loadApp(); await app.sample();
  const r = app.report;
  r.delays.push({ unit: r.delays[0].unit, code: 'BD', start: r.delays[0].start, minutes: '30', comment: 'overlaps' });
  app.S.refresh();
  assert.equal(app.doc.getElementById('btnFinal').disabled, true);

  assert.equal(await app.exportWb(true), null, 'final export is refused');
  assert.equal(r.revision, 0);
  assert.match(app.doc.getElementById('exportMsg').textContent, /can't be marked final/);

  const draft = await app.exportWb(false);
  assert.match(draft.name, /DRAFT\.xlsx$/);
  const meta = tableRows(draft.wb, 'ReportMetadata').rows[0];
  assert.equal(meta.Status, 'Draft');
  assert.equal(meta.ValidationStatus, 'Failed');
  assert.ok(meta.ErrorCount >= 1);
  assert.equal(ingest([draft]).length, 0, 'drafts are left out of the pipeline');
});
