// Loads the real page and scripts into jsdom, so tests drive the app the way a supervisor would.
const { JSDOM } = require('jsdom');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const root = path.join(__dirname, '..');
const read = f => fs.readFileSync(path.join(root, f), 'utf8');
const sleep = ms => new Promise(r => setTimeout(r, ms));

async function loadApp({ storage } = {}) {
  const html = read('index.html').replace(/<script[^>]*src=[^>]*><\/script>/g, '');
  const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://example.test/', pretendToBeVisual: true });
  const w = dom.window, errors = [];
  w.addEventListener('error', e => errors.push(e.message));
  if (storage) for (const [k, v] of Object.entries(storage)) w.localStorage.setItem(k, v);
  // dialogs answer themselves; set w.answer = false to say no
  w.answer = true;
  w.HTMLDialogElement.prototype.showModal = function () { this.open = true; setTimeout(() => { this.open = false; this.returnValue = w.answer ? 'yes' : 'no'; this.dispatchEvent(new w.Event('close')); }, 0); };
  w.HTMLAnchorElement.prototype.click = function () {};
  w.scrollTo = () => {}; w.URL.createObjectURL = () => 'blob:test'; w.URL.revokeObjectURL = () => {};
  w.Element.prototype.scrollIntoView = function () {};
  w.eval(read('vendor/exceljs.min.js'));
  for (const f of ['app.js', 'export.js', 'setup-io.js']) w.eval(read(f));
  const doc = w.document, S = w.Shift;
  const app = {
    w, doc, S, errors,
    get report() { return S.report; },
    set(id, value) {
      const el = doc.getElementById(id); if (!el) throw new Error('no field ' + id);
      if (el.type === 'checkbox') el.checked = value; else el.value = value;
      el.dispatchEvent(new w.Event('input', { bubbles: true }));
      el.dispatchEvent(new w.Event('change', { bubbles: true }));
    },
    click: id => doc.getElementById(id).click(),
    async sample() { doc.getElementById('btnSample').click(); await sleep(20); },
    async exportWb(final = false) {
      w.ShiftLastExport = null;
      await w.ShiftExport(final);
      const last = w.ShiftLastExport; if (!last) return null;
      const wb = new ExcelJS.Workbook(); await wb.xlsx.load(Buffer.from(last.buf));
      return { name: last.name, buf: Buffer.from(last.buf), wb };
    },
    async importCsv(ds, csv) {
      const inp = doc.querySelector(`[data-import="${ds}"]`); if (!inp) throw new Error('no import for ' + ds);
      Object.defineProperty(inp, 'files', { value: [{ text: async () => csv }], configurable: true });
      inp.dispatchEvent(new w.Event('change', { bubbles: true })); await sleep(60);
    },
    async openFile(buf) {
      const inp = doc.getElementById('reportUpload');
      const u = new w.Uint8Array(buf.length); u.set(buf);   // the page's own ArrayBuffer type
      Object.defineProperty(inp, 'files', { value: [{ name: 'report.xlsx', arrayBuffer: async () => u.buffer }], configurable: true });
      const msg = doc.getElementById('hereMsg'), before = msg.textContent;
      inp.dispatchEvent(new w.Event('change', { bubbles: true }));
      for (let i = 0; i < 100 && msg.textContent === before; i++) await sleep(30);   // reading the workbook takes a moment
      return msg.textContent;
    },
    async capture(ds, mode) { S.settings.capture[ds] = mode; S.save(); app.rerender(); },
    rerender() { const el = doc.createElement('select'); el.dataset.p = '@settings.site'; el.innerHTML = `<option>${S.settings.site}</option>`; doc.body.append(el); el.dispatchEvent(new w.Event('change', { bubbles: true })); el.remove(); },
  };
  return app;
}

// rows of an Excel table as objects
function tableRows(wb, sheet) {
  const ws = wb.getWorksheet(sheet);
  const head = ws.getRow(1).values.slice(1);
  const out = [];
  ws.eachRow((row, i) => { if (i === 1) return; const v = row.values.slice(1); if (!v.some(x => x != null && x !== '') || String(v[0] ?? '').startsWith('Snapshot')) return; const o = {}; head.forEach((h, j) => { if (h && !String(h).startsWith('Snapshot')) o[h] = v[j] ?? null; }); out.push(o); });
  return { head: head.filter(h => h && !String(h).startsWith('Snapshot')), rows: out };
}

module.exports = { loadApp, tableRows, sleep };
