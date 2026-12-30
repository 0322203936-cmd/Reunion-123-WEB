// ============================================================================
// REQUERIMIENTO VS PROYECCION: keeps the "Append" sheet live (the server rebuilds it from
// PegarData and Plan de cosecha and announces it on /api/events)
// ============================================================================

(function () {
  const App = () => window.MauriApp;

  // Append is big and can take a while to arrive: by then the user may be in another book, so it goes
  // into the Requerimiento Vs Proyeccion book (never the open one) and is only drawn if that is still open
  async function sameSheet(a, b) {
    if (!a || !a.cells || !b || !b.cells) return false;
    const props = s => JSON.stringify(Object.keys(s).filter(k => !['cells', 'filterHiddenRows', 'filters', 'maxRow', 'maxCol'].includes(k)).sort().map(k => [k, s[k]]));
    if (props(a) !== props(b)) return false;
    const coords = Object.keys(b.cells);
    if (coords.length !== Object.keys(a.cells).length) return false;
    for (let i = 0; i < coords.length; i++) {
      const x = a.cells[coords[i]], y = b.cells[coords[i]];
      if (x !== y && (!x || !y || x.v !== y.v || x.f !== y.f || x.e !== y.e || ((x.s || y.s) && JSON.stringify(x.s) !== JSON.stringify(y.s)))) return false;
      if (i % 20000 === 19999) await new Promise(resolve => setTimeout(resolve, 0));
    }
    return true;
  }

  let inFlight = null;
  let again = false;
  let openedBook = null;
  function refreshAppend() {
    if (inFlight) { again = true; return inFlight; }
    inFlight = (async () => {
      const app = App();
      if (!app || app.getWorkbookKey?.() !== 'rvp') return;
      if (!app.getWorkbook() || app.busy() || app.editing()) { setTimeout(refreshAppend, 200); return; }
      const res = await fetch('/api/sheet?wb=rvp&name=Append', { cache: 'no-store' });
      if (!res.ok) return;
      const sheet = await res.json();
      const wb = app.getCachedWorkbook ? app.getCachedWorkbook('rvp') : null;
      if (!wb || !wb.sheets) return;
      const simulating = window.MauriSim && window.MauriSim.active();
      // the same Append this page already has: nothing to calculate or draw again
      if (!simulating && await sameSheet(wb.sheets.Append, sheet)) return;
      wb.sheets.Append = sheet;
      if (!wb.sheetOrder.includes('Append')) wb.sheetOrder.push('Append');
      if (window.MauriSim && window.MauriSim.active()) { window.MauriSim.reapply(wb, 'rvp'); window.MauriSim.onRealAppend(); } // simulación encima (sim.js)
      if (app.getWorkbookKey() !== 'rvp' || app.getWorkbook() !== wb) return; // drawn when the book is opened again
      if (!simulating) {
        await app.recalcSoon();
        if (window.MauriPivot && window.MauriPivot.refreshSoon) await window.MauriPivot.refreshSoon('Append');
        return;
      }
      app.recalcAndRender();
      if (window.MauriPivot && window.MauriPivot.refreshAll) window.MauriPivot.refreshAll('Append');
    })().catch(err => console.error('Append:', err)).finally(() => {
      inFlight = null;
      if (again) { again = false; refreshAppend(); }
    });
    return inFlight;
  }

  // the Append may have changed while this page was closed: bring the pivots up to date once loaded
  (function refreshOnLoad() {
    const app = App();
    if (!app || !app.getWorkbook() || app.busy() || !window.MauriPivot || !window.MauriPivot.refreshSoon) { setTimeout(refreshOnLoad, 500); return; }
    if (app.getWorkbookKey?.() === 'rvp') opened();
  })();
  // the tables are drawn with the Append this page has; then the server's is checked, and only if it is
  // another one they are drawn again
  function opened() {
    const wb = App().getWorkbook();
    if (openedBook === wb) return;
    openedBook = wb;
    window.MauriPivot.refreshSoon('Append').then(refreshAppend);
  }

  window.addEventListener('mauri:workbook-switch', event => {
    openedBook = null;
    if (event.detail?.key !== 'rvp') return;
    opened();
  });

  window.MauriEvents.on('append', () => { refreshAppend(); });
})();
