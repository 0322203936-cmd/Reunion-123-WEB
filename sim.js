// ============================================================================
// SIMULACION (solo en esta PC): el asistente (o la consola) pone cambios encima de los datos reales
//   * nada simulado se guarda: mientras hay simulacion la pagina no manda escrituras al servidor
//     (salvo las acciones reales: Actualizar Data / Inventario / Inventario Viernes y el asistente)
//   * la simulacion es una lista de pasos (receta); cuando llegan datos reales nuevos se quitan los
//     valores simulados, entran los reales y se vuelven a aplicar los pasos encima
//   * Restaurar (o recargar la pagina) la borra: solo vive en memoria
// ============================================================================
(function () {
  const App = () => window.MauriApp;
  const steps = [];   // [{ wb, label, ops: [{ tipo:'celdas', hoja, celdas:{ A1: valor | {v,f?} } }] }]
  const marks = new Map(); // `${wb}|${hoja}|${coord}` -> { wb, hoja, coord, sheetObj, real, antes, despues }

  // ---- el candado: ninguna escritura sale de esta pagina mientras se simula ----
  const ALLOWED = [/^\/api\/agente\b/, /^\/api\/simular\b/, /^\/api\/actualizar-data\b/, /^\/api\/actualizar-inventario\b/, /^\/api\/actualizar-inventario-viernes\b/];
  const realFetch = window.fetch.bind(window);
  let warned = 0;
  window.fetch = function (input, init) {
    if (steps.length) {
      const method = String((init && init.method) || (input && input.method) || 'GET').toUpperCase();
      if (method !== 'GET' && method !== 'HEAD') {
        const url = new URL(typeof input === 'string' ? input : input.url, location.href);
        if (!ALLOWED.some(re => re.test(url.pathname))) {
          if (Date.now() - warned > 8000) { warned = Date.now(); App()?.toast('Simulación: este cambio no se guarda', true); }
          return Promise.resolve(new Response(JSON.stringify({ ok: true, simulacion: true }), { status: 200, headers: { 'Content-Type': 'application/json' } }));
        }
      }
    }
    return realFetch(input, init);
  };

  const clone = c => (c === undefined ? undefined : JSON.parse(JSON.stringify(c)));
  const key = (wb, hoja, coord) => `${wb}|${hoja}|${coord}`;
  function shown(cell) {
    if (!cell) return '(vacía)';
    const v = cell.v;
    if (v === undefined || v === null || v === '') return '(vacía)';
    return typeof v === 'number' ? v.toLocaleString('es-MX', { maximumFractionDigits: 2 }) : String(v);
  }

  // quita lo simulado de un libro (las hojas que llegaron nuevas del servidor ya son reales: se saltan)
  function unapply(book, wb) {
    const changes = [];
    for (const [k, m] of marks) {
      if (m.wb !== wb) continue;
      if (book.sheets[m.hoja] === m.sheetObj) {
        if (m.real === undefined) delete m.sheetObj.cells[m.coord];
        else m.sheetObj.cells[m.coord] = clone(m.real);
        changes.push([m.hoja, m.coord]);
      }
      marks.delete(k);
    }
    return changes;
  }

  function applyOp(book, wb, op, changes) {
    if (op.tipo !== 'celdas') return;
    const sheet = book.sheets[op.hoja];
    if (!sheet) return;
    sheet.cells = sheet.cells || {};
    for (const [coord, val] of Object.entries(op.celdas || {})) {
      const k = key(wb, op.hoja, coord);
      const before = sheet.cells[coord];
      if (!marks.has(k)) marks.set(k, { wb, hoja: op.hoja, coord, sheetObj: sheet, real: clone(before), antes: shown(before) });
      const next = { ...(before || {}) };
      if (val && typeof val === 'object') Object.assign(next, val);
      else { next.v = val; delete next.f; }
      if (val && typeof val === 'object' && !('f' in val)) delete next.f;
      sheet.cells[coord] = next;
      marks.get(k).despues = shown(next);
      changes.push([op.hoja, coord]);
    }
  }

  function applyAll(book, wb) {
    const changes = [];
    for (const st of steps) if (st.wb === wb) for (const op of st.ops) applyOp(book, wb, op, changes);
    return changes;
  }

  // un libro recien puesto en la pagina (o una hoja que llego nueva): lo simulado otra vez encima
  function reapply(book, wb) {
    if (!steps.length && !marks.size) return [];
    return unapply(book, wb).concat(applyAll(book, wb));
  }

  function redraw(changes) {
    const app = App();
    if (!app || !app.getEngine()) return;
    if (changes && changes.length) app.recalcCellsAndRender(changes);
    app.render();
    renderBanner();
  }

  // ---- letrero ----
  let banner = null;
  function renderBanner() {
    if (!steps.length) { if (banner) banner.hidden = true; document.body.classList.remove('sim-on'); return; }
    if (!banner) {
      banner = document.createElement('div');
      banner.className = 'sim-banner no-print';
      banner.innerHTML = '<b>SIMULACIÓN · no se guarda</b><span class="sim-labels"></span><button type="button" data-ver>Ver cambios</button><button type="button" data-restaurar>Restaurar</button>';
      banner.querySelector('[data-restaurar]').addEventListener('click', restore);
      banner.querySelector('[data-ver]').addEventListener('click', showChanges);
      document.body.appendChild(banner);
    }
    banner.hidden = false;
    document.body.classList.add('sim-on');
    banner.querySelector('.sim-labels').textContent = steps.map(s => s.label).join(' · ');
  }

  function showChanges() {
    const back = document.createElement('div');
    back.className = 'sim-modal-back no-print';
    const rows = [...marks.values()].map((m, i) =>
      `<tr data-i="${i}"><td>${m.wb === App()?.getWorkbookKey() ? '' : m.wb + ' · '}${esc(m.hoja)}!${m.coord}</td><td>${esc(m.antes)}</td><td><b>${esc(m.despues)}</b></td></tr>`).join('');
    back.innerHTML = `<div class="sim-modal"><div class="sim-modal-head"><b>Cambios de la simulación</b><button type="button" data-close>✕</button></div>
      <div class="sim-steps">${steps.map(s => `<div>• ${esc(s.label)}</div>`).join('')}</div>
      <div class="sim-table"><table><tr><th>Celda</th><th>Antes</th><th>Simulado</th></tr>${rows || '<tr><td colspan="3">Sin celdas cambiadas en el libro abierto</td></tr>'}</table></div></div>`;
    const list = [...marks.values()];
    back.addEventListener('click', e => {
      if (e.target === back || e.target.closest('[data-close]')) { back.remove(); return; }
      const tr = e.target.closest('tr[data-i]');
      const m = tr && list[Number(tr.dataset.i)];
      if (m && m.wb === App()?.getWorkbookKey()) { back.remove(); App().switchSheet(m.hoja); App().selectCoord(m.coord); }
    });
    document.body.appendChild(back);
  }
  const esc = s => String(s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));

  function restore() {
    // los datos reales vuelven de nuevo del servidor (la pagina nunca guardo lo simulado)
    steps.length = 0;
    marks.clear();
    location.reload();
  }

  window.MauriSim = {
    active: () => steps.length > 0,
    // paso nuevo de la receta; se aplica al libro abierto (los otros, cuando se abran)
    addStep(step) {
      const app = App();
      const wb = step.wb || app.getWorkbookKey();
      const st = { wb, label: step.label || 'Simulación', ops: step.ops || [] };
      steps.push(st);
      const book = wb === app.getWorkbookKey() ? app.getWorkbook() : app.getCachedWorkbook(wb);
      const changes = [];
      if (book) for (const op of st.ops) applyOp(book, wb, op, changes);
      redraw(wb === app.getWorkbookKey() ? changes : null);
      return changes.length;
    },
    steps: () => steps.map(s => ({ wb: s.wb, label: s.label })),
    changes: () => [...marks.values()].map(({ wb, hoja, coord, antes, despues }) => ({ wb, hoja, coord, antes, despues })),
    restore,
    // ganchos de app.js
    prepare: (book, wb) => reapply(book, wb),
    beforeRemote: (book, wb) => (steps.length ? unapply(book, wb) : []),
    afterRemote: (book, wb) => (steps.length ? applyAll(book, wb) : []),
    reapply: (book, wb) => reapply(book, wb),
    cellTitle(hoja, coord) {
      if (!marks.size) return '';
      const m = marks.get(key(App()?.getWorkbookKey(), hoja, coord));
      return m ? `Simulación · Antes: ${m.antes} / Simulado: ${m.despues}` : '';
    },
    renderBanner
  };
})();
