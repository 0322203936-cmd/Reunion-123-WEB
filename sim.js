// ============================================================================
// SIMULACION (solo en esta PC): el asistente (o la consola) pone cambios encima de los datos reales
//   * nada simulado se guarda: mientras hay simulacion la pagina no manda escrituras al servidor
//     (salvo las acciones reales: Actualizar Data / Inventario / Inventario Viernes y el asistente)
//   * la simulacion es una lista de pasos (receta, simOps.js); cuando llegan datos reales nuevos se
//     quitan los valores simulados, entran los reales y se vuelven a aplicar los pasos encima
//   * los pedidos simulados también cambian el Append (lo arma el servidor en /api/simular sin
//     guardarlo), así las tablas dinámicas de Requerimiento Vs Proyeccion los incluyen
//   * Restaurar (o recargar la pagina) la borra: solo vive en memoria
// ============================================================================
(function () {
  const App = () => window.MauriApp;
  const steps = [];   // [{ wb, label, ops: [paso de simOps.js | { tipo:'hoja', hoja, sheet }], hidden? }]
  const marks = new Map(); // `${wb}|${hoja}|${coord}` -> { wb, hoja, coord, sheetObj, real, antes, despues } (coord '*' = hoja entera)
  let appendStep = null; // paso oculto con el Append simulado (libro rvp)
  const pivotMarks = new Map(); // `${hoja}|${coord}` -> { hoja, coord, antes, despues }: celdas de las tablas dinámicas (rvp) que cambió la simulación
  let lastErrors = [];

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
  const visibleSteps = () => steps.filter(s => !s.hidden);

  // quita lo simulado de un libro (las hojas que llegaron nuevas del servidor ya son reales: se saltan)
  function unapply(book, wb) {
    const changes = [];
    for (const [k, m] of marks) {
      if (m.wb !== wb) continue;
      if (m.coord === '*') {
        if (book.sheets[m.hoja] === m.sheetObj) book.sheets[m.hoja] = m.real;
      } else if (book.sheets[m.hoja] === m.sheetObj) {
        if (m.real === undefined) delete m.sheetObj.cells[m.coord];
        else m.sheetObj.cells[m.coord] = clone(m.real);
        changes.push([m.hoja, m.coord]);
      }
      marks.delete(k);
    }
    return changes;
  }

  function writeCell(book, wb, hoja, coord, val, changes) {
    const sheet = book.sheets[hoja];
    if (!sheet) throw new Error(`No está la hoja "${hoja}"`);
    sheet.cells = sheet.cells || {};
    const k = key(wb, hoja, coord);
    const before = sheet.cells[coord];
    if (!marks.has(k)) marks.set(k, { wb, hoja, coord, sheetObj: sheet, real: clone(before), antes: shown(before) });
    const next = { ...(before || {}) };
    if (val && typeof val === 'object') { Object.assign(next, val); if (!('f' in val)) delete next.f; }
    else { next.v = val; delete next.f; }
    sheet.cells[coord] = next;
    marks.get(k).despues = shown(next);
    changes.push([hoja, coord]);
  }

  function applyOp(book, wb, op, changes) {
    if (op.tipo === 'hoja') {
      const k = key(wb, op.hoja, '*');
      if (!marks.has(k)) marks.set(k, { wb, hoja: op.hoja, coord: '*', sheetObj: op.sheet, real: book.sheets[op.hoja] });
      book.sheets[op.hoja] = op.sheet;
      changes.swap = true; // hoja entera nueva: la página recalcula todo
      return;
    }
    for (const w of window.SimOps.resolve(book, op)) writeCell(book, wb, w.hoja, w.coord, w.valor, changes);
  }

  function applyAll(book, wb) {
    const changes = [];
    lastErrors = [];
    for (const st of steps) {
      if (st.wb !== wb) continue;
      for (const op of st.ops) {
        try { applyOp(book, wb, op, changes); } catch (e) { lastErrors.push(`${st.label}: ${e.message}`); }
      }
    }
    return changes;
  }

  // un libro recien puesto en la pagina (o una hoja que llego nueva): lo simulado otra vez encima
  function reapply(book, wb) {
    if (!steps.length && !marks.size) return [];
    const removed = unapply(book, wb);
    const applied = applyAll(book, wb);
    const out = removed.concat(applied);
    out.swap = !!applied.swap;
    return out;
  }

  function redraw(changes) {
    const app = App();
    if (!app || !app.getEngine()) return;
    if (changes && changes.length) app.recalcCellsAndRender(changes);
    app.render();
    renderBanner();
  }

  // ---- Append simulado: lo arma el servidor con los pedidos simulados (sin guardarlo) ----
  let appendTimer = null, appendSeq = 0;
  let baseAppend = null, baseKey = null;
  let orderInfo = null, noExtras = false; // órdenes que la simulación agrega / quita / cambia (renglones ↳ de las dinámicas)
  // compara el Append sin simulación con el simulado, orden por orden (columna No.)
  function computeOrderInfo(base, sim) {
    if (!base || !sim) return null;
    const groups = sheet => {
      const c = sheet.cells || {}, out = new Map();
      const val = (col, r) => { const x = c[col + r]; return x ? x.v : undefined; };
      for (let r = 2; r <= (sheet.maxRow || 0); r++) {
        const no = String(val('D', r) ?? '').trim();
        if (!no || /^(CORTE|COMPRA|INVENTARIO|INVENTARIO VIERNES|PRESUPUESTO)$/i.test(no)) continue;
        const g = out.get(no) || { cust: String(val('C', r) ?? '').trim(), dist: String(val('B', r) ?? '').trim(), sig: [] };
        g.sig.push(['A', 'F', 'G', 'H', 'J', 'O', 'P', 'Y'].map(col => val(col, r)).join('\u0001'));
        out.set(no, g);
      }
      for (const g of out.values()) g.sig = g.sig.sort().join('\u0002');
      return out;
    };
    const a = groups(base), b = groups(sim);
    const affected = new Map();
    for (const [no, g] of b) {
      const old = a.get(no);
      if (old && old.sig === g.sig) continue;
      const quien = g.cust && !/^(CORTE|COMPRA)$/i.test(g.cust) ? g.cust : g.dist;
      affected.set(no, `${no} · ${quien} ${old ? '(cambiada)' : /^(CORTE|COMPRA)$/i.test(g.dist) ? '(producción simulada)' : '(simulación)'}`);
    }
    for (const [no, g] of a) if (!b.has(no)) affected.set(no, `${no} · ${g.cust || g.dist} (quitada)`);
    return affected.size ? affected : null;
  } // el Append armado igual pero sin simulación (para comparar las dinámicas)
  function pedidoOps() {
    return steps.filter(s => s.wb === 'reunion').flatMap(s => s.ops).filter(op => window.SimOps.isPedido(op));
  }
  function scheduleAppend() { clearTimeout(appendTimer); appendTimer = setTimeout(refreshAppend, 300); }
  async function refreshAppend() {
    const ops = pedidoOps();
    const seq = ++appendSeq;
    const app = App();
    const rvp = app.getWorkbookKey() === 'rvp' ? app.getWorkbook() : app.getCachedWorkbook('rvp');
    if (!ops.length) {
      orderInfo = null;
      if (appendStep) { steps.splice(steps.indexOf(appendStep), 1); appendStep = null; if (rvp) { unapply(rvp, 'rvp'); applyAll(rvp, 'rvp'); afterAppend(rvp); } }
      return;
    }
    try {
      const res = await realFetch('/api/simular', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ops, baseKey }) });
      const data = await res.json().catch(() => ({}));
      if (seq !== appendSeq || !steps.length) return;
      if (!res.ok || !data.sheet) { app.toast('Simulación: no se pudo recalcular el Append (' + (data.error || res.status) + ')', true); return; }
      if (data.base) baseAppend = data.base;
      if (data.baseKey) baseKey = data.base || baseAppend ? data.baseKey : null;
      {
        const realNow = (marks.get(key('rvp', 'Append', '*')) || {}).real || (rvp && rvp.sheets.Append);
        const affected = computeOrderInfo(baseAppend || realNow, data.sheet);
        orderInfo = affected ? { affected, baseSheet: baseAppend || realNow } : null;
      }
      if (appendStep) steps.splice(steps.indexOf(appendStep), 1);
      appendStep = { wb: 'rvp', label: 'Append simulado', hidden: true, ops: [{ tipo: 'hoja', hoja: 'Append', sheet: data.sheet }] };
      steps.push(appendStep);
      const book = app.getWorkbookKey() === 'rvp' ? app.getWorkbook() : app.getCachedWorkbook('rvp');
      if (book) { unapply(book, 'rvp'); applyAll(book, 'rvp'); afterAppend(book); }
    } catch (e) { app.toast('Simulación: no se pudo recalcular el Append', true); }
  }
  // ---- marcas en las tablas dinámicas: por dato (tabla, fila, columna), no por celda, así siguen al dato
  // cuando la tabla se recorre (+/-, filtros, renglones nuevos de la simulación) ----
  const colNum = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const colStr = n => { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
  const isTxt = x => typeof x === 'string' && x.trim() !== '';
  // hoja -> Map(clave -> { coord, v, fila, col, nueva? }) ; clave = tabla#n|ruta de la fila|columna
  function semanticSnap(sheet) {
    const out = new Map();
    const cells = sheet.cells || {};
    const byRow = new Map();
    for (const coord of Object.keys(cells)) {
      const m = /^([A-Z]+)(\d+)$/.exec(coord);
      if (!m) continue;
      const r = +m[2];
      if (!byRow.has(r)) byRow.set(r, []);
      byRow.get(r).push([colNum(m[1]), m[1], cells[coord]]);
    }
    const rowsSorted = [...byRow.keys()].sort((a, b) => a - b);
    let table = 0, header = null, headRows = [], ctx = [];
    const seen = new Map();
    for (const r of rowsSorted) {
      const list = byRow.get(r).sort((a, b) => a[0] - b[0]);
      const first = list.find(([, , c]) => c && isTxt(c.v));
      const label = first ? first[2].v.trim() : '';
      if (/^(suma de|cuenta de|promedio de|sum of|count of)\b/i.test(label) || /^etiquetas de columna$/i.test(list[1] && isTxt(list[1][2].v) ? list[1][2].v.trim() : '')) headRows = [r];
      else if (headRows.length && !header) headRows.push(r);
      if (/^(etiquetas de fila|row labels)$/i.test(label)) {
        table++; ctx = []; seen.clear();
        // encabezado de cada columna: los renglones de encabezado de esta tabla (arriba -> abajo), con arrastre a la derecha
        header = new Map();
        const rowsH = headRows.filter(x => x <= r);
        if (!rowsH.includes(r)) rowsH.push(r);
        const maxC = Math.max(...list.map(x => x[0]));
        for (const hr of rowsH) {
          let carry = '';
          const hl = new Map((byRow.get(hr) || []).map(x => [x[0], x[2]]));
          for (let c = 2; c <= maxC + 1; c++) {
            const cell = hl.get(c);
            const val = cell && cell.v !== undefined && cell.v !== null && cell.v !== '' ? String(cell.v).trim() : '';
            if (/^etiquetas de columna$/i.test(val)) continue;
            if (val) carry = val;
            if (carry) header.set(c, (header.get(c) ? header.get(c) + ' / ' : '') + (hr === r ? val || carry : carry));
          }
        }
        headRows = [];
        continue;
      }
      if (!label) { if (!list.length) header = null; continue; }
      let path = `#coord:${r}`;
      if (header && first) {
        // ruta: etiquetas de arriba según su sangría (compacta) o su columna (tabular)
        const level = (first[0] - 1) * 20 + ((first[2].s && first[2].s.indent) || 0);
        ctx = ctx.filter(x => x.level < level);
        ctx.push({ level, label });
        path = ctx.map(x => x.label).join(' › ');
        const n = (seen.get(path) || 0) + 1;
        seen.set(path, n);
        if (n > 1) path += ` (${n})`;
      }
      for (const [c, col, cell] of list) {
        if (!cell || cell.v === undefined || cell.v === null || cell.v === '' || (first && c <= first[0])) continue;
        const hk = header && header.get(c) ? header.get(c) : col;
        out.set(`${table}|${path}|${hk}`, { coord: col + r, v: cell.v, fila: path, col: hk });
      }
      if (/^total general$/i.test(label)) header = null;
    }
    return out;
  }
  // compara las tablas de esas hojas con el Append real y con el simulado; marca lo que cambió
  let marking = false;
  function markPivots(book, names) {
    const app = App(), P = window.MauriPivot;
    const m = marks.get(key('rvp', 'Append', '*'));
    if (!P || !P.renderSheetsQuiet || !appendStep || !m || !m.real || book.sheets.Append !== m.sheetObj) return false;
    marking = true;
    try {
      book.sheets.Append = baseAppend || m.real;
      let before;
      noExtras = true; // la tabla "de antes" no lleva los renglones de órdenes simuladas
      try { P.renderSheetsQuiet(names, true); before = new Map(names.map(n => [n, semanticSnap(book.sheets[n] || {})])); }
      finally { book.sheets.Append = m.sheetObj; noExtras = false; }
      P.renderSheetsQuiet(names);
      for (const k of [...pivotMarks.keys()]) if (names.includes(k.slice(0, k.indexOf('|')))) pivotMarks.delete(k);
      for (const n of names) {
        const a = before.get(n), d = semanticSnap(book.sheets[n] || {});
        const filasAntes = new Set([...a.values()].map(x => x.fila));
        for (const [k, x] of d) {
          const y = a.get(k);
          if (y && y.v === x.v) continue;
          if (x.fila.startsWith('#coord:')) continue; // fuera de una tabla
          const nueva = !filasAntes.has(x.fila);
          pivotMarks.set(n + '|' + x.coord, { hoja: n, coord: x.coord, antes: nueva ? '(no existía)' : shownV(y && y.v), despues: shownV(x.v), etiqueta: `${x.fila} · ${x.col}`, nueva });
        }
      }
    } finally { marking = false; }
    app.render();
    return true;
  }
  function afterAppend(book) {
    const app = App();
    if (app.getWorkbookKey() !== 'rvp' || app.getWorkbook() !== book) return; // al abrirlo se vuelve a llamar (mauri:workbook-switch)
    const P = window.MauriPivot;
    pivotMarks.clear();
    app.recalcAndRender();
    if (P && P.refreshAll) P.quiet ? P.quiet(() => P.refreshAll('Append')) : P.refreshAll('Append');
    if (appendStep) markPivots(book, Object.keys(book.sheets).filter(n => n !== 'Append'));
    app.render();
    renderBanner();
    window.dispatchEvent(new CustomEvent('mauri:sim-pivots', { detail: pivotSummary() }));
  }
  // una tabla se volvió a dibujar (+/-, filtros, Corte Diario): se vuelven a marcar sus cambios
  window.addEventListener('mauri:pivot-rendered', e => {
    if (marking || !steps.length || !appendStep) return;
    const app = App();
    if (!app || app.getWorkbookKey() !== 'rvp') return;
    const names = (e.detail && e.detail.sheets) || [];
    if (names.length && markPivots(app.getWorkbook(), names)) renderBanner();
  });
  const shownV = x => shown(x === undefined ? undefined : { v: x });
  function pivotSummary() {
    const porHoja = {};
    for (const m of pivotMarks.values()) porHoja[m.hoja] = (porHoja[m.hoja] || 0) + 1;
    return { total: pivotMarks.size, porHoja };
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
    const piv = pivotMarks.size && App()?.getWorkbookKey() === 'rvp' ? ` · Dinámicas: ${pivotMarks.size} celdas cambiadas (en naranja)` : '';
    const labels = visibleSteps().map(s => s.label).join(' · ') + piv;
    banner.querySelector('.sim-labels').textContent = labels;
    banner.querySelector('.sim-labels').title = labels;
  }

  function showChanges() {
    const back = document.createElement('div');
    back.className = 'sim-modal-back no-print';
    const cur = App()?.getWorkbookKey();
    // las celdas de este libro (en rvp, primero las de las tablas dinámicas); las de otro libro, en resumen por hoja
    const own = [...marks.values()].filter(m => m.coord !== '*' && m.wb === cur);
    const list = (cur === 'rvp' ? [...pivotMarks.values()].map(m => ({ ...m, wb: 'rvp' })) : []).concat(own);
    const otros = new Map();
    for (const m of marks.values()) {
      if (m.coord === '*' || m.wb === cur) continue;
      const k = m.wb + '|' + m.hoja;
      const o = otros.get(k) || { wb: m.wb, hoja: m.hoja, n: 0, rows: new Set() };
      o.n++; o.rows.add(+(/\d+$/.exec(m.coord) || [0])[0]);
      otros.set(k, o);
    }
    const nombre = wb => (wb === 'rvp' ? 'Requerimiento Vs Proyeccion' : wb === 'reunion' ? 'Reunion 123' : wb);
    const resumenOtros = [...otros.values()].map(o => { const r = [...o.rows].sort((x, y) => x - y); return `<div>• ${esc(nombre(o.wb))} · ${esc(o.hoja)}: ${o.n} celdas (${r.length === 1 ? 'fila ' + r[0] : 'filas ' + r[0] + '–' + r[r.length - 1]}); se ven al abrir ese libro</div>`; }).join('');
    const rows = list.map((m, i) =>
      `<tr data-i="${i}"><td>${m.wb === cur ? '' : m.wb + ' · '}${esc(m.hoja)}!${m.coord}${m.etiqueta ? ` <small>${esc(m.etiqueta)}</small>` : ''}</td><td>${esc(m.antes)}</td><td><b>${esc(m.despues)}</b></td></tr>`).join('');
    const extra = appendStep ? '<div>• El Append (tablas dinámicas de Requerimiento Vs Proyeccion) incluye los pedidos simulados</div>' : '';
    const errs = lastErrors.length ? `<div class="sim-errs">${lastErrors.map(e => `<div>⚠ ${esc(e)}</div>`).join('')}</div>` : '';
    back.innerHTML = `<div class="sim-modal"><div class="sim-modal-head"><b>Cambios de la simulación</b><button type="button" data-close>✕</button></div>
      <div class="sim-steps">${visibleSteps().map(s => `<div>• ${esc(s.label)}</div>`).join('')}${extra}${resumenOtros}${errs}</div>
      <div class="sim-table"><table><tr><th>Celda</th><th>Antes</th><th>Simulado</th></tr>${rows || '<tr><td colspan="3">Sin celdas cambiadas en los libros abiertos</td></tr>'}</table></div></div>`;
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

  // al abrir Requerimiento Vs Proyeccion en esta pestaña con una simulación: dinámicas y marcas otra vez
  window.addEventListener('mauri:workbook-switch', () => setTimeout(() => {
    const app = App();
    if (steps.length && appendStep && app && app.getWorkbookKey() === 'rvp') afterAppend(app.getWorkbook());
  }, 50));

  window.MauriSim = {
    active: () => steps.length > 0,
    // paso nuevo de la receta; se aplica al libro abierto (los otros, cuando se abran).
    // Regresa { celdas, resumen: [{ etiqueta, antes, despues }], errores: [] }
    addStep(step) {
      const app = App();
      const wb = step.wb || app.getWorkbookKey();
      const st = { wb, label: step.label || 'Simulación', ops: (Array.isArray(step.ops) ? step.ops : []).map(op => ((op.tipo === 'pedido' || op.tipo === 'bouquet' || op.tipo === 'produccion') && !op.orden ? { ...op, orden: window.SimOps.nuevaOrden(op) } : op)) };
      const book = wb === app.getWorkbookKey() ? app.getWorkbook() : app.getCachedWorkbook(wb);
      const open = wb === app.getWorkbookKey();
      const errores = [];
      const watched = [];
      if (book && open) {
        const sheetVal = (hoja, coord) => { const c = book.sheets[hoja] && book.sheets[hoja].cells[coord]; return c ? c.v : undefined; };
        for (const op of st.ops) for (const w of window.SimOps.watch(book, op)) if (!watched.some(x => x.coord === w.coord)) watched.push({ ...w, antes: sheetVal(w.hoja, w.coord) });
      }
      // los pasos con error no entran a la receta
      const changes = [];
      if (book) {
        const okOps = [];
        for (const op of st.ops) {
          try { applyOp(book, wb, op, changes); okOps.push(op); } catch (e) { errores.push(e.message); }
        }
        st.ops = okOps;
      }
      if (st.ops.length) steps.push(st);
      if (open) redraw(changes); else renderBanner();
      if (st.ops.some(op => window.SimOps.isPedido(op))) scheduleAppend();
      const resumen = [];
      if (book && open) for (const w of watched) {
        const c = book.sheets[w.hoja].cells[w.coord];
        resumen.push({ etiqueta: w.etiqueta, antes: w.antes, despues: c ? c.v : undefined });
      }
      return { celdas: changes.length, resumen, errores, libroCerrado: !book };
    },
    steps: () => visibleSteps().map(s => ({ wb: s.wb, label: s.label })),
    changes: () => [...marks.values()].filter(m => m.coord !== '*').map(({ wb, hoja, coord, antes, despues }) => ({ wb, hoja, coord, antes, despues })),
    errors: () => lastErrors.slice(),
    restore,
    pivotOrderInfo: () => (orderInfo && !noExtras && steps.length && appendStep && App()?.getWorkbookKey() === 'rvp' ? orderInfo : null),
    pivotChanges: () => [...pivotMarks.values()].map(m => ({ ...m })),
    // ganchos de app.js / rvpsync.js
    prepare: (book, wb) => reapply(book, wb),
    beforeRemote: (book, wb) => (steps.length ? unapply(book, wb) : []),
    afterRemote: (book, wb) => { if (!steps.length) return []; if (wb === 'rvp' && appendStep) scheduleAppend(); return applyAll(book, wb); },
    reapply: (book, wb) => reapply(book, wb),
    // el Append real cambió (otros pedidos): el simulado se vuelve a armar sobre él
    onRealAppend: () => { if (appendStep) scheduleAppend(); },
    cellTitle(hoja, coord) {
      if (!marks.size && !pivotMarks.size) return '';
      const wb = App()?.getWorkbookKey();
      const m = marks.get(key(wb, hoja, coord)) || (wb === 'rvp' ? pivotMarks.get(hoja + '|' + coord) : null);
      return m ? (m.nueva ? `Simulación · Nuevo: ${m.despues}` : `Simulación · Antes: ${m.antes} / Simulado: ${m.despues}`) : '';
    },
    renderBanner
  };
})();
